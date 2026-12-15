#!/usr/bin/env python3
"""Surgical In-Place PPTX Editor with Pre-Edit Snapshotting, Version History & Evidence-Map Sync.

Preserves original Slide Master, Slide Layouts, theme colors/fonts, and ALL untouched slides.
Supported operations (11 total):
  - update_title / replace_title
  - update_bullets / replace_bullets (supports shape_name, placeholder_idx, column='left'|'right')
  - replace_text (traverses GroupShapes and preserves table cell run styling)
  - update_notes (accepts plain text or 3-part dict: transition/emphasis/qa_backup)
  - replace_image (supports Picture shapes & Picture Placeholders + image_index, aspect-ratio lock)
  - add_image (bounds-clamped aspect-ratio-locked image insertion)
  - update_table_cell (traverses GroupShapes and preserves cell run styling)
  - insert_slide (title, bullets, left/right_bullets, figure+caption, table+highlight_row, citation & notes)
  - add_citation_strip (auto-positioned above template footer placeholders)
  - delete_slide
  - reorder_slides

Optionally archives pre-edit and post-edit snapshots into --snapshot-dir and appends verified
SHA256 entries to version_history.json for deterministic diff & rollback, and emits an updated
slide_evidence_map.json via --out-evidence so Mode B achieves full page-level evidence closure.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import subprocess
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional


EMU_PER_INCH = 914400.0


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" for ch in text)


def iter_all_shapes(shapes: Any):
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):
            yield from iter_all_shapes(sh.shapes)


def set_ph_rect(ph: Any, left: Any = None, top: Any = None, width: Any = None, height: Any = None) -> None:
    """Safely update placeholder geometry without triggering python-pptx's zero-xfrm teleport bug."""
    ol, ot, ow, oh = ph.left, ph.top, ph.width, ph.height
    ph.left = ol if left is None else int(left)
    ph.top = ot if top is None else int(top)
    ph.width = ow if width is None else int(width)
    ph.height = oh if height is None else int(height)


def suppress_paragraph_bullet(para: Any) -> None:
    """Emit <a:buNone/> so subheaders inside native BODY/OBJECT placeholders never show a bullet dot."""
    from lxml import etree  # type: ignore

    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    pPr = para._p.get_or_add_pPr()
    for tag in ("buChar", "buAutoNum", "buBlip", "buNone"):
        old = pPr.find(f"{{{a_ns}}}{tag}")
        if old is not None:
            pPr.remove(old)
    etree.SubElement(pPr, f"{{{a_ns}}}buNone")


def set_run_font(run: Any, font_name: str, is_cjk: bool = False) -> None:
    from pptx.oxml.ns import qn  # type: ignore

    run.font.name = font_name
    if is_cjk:
        rPr = run._r.get_or_add_rPr()
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = rPr.makeelement(qn("a:ea"), {"typeface": font_name})
            latin = rPr.find(qn("a:latin"))
            if latin is not None:
                latin.addnext(ea)
            else:
                rPr.append(ea)
        else:
            ea.set("typeface", font_name)


def clear_extra_paragraphs(tf: Any) -> None:
    """Remove trailing <a:p> elements beyond paragraph[0] while preserving paragraph[0] run formatting."""
    for extra_p in list(tf.paragraphs[1:]):
        p_el = extra_p._p
        parent = p_el.getparent()
        if parent is not None:
            parent.remove(p_el)


def format_notes_value(notes_field: Any, is_zh: bool = False) -> str:
    if isinstance(notes_field, str):
        return notes_field.strip()
    if isinstance(notes_field, dict):
        parts: List[str] = []
        lbls = (
            ("【过渡】", "【口述重点】", "【问答证据】")
            if is_zh
            else ("[Transition]", "[Oral Emphasis]", "[Q&A Evidence]")
        )
        if notes_field.get("transition"):
            parts.append(f"{lbls[0]} {str(notes_field['transition']).strip()}")
        if notes_field.get("emphasis"):
            parts.append(f"{lbls[1]} {str(notes_field['emphasis']).strip()}")
        if notes_field.get("qa_backup"):
            parts.append(f"{lbls[2]} {str(notes_field['qa_backup']).strip()}")
        for k, v in notes_field.items():
            if k not in {"transition", "emphasis", "qa_backup"} and v and str(v).strip():
                parts.append(f"[{k}] {str(v).strip()}")
        return "\n".join(parts)
    return ""


def is_picture_shape(sh: Any) -> bool:
    if getattr(sh, "shape_type", None) == 13:
        return True
    if getattr(sh, "shape_type", None) == 14:
        try:
            if "PICTURE" in str(sh.placeholder_format.type).upper():
                return True
        except Exception:
            pass
        try:
            if sh._element.xpath(".//*[local-name()='blip']"):
                return True
        except Exception:
            pass
    return False


def pick_body_shape(sl: Any, sh_in: float, op: Dict[str, Any]) -> Optional[Any]:
    target_name = str(op.get("shape_name") or "").strip()
    if target_name:
        for s in sl.shapes:
            if s.has_text_frame and s.name == target_name:
                return s

    ph_idx = op.get("placeholder_idx")
    if ph_idx is not None:
        for s in sl.shapes:
            if s.has_text_frame and getattr(s, "is_placeholder", False) and s.placeholder_format.idx == int(ph_idx):
                return s

    title_sh = sl.shapes.title
    candidates = []
    for s in sl.shapes:
        if not s.has_text_frame or s == title_sh:
            continue
        txt = s.text_frame.text.strip()
        if any(k in txt for k in ("Source:", "来源：", "Key Claim:", "核心主张：")):
            continue
        if getattr(s, "is_placeholder", False):
            ptype = str(s.placeholder_format.type).upper()
            if any(k in ptype for k in ("FOOTER", "SLIDE_NUMBER", "DATE", "TITLE")):
                continue
        top_in = float(s.top) / EMU_PER_INCH
        w_in = float(s.width) / EMU_PER_INCH
        h_in = float(s.height) / EMU_PER_INCH
        if top_in > sh_in * 0.85 or w_in < 1.2 or h_in < 0.5:
            continue
        is_body_ph = bool(
            getattr(s, "is_placeholder", False)
            and any(k in str(s.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))
        )
        candidates.append((s, is_body_ph, w_in * h_in, float(s.left)))

    if not candidates:
        return next(
            (
                s
                for s in sl.shapes
                if s.has_text_frame
                and s != title_sh
                and not any(k in s.text_frame.text for k in ("Source:", "来源：", "Key Claim:", "核心主张："))
            ),
            None,
        )

    col = str(op.get("column") or "").strip().lower()
    if col in {"left", "right"} and len(candidates) >= 2:
        by_x = sorted(candidates, key=lambda c: c[3])
        return by_x[0][0] if col == "left" else by_x[-1][0]

    body_phs = [c for c in candidates if c[1]]
    pool = body_phs if body_phs else candidates
    pool.sort(key=lambda c: -c[2])
    return pool[0][0]


def pick_edit_font(text_blob: str, fallback: str = "Arial") -> str:
    if not has_cjk(text_blob):
        return fallback
    if shutil.which("fc-list"):
        try:
            proc = subprocess.run(["fc-list", ":lang=zh", "family"], capture_output=True, text=True, timeout=5, check=False)
            if proc.returncode == 0 and proc.stdout.strip():
                fams = [ln.split(",")[0].strip() for ln in proc.stdout.splitlines() if ln.strip()]
                for pref in ("Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Source Han Sans SC", "Microsoft YaHei", "SimHei"):
                    if pref in fams:
                        return pref
                return fams[0]
        except Exception:
            pass
    return "Microsoft YaHei"


def extract_master_primary_hex(prs: Any) -> str:
    try:
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for rel in prs.slide_masters[0].part.rels.values():
            if "theme" in rel.reltype:
                root = ET.fromstring(rel.target_part.blob)
                clr = root.find(".//a:clrScheme", ns)
                if clr is not None:
                    for tag in ("dk2", "accent1"):
                        node = clr.find(f"a:{tag}", ns)
                        if node is not None:
                            srgb = node.find("a:srgbClr", ns)
                            if srgb is not None and len(srgb.attrib.get("val", "")) == 6:
                                return "#" + srgb.attrib["val"].upper()
                break
    except Exception:
        pass
    return "#1E3A8A"


def contrast_text_rgb(bg_hex: str):
    from pptx.dml.color import RGBColor  # type: ignore

    h = bg_hex.strip().lstrip("#")
    vals = []
    for i in (0, 2, 4):
        c = int(h[i : i + 2], 16) / 255.0
        vals.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    lum = 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]
    return RGBColor(0xFF, 0xFF, 0xFF) if ((1.05 / (lum + 0.05)) >= ((lum + 0.05) / 0.06)) else RGBColor(0x0F, 0x17, 0x2A)


def add_fitted_pic(slide: Any, img_p: Path, left_in: float, top_in: float, max_w_in: float, max_h_in: float) -> None:
    from PIL import Image  # type: ignore
    from pptx.util import Inches  # type: ignore

    with Image.open(str(img_p)) as im:
        iw, ih = im.size
    aspect = iw / max(1, ih)
    if max_w_in / max(0.1, max_h_in) > aspect:
        h = max_h_in
        w = h * aspect
    else:
        w = max_w_in
        h = w / aspect
    x = left_in + (max_w_in - w) / 2.0
    y = top_in + (max_h_in - h) / 2.0
    slide.shapes.add_picture(str(img_p), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def get_slide(prs: Any, slide_number: int) -> Optional[Any]:
    idx = slide_number - 1
    if 0 <= idx < len(prs.slides):
        return prs.slides[idx]
    return None


def pick_layout_for_insert(prs: Any, layout_type: str, layout_index: Optional[int], has_two_cols: bool = False) -> Any:
    layouts = prs.slide_layouts
    if layout_index is not None and 0 <= int(layout_index) < len(layouts):
        return layouts[int(layout_index)]
    lt = layout_type.lower()
    if lt == "title":
        return layouts[0]
    if lt in {"two_column", "comparison"} or has_two_cols:
        for lo in layouts:
            if any(k in (lo.name or "").lower() for k in ("two", "comparison")):
                return lo
    if lt in {"figure_focus", "table_slide"}:
        for lo in layouts:
            if "title only" in (lo.name or "").lower():
                return lo
    return layouts[1] if len(layouts) > 1 else layouts[0]


def remove_unused_placeholders(slide: Any, keep_idxs: set) -> None:
    for sh in list(slide.placeholders):
        idx = sh.placeholder_format.idx
        ptype = str(sh.placeholder_format.type).upper()
        if idx in keep_idxs or any(k in ptype for k in ("FOOTER", "SLIDE_NUMBER", "DATE")):
            continue
        sp = sh._element
        if sp.getparent() is not None:
            sp.getparent().remove(sp)


def apply_ops(prs: Any, ops: List[Dict[str, Any]]) -> Dict[str, Any]:
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    initial_count = len(prs.slides)
    records: List[Dict[str, Any]] = []
    modified_slides = set()

    for idx, op in enumerate(ops):
        action = str(op.get("op") or op.get("action") or "").strip().lower()
        rec: Dict[str, Any] = {"index": idx, "op": action, "status": "applied", "reason": op.get("reason", "")}

        if action in {"update_title", "replace_title"}:
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                target_sh = sl.shapes.title or next((s for s in sl.shapes if s.has_text_frame and s.text_frame.text.strip()), None)
                if target_sh is None:
                    rec["status"], rec["error"] = "failed", f"No title shape found on slide {sn}."
                else:
                    rec["slide_number"] = sn
                    rec["before"] = target_sh.text_frame.text
                    raw_t = op.get("new_title") if op.get("new_title") is not None else op.get("title")
                    if raw_t is None:
                        rec["status"], rec["error"] = "failed", "Missing 'new_title' field."
                    else:
                        target_sh.text_frame.word_wrap = True
                        clear_extra_paragraphs(target_sh.text_frame)
                        p0 = target_sh.text_frame.paragraphs[0]
                        new_t = str(raw_t)
                        is_cjk_t = has_cjk(new_t)
                        eff_tlen = sum(1.8 if ord(ch) > 0x2E80 else 1.0 for ch in new_t)
                        t_pt_cap = Pt(19.5) if eff_tlen > 72 else (Pt(21.5) if eff_tlen > 54 else None)
                        if p0.runs:
                            p0.runs[0].text = new_t
                            if is_cjk_t:
                                set_run_font(p0.runs[0], pick_edit_font(new_t, fallback=p0.runs[0].font.name or "Arial"), is_cjk=True)
                            if t_pt_cap is not None:
                                p0.runs[0].font.size = t_pt_cap
                            for extra_r in p0.runs[1:]:
                                extra_r.text = ""
                        else:
                            p0.text = new_t
                            for r in p0.runs:
                                if is_cjk_t:
                                    set_run_font(r, pick_edit_font(new_t, fallback="Arial"), is_cjk=True)
                                if t_pt_cap is not None:
                                    r.font.size = t_pt_cap
                        rec["after"] = target_sh.text_frame.text
                        modified_slides.add(sn)

        elif action in {"update_bullets", "replace_bullets"}:
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sh_in_cur = prs.slide_height / EMU_PER_INCH
                body_sh = pick_body_shape(sl, sh_in_cur, op)
                if body_sh is None:
                    rec["status"], rec["error"] = "failed", f"No body text shape found on slide {sn}."
                else:
                    rec["slide_number"] = sn
                    rec["shape_name"] = body_sh.name
                    rec["before"] = body_sh.text_frame.text[:300]
                    tf = body_sh.text_frame
                    bullets_list = list(op.get("bullets") or [])
                    fname, fsize_pt, saved_rgb = "Arial", 15.0, None
                    for p in tf.paragraphs:
                        for r in p.runs:
                            if not r.text.strip():
                                continue
                            if r.font.name:
                                fname = r.font.name
                            if r.font.size:
                                fsize_pt = float(r.font.size.pt)
                            try:
                                if r.font.color and r.font.color.type == 1 and r.font.color.rgb is not None:
                                    saved_rgb = r.font.color.rgb
                            except Exception:
                                pass
                            break
                        if saved_rgb is not None or fname != "Arial":
                            break
                    b_blob = " ".join(str(b) for b in bullets_list)
                    is_cjk_b = has_cjk(b_blob)
                    fname = pick_edit_font(b_blob, fallback=fname)

                    box_w = float(body_sh.width) / EMU_PER_INCH
                    box_h = float(body_sh.height) / EMU_PER_INCH
                    eff_pt = fsize_pt
                    if box_w > 0.5 and box_h > 0.5 and bullets_list:
                        for cand_pt in (fsize_pt, fsize_pt - 1.0, fsize_pt - 2.0, fsize_pt - 3.0, 12.0):
                            pt_try = max(12.0, cand_pt)
                            cpl = max(14.0, (box_w * 72.0 - 12.0) / (pt_try * 0.55))
                            est_lines = sum(
                                max(1.0, (sum(1.85 if ord(ch) > 0x2E80 else 1.0 for ch in str(b).strip()) + 3.0) / cpl)
                                for b in bullets_list
                            )
                            eff_pt = pt_try
                            if (est_lines * pt_try * 1.24 + len(bullets_list) * 6.0) / 72.0 <= box_h * 0.94:
                                break

                    tf.clear()
                    tf.word_wrap = True
                    is_ph = bool(getattr(body_sh, "is_placeholder", False))
                    for bi, b in enumerate(bullets_list):
                        p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
                        b_s = str(b).strip()
                        if is_ph:
                            p.text = b_s.lstrip("•▪").strip() if b_s.startswith(("•", "▪")) else b_s
                        else:
                            p.text = f"• {b_s}" if not b_s.startswith(("•", "-", "▪")) else b_s
                        p.space_after = Pt(5.0 if eff_pt <= 13.0 else 6.0)
                        for r in p.runs:
                            set_run_font(r, fname, is_cjk=is_cjk_b)
                            r.font.size = Pt(eff_pt)
                            if saved_rgb is not None:
                                r.font.color.rgb = saved_rgb
                    rec["after"] = tf.text[:300]
                    modified_slides.add(sn)

        elif action == "replace_text":
            find_raw = op.get("find") if op.get("find") is not None else (op.get("old_text") if op.get("old_text") is not None else op.get("old"))
            repl_raw = op.get("replace") if op.get("replace") is not None else (op.get("new_text") if op.get("new_text") is not None else op.get("new"))
            find_s, repl_s = str(find_raw or ""), str(repl_raw or "")
            if not find_s:
                rec["status"], rec["error"] = "failed", "Empty 'find' string."
                records.append(rec)
                continue
            is_cjk_r = has_cjk(repl_s)
            scope_sn = op.get("slide_number")
            hits = 0
            for s_i, sl in enumerate(prs.slides, start=1):
                if scope_sn is not None and s_i != int(scope_sn):
                    continue
                for sh in iter_all_shapes(sl.shapes):
                    if sh.has_text_frame:
                        for p in sh.text_frame.paragraphs:
                            if find_s in p.text:
                                if any(find_s in r.text for r in p.runs):
                                    for r in p.runs:
                                        if find_s in r.text:
                                            r.text = r.text.replace(find_s, repl_s)
                                            if is_cjk_r:
                                                set_run_font(r, pick_edit_font(repl_s, fallback=r.font.name or "Arial"), is_cjk=True)
                                            hits += 1
                                else:
                                    r0 = p.runs[0] if p.runs else None
                                    saved_sz = r0.font.size if r0 else None
                                    saved_bold = r0.font.bold if r0 else None
                                    saved_name = r0.font.name if r0 else None
                                    saved_rgb = r0.font.color.rgb if (r0 and r0.font.color and r0.font.color.type == 1) else None
                                    p.text = p.text.replace(find_s, repl_s)
                                    for r in p.runs:
                                        if saved_sz is not None:
                                            r.font.size = saved_sz
                                        if saved_bold is not None:
                                            r.font.bold = saved_bold
                                        if saved_rgb is not None:
                                            r.font.color.rgb = saved_rgb
                                        if is_cjk_r:
                                            set_run_font(r, pick_edit_font(repl_s, fallback=saved_name or "Arial"), is_cjk=True)
                                        elif saved_name:
                                            r.font.name = saved_name
                                    hits += 1
                                modified_slides.add(s_i)
                    if sh.has_table:
                        for row in sh.table.rows:
                            for cell in row.cells:
                                if find_s in cell.text:
                                    cell_hit = False
                                    for p in cell.text_frame.paragraphs:
                                        if find_s in p.text:
                                            if any(find_s in r.text for r in p.runs):
                                                for r in p.runs:
                                                    if find_s in r.text:
                                                        r.text = r.text.replace(find_s, repl_s)
                                                        if is_cjk_r:
                                                            set_run_font(r, pick_edit_font(repl_s, fallback=r.font.name or "Arial"), is_cjk=True)
                                                        hits += 1
                                                        cell_hit = True
                                            else:
                                                r0 = p.runs[0] if p.runs else None
                                                saved_sz = r0.font.size if r0 else None
                                                saved_bold = r0.font.bold if r0 else None
                                                saved_name = r0.font.name if r0 else None
                                                saved_rgb = r0.font.color.rgb if (r0 and r0.font.color and r0.font.color.type == 1) else None
                                                p.text = p.text.replace(find_s, repl_s)
                                                for r in p.runs:
                                                    if saved_sz is not None:
                                                        r.font.size = saved_sz
                                                    if saved_bold is not None:
                                                        r.font.bold = saved_bold
                                                    if saved_rgb is not None:
                                                        r.font.color.rgb = saved_rgb
                                                    if is_cjk_r:
                                                        set_run_font(r, pick_edit_font(repl_s, fallback=saved_name or "Arial"), is_cjk=True)
                                                    elif saved_name:
                                                        r.font.name = saved_name
                                                hits += 1
                                                cell_hit = True
                                    if not cell_hit:
                                        cell.text = cell.text.replace(find_s, repl_s)
                                        if is_cjk_r:
                                            cjk_f = pick_edit_font(repl_s, fallback="Arial")
                                            for p in cell.text_frame.paragraphs:
                                                for r in p.runs:
                                                    set_run_font(r, cjk_f, is_cjk=True)
                                        hits += 1
                                    modified_slides.add(s_i)
            if hits == 0:
                rec["status"], rec["error"] = "failed", f"Text {find_s!r} not found."
            else:
                rec["before"], rec["after"], rec["matched_count"] = find_s, repl_s, hits

        elif action == "update_notes":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                rec["slide_number"] = sn
                ns = sl.notes_slide
                rec["before"] = ns.notes_text_frame.text[:250]
                raw_n = op.get("new_notes") if op.get("new_notes") is not None else op.get("speaker_notes")
                n_str = format_notes_value(raw_n, is_zh=has_cjk(json.dumps(raw_n or "", ensure_ascii=False)))
                ns.notes_text_frame.text = n_str
                rec["after"] = ns.notes_text_frame.text[:250]
                modified_slides.add(sn)

        elif action in {"replace_image", "add_image"}:
            sn = int(op.get("slide_number", 1))
            img_p = Path(str(op.get("image_path") or ""))
            sl = get_slide(prs, sn)
            if sl is None or not img_p.exists():
                rec["status"], rec["error"] = "failed", f"Invalid slide {sn} or missing image {img_p}."
            else:
                old_pic = None
                if action == "replace_image":
                    pic_shapes = [s for s in sl.shapes if is_picture_shape(s)]
                    img_idx = int(op.get("image_index", 0))
                    if 0 <= img_idx < len(pic_shapes):
                        old_pic = pic_shapes[img_idx]
                    elif pic_shapes:
                        old_pic = pic_shapes[0]
                if old_pic is not None and all(getattr(old_pic, attr, None) is not None for attr in ("left", "top", "width", "height")):
                    from PIL import Image  # type: ignore

                    l, t, max_w, max_h = int(old_pic.left), int(old_pic.top), int(old_pic.width), int(old_pic.height)
                    sp = old_pic._element
                    sp.getparent().remove(sp)
                    with Image.open(str(img_p)) as im:
                        iw, ih = im.size
                    aspect = iw / max(1, ih)
                    if (max_w / max(1, max_h)) > aspect:
                        nh = max_h
                        nw = int(nh * aspect)
                    else:
                        nw = max_w
                        nh = int(nw / aspect)
                    sl.shapes.add_picture(str(img_p), l + (max_w - nw) // 2, t + (max_h - nh) // 2, width=nw, height=nh)
                else:
                    sw_in = prs.slide_width / EMU_PER_INCH
                    sh_in = prs.slide_height / EMU_PER_INCH
                    margin = 0.25
                    box = op.get("box_in")
                    if isinstance(box, list) and len(box) == 4:
                        bl, bt, bw, bh = [float(v) for v in box]
                    else:
                        bl = float(op.get("left_in", sw_in * 0.52))
                        bt = float(op.get("top_in", 1.45))
                        bw = float(op.get("max_width_in", sw_in * 0.43))
                        bh = float(op.get("max_height_in", max(2.2, sh_in - 2.35)))
                    bl = max(margin, min(bl, sw_in - 1.2))
                    bt = max(margin, min(bt, sh_in - 1.2))
                    bw = max(0.8, min(bw, sw_in - bl - margin))
                    bh = max(0.8, min(bh, sh_in - bt - 0.55))
                    add_fitted_pic(sl, img_p, bl, bt, bw, bh)
                rec["slide_number"] = sn
                rec["after"] = str(img_p)
                modified_slides.add(sn)

        elif action == "update_table_cell":
            sn = int(op.get("slide_number", 1))
            r_idx, c_idx = int(op.get("row", 0)), int(op.get("col", 0))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                tbl_sh = next((s for s in iter_all_shapes(sl.shapes) if s.has_table), None)
                if tbl_sh is None:
                    rec["status"], rec["error"] = "failed", f"No table found on slide {sn}."
                else:
                    tbl = tbl_sh.table
                    if r_idx < 0 or r_idx >= len(tbl.rows) or c_idx < 0 or c_idx >= len(tbl.columns):
                        rec["status"], rec["error"] = "failed", f"Cell ({r_idx},{c_idx}) out of table bounds."
                    else:
                        cell = tbl.cell(r_idx, c_idx)
                        rec["slide_number"] = sn
                        rec["before"] = cell.text
                        raw_v = op.get("new_text") if op.get("new_text") is not None else (op.get("text") if op.get("text") is not None else op.get("value"))
                        new_val = str(raw_v or "")
                        is_cjk_v = has_cjk(new_val)
                        clear_extra_paragraphs(cell.text_frame)
                        p0 = cell.text_frame.paragraphs[0]
                        if p0.runs:
                            p0.runs[0].text = new_val
                            if is_cjk_v:
                                set_run_font(p0.runs[0], pick_edit_font(new_val, fallback=p0.runs[0].font.name or "Arial"), is_cjk=True)
                            for extra_r in p0.runs[1:]:
                                extra_r.text = ""
                        else:
                            p0.text = new_val
                            if is_cjk_v:
                                cjk_f = pick_edit_font(new_val, fallback="Arial")
                                for r in p0.runs:
                                    set_run_font(r, cjk_f, is_cjk=True)
                        rec["after"] = cell.text
                        modified_slides.add(sn)

        elif action == "insert_slide":
            from pptx.enum.text import PP_ALIGN  # type: ignore

            fig_obj = op.get("figure") if isinstance(op.get("figure"), dict) else ({"image_path": op["image_path"]} if op.get("image_path") else None)
            tbl_obj = op.get("table") if isinstance(op.get("table"), dict) else None
            left_b = list(op.get("left_bullets") or [])
            right_b = list(op.get("right_bullets") or [])
            has_two_cols = bool(left_b or right_b)
            inferred_ltype = str(op.get("layout_type") or ("figure_focus" if fig_obj else ("table_slide" if tbl_obj else ("two_column" if has_two_cols else "content"))))
            layout = pick_layout_for_insert(prs, inferred_ltype, op.get("layout_index"), has_two_cols=has_two_cols)
            sl = prs.slides.add_slide(layout)
            kept = set()
            sw_in = prs.slide_width / EMU_PER_INCH
            sh_in = prs.slide_height / EMU_PER_INCH
            title_txt = str(op.get("title") or "New Slide").strip()
            bullets = list(op.get("bullets") or [])
            text_blob = " ".join([title_txt, *(str(b) for b in bullets + left_b + right_b), str(op.get("citation") or ""), json.dumps(tbl_obj or "", ensure_ascii=False)])
            is_cjk_ins = has_cjk(text_blob)
            font_name = str(op.get("font_name") or pick_edit_font(text_blob, fallback="Arial"))

            content_top = 1.35
            if sl.shapes.title is not None:
                t_sh = sl.shapes.title
                kept.add(t_sh.placeholder_format.idx)
                if sw_in > 11.5 and (t_sh.width / EMU_PER_INCH) < sw_in * 0.74:
                    set_ph_rect(t_sh, left=Inches(0.55), top=Inches(0.28), width=Inches(sw_in - 1.1), height=Inches(0.82))
                t_sh.text_frame.word_wrap = True
                t_sh.text = title_txt
                eff_tlen = sum(1.8 if ord(ch) > 0x2E80 else 1.0 for ch in title_txt)
                ins_tpt = 19.0 if eff_tlen > 76 else (21.5 if eff_tlen > 54 else 24.0)
                for p in t_sh.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.LEFT
                    for r in p.runs:
                        set_run_font(r, font_name, is_cjk=is_cjk_ins)
                        r.font.size = Pt(ins_tpt)
                        r.font.bold = True
                content_top = max(1.22, min(1.85, (t_sh.top + t_sh.height) / EMU_PER_INCH + 0.14))
            else:
                tb_t = sl.shapes.add_textbox(Inches(0.55), Inches(0.40), Inches(sw_in - 1.1), Inches(0.70))
                tb_t.text_frame.word_wrap = True
                p0 = tb_t.text_frame.paragraphs[0]
                p0.text = title_txt
                for r in p0.runs:
                    set_run_font(r, font_name, is_cjk=is_cjk_ins)
                    r.font.size = Pt(22)
                    r.font.bold = True

            footer_tops = [
                sh_p.top / EMU_PER_INCH
                for sh_p in sl.placeholders
                if any(k in str(sh_p.placeholder_format.type).upper() for k in ("FOOTER", "SLIDE_NUMBER", "DATE"))
                and (sh_p.top / EMU_PER_INCH) > sh_in * 0.75
            ]
            cit_y = (min(footer_tops) - 0.34) if footer_tops else (sh_in - 0.44)
            content_bottom = min(sh_in - 0.68, cit_y - 0.12)
            avail_w = sw_in - 1.1
            avail_h = max(1.8, content_bottom - content_top)

            def _write_ins_bullets(tf_obj: Any, b_items: List[str], pt_sz: float = 15.0, box_w: float = 0.0, box_h: float = 0.0, subheader: str = "", is_ph: bool = False) -> None:
                tf_obj.clear()
                tf_obj.word_wrap = True
                eff_pt = pt_sz
                if box_w > 0.5 and box_h > 0.5 and b_items:
                    for cand_pt in (pt_sz, pt_sz - 1.0, pt_sz - 2.0, 12.5):
                        pt_try = max(12.5, cand_pt)
                        cpl = max(14.0, (box_w * 72.0 - 12.0) / (pt_try * 0.55))
                        est_lines = (1.4 if subheader else 0.0) + sum(
                            max(1.0, (sum(1.85 if ord(ch) > 0x2E80 else 1.0 for ch in str(b).strip()) + 3.0) / cpl)
                            for b in b_items
                        )
                        eff_pt = pt_try
                        if (est_lines * pt_try * 1.24 + len(b_items) * 6.0) / 72.0 <= box_h * 0.94:
                            break
                first_p = True
                if subheader:
                    ps = tf_obj.paragraphs[0]
                    first_p = False
                    ps.text = subheader
                    ps.space_after = Pt(5.0)
                    if is_ph:
                        suppress_paragraph_bullet(ps)
                    for r in ps.runs:
                        set_run_font(r, font_name, is_cjk=is_cjk_ins)
                        r.font.size = Pt(eff_pt + 1.0)
                        r.font.bold = True
                        r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
                for b in b_items:
                    p = tf_obj.paragraphs[0] if first_p else tf_obj.add_paragraph()
                    first_p = False
                    b_s = str(b).strip()
                    if is_ph:
                        p.text = b_s.lstrip("•▪").strip() if b_s.startswith(("•", "▪")) else b_s
                    else:
                        p.text = f"• {b_s}" if not b_s.startswith(("•", "-", "▪")) else b_s
                    p.space_after = Pt(5.0 if eff_pt <= 13.0 else 6.0)
                    for r in p.runs:
                        set_run_font(r, font_name, is_cjk=is_cjk_ins)
                        r.font.size = Pt(eff_pt)
                        r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

            if fig_obj and fig_obj.get("image_path") and Path(str(fig_obj["image_path"])).exists():
                img_p = Path(str(fig_obj["image_path"]))
                cap_h = 0.44 if fig_obj.get("caption") else 0.0
                if bullets:
                    lw = avail_w * 0.42
                    rx_f, rw_f = 0.55 + lw + 0.28, avail_w - lw - 0.28
                    tb_b = sl.shapes.add_textbox(Inches(0.55), Inches(content_top), Inches(lw), Inches(avail_h))
                    _write_ins_bullets(tb_b.text_frame, bullets, 14.5, box_w=lw, box_h=avail_h)
                else:
                    rx_f, rw_f = 0.55, avail_w
                add_fitted_pic(sl, img_p, rx_f, content_top, rw_f, max(1.4, avail_h - cap_h - 0.06))
                if fig_obj.get("caption"):
                    ev_tag = f"[{fig_obj['evidence_type']}] " if fig_obj.get("evidence_type") else ""
                    tb_cap = sl.shapes.add_textbox(Inches(rx_f), Inches(content_bottom - cap_h), Inches(rw_f), Inches(cap_h))
                    tb_cap.text_frame.word_wrap = True
                    pcap = tb_cap.text_frame.paragraphs[0]
                    pcap.alignment = PP_ALIGN.CENTER
                    pcap.text = f"{ev_tag}{fig_obj['caption']}"
                    for r in pcap.runs:
                        set_run_font(r, font_name, is_cjk=is_cjk_ins)
                        r.font.size = Pt(10.5)
                        r.font.italic = True
                        r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
            elif tbl_obj and tbl_obj.get("headers") and tbl_obj.get("rows"):
                hdrs = [str(h) for h in tbl_obj["headers"]]
                raw_rws = list(tbl_obj["rows"])
                hl_r = tbl_obj.get("highlight_row")
                hl_idx: Optional[int] = int(hl_r) if hl_r is not None else None
                if len(raw_rws) > 10 and hl_idx is not None and 10 <= hl_idx < len(raw_rws):
                    rws = raw_rws[:9] + [raw_rws[hl_idx]]
                    hl_idx = 9
                else:
                    rws = raw_rws[:10]
                n_r, n_c = len(rws) + 1, len(hdrs)
                row_u = 0.34 if len(rws) > 6 else 0.42
                cell_pt = 10.5 if len(rws) > 6 else 11.5
                th = min(avail_h * (0.62 if bullets else 0.88), row_u * n_r + 0.24)
                tbl = sl.shapes.add_table(n_r, n_c, Inches(0.55), Inches(content_top), Inches(avail_w), Inches(th)).table
                pri_hex = extract_master_primary_hex(prs)
                pri_rgb = RGBColor(int(pri_hex[1:3], 16), int(pri_hex[3:5], 16), int(pri_hex[5:7], 16))
                hdr_txt_rgb = contrast_text_rgb(pri_hex)
                for ci, htxt in enumerate(hdrs):
                    c = tbl.cell(0, ci)
                    c.fill.solid()
                    c.fill.fore_color.rgb = pri_rgb
                    c.text = htxt
                    for p in c.text_frame.paragraphs:
                        p.alignment = PP_ALIGN.CENTER
                        for r in p.runs:
                            set_run_font(r, font_name, is_cjk=is_cjk_ins)
                            r.font.size = Pt(cell_pt + 0.5)
                            r.font.bold = True
                            r.font.color.rgb = hdr_txt_rgb
                for ri, rdata in enumerate(rws, start=1):
                    is_hl = (hl_idx is not None and (ri - 1) == hl_idx)
                    for ci in range(n_c):
                        c = tbl.cell(ri, ci)
                        c.fill.solid()
                        c.fill.fore_color.rgb = RGBColor(0xDC, 0xFC, 0xE7) if is_hl else (RGBColor(0xF8, 0xFA, 0xFC) if ri % 2 == 0 else RGBColor(0xFF, 0xFF, 0xFF))
                        c.text = str(rdata[ci]) if ci < len(rdata) else ""
                        for p in c.text_frame.paragraphs:
                            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                            for r in p.runs:
                                set_run_font(r, font_name, is_cjk=is_cjk_ins)
                                r.font.size = Pt(cell_pt)
                                r.font.bold = is_hl
                                r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
                if bullets:
                    bt = content_top + th + 0.18
                    bh_t = max(0.85, content_bottom - bt)
                    tb_b = sl.shapes.add_textbox(Inches(0.55), Inches(bt), Inches(avail_w), Inches(bh_t))
                    _write_ins_bullets(tb_b.text_frame, bullets, 13.5, box_w=avail_w, box_h=bh_t)
            elif has_two_cols:
                dual_phs = sorted(
                    [ph for ph in sl.placeholders if ph.placeholder_format.idx not in kept and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))],
                    key=lambda p: p.left,
                )
                if len(dual_phs) >= 2:
                    kept.add(dual_phs[0].placeholder_format.idx)
                    kept.add(dual_phs[1].placeholder_format.idx)
                    r_edge = (dual_phs[1].left + dual_phs[1].width) / EMU_PER_INCH
                    if sw_in > 11.5 and r_edge < sw_in * 0.78:
                        cw_in = (avail_w - 0.36) / 2.0
                        set_ph_rect(dual_phs[0], left=Inches(0.55), top=Inches(content_top), width=Inches(cw_in), height=Inches(avail_h))
                        set_ph_rect(dual_phs[1], left=Inches(0.55 + cw_in + 0.36), top=Inches(content_top), width=Inches(cw_in), height=Inches(avail_h))
                    else:
                        for dph in dual_phs[:2]:
                            new_top = Inches(content_top) if dph.top < Inches(content_top) else dph.top
                            max_h = int(max(1.5, content_bottom - (new_top / EMU_PER_INCH)) * EMU_PER_INCH)
                            new_h = min(dph.height, max_h)
                            if new_top != dph.top or new_h != dph.height:
                                set_ph_rect(dph, top=new_top, height=new_h)
                    _write_ins_bullets(dual_phs[0].text_frame, left_b, 14.5, box_w=dual_phs[0].width / EMU_PER_INCH, box_h=dual_phs[0].height / EMU_PER_INCH, subheader=str(op.get("left_title") or ""), is_ph=True)
                    _write_ins_bullets(dual_phs[1].text_frame, right_b, 14.5, box_w=dual_phs[1].width / EMU_PER_INCH, box_h=dual_phs[1].height / EMU_PER_INCH, subheader=str(op.get("right_title") or ""), is_ph=True)
                else:
                    cw = (avail_w - 0.36) / 2.0
                    tb_l = sl.shapes.add_textbox(Inches(0.55), Inches(content_top), Inches(cw), Inches(avail_h))
                    tb_r = sl.shapes.add_textbox(Inches(0.55 + cw + 0.36), Inches(content_top), Inches(cw), Inches(avail_h))
                    _write_ins_bullets(tb_l.text_frame, left_b, 14.5, box_w=cw, box_h=avail_h, subheader=str(op.get("left_title") or ""))
                    _write_ins_bullets(tb_r.text_frame, right_b, 14.5, box_w=cw, box_h=avail_h, subheader=str(op.get("right_title") or ""))
            elif bullets:
                body_ph = next(
                    (ph for ph in sl.placeholders if ph.placeholder_format.idx not in kept and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))),
                    None,
                )
                if body_ph is not None:
                    kept.add(body_ph.placeholder_format.idx)
                    if sw_in > 11.5 and (body_ph.width / EMU_PER_INCH) < sw_in * 0.74:
                        set_ph_rect(body_ph, left=Inches(0.55), top=Inches(content_top), width=Inches(avail_w), height=Inches(avail_h))
                    else:
                        new_top = Inches(content_top) if body_ph.top < Inches(content_top) else body_ph.top
                        max_h = int(max(1.5, content_bottom - (new_top / EMU_PER_INCH)) * EMU_PER_INCH)
                        new_h = min(body_ph.height, max_h)
                        if new_top != body_ph.top or new_h != body_ph.height:
                            set_ph_rect(body_ph, top=new_top, height=new_h)
                    _write_ins_bullets(body_ph.text_frame, bullets, 15.0, box_w=body_ph.width / EMU_PER_INCH, box_h=body_ph.height / EMU_PER_INCH, is_ph=True)
                else:
                    tf = sl.shapes.add_textbox(Inches(0.60), Inches(content_top), Inches(sw_in - 1.2), Inches(avail_h)).text_frame
                    _write_ins_bullets(tf, bullets, 15.0, box_w=sw_in - 1.2, box_h=avail_h)

            remove_unused_placeholders(sl, kept)

            if op.get("citation"):
                tb_c = sl.shapes.add_textbox(Inches(0.55), Inches(cit_y), Inches(sw_in - 1.5), Inches(0.30))
                tb_c.text_frame.word_wrap = True
                pc = tb_c.text_frame.paragraphs[0]
                pc.text = str(op["citation"])
                for r in pc.runs:
                    set_run_font(r, font_name, is_cjk=is_cjk_ins)
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

            if op.get("speaker_notes"):
                sl.notes_slide.notes_text_frame.text = format_notes_value(op["speaker_notes"], is_zh=is_cjk_ins)

            # Move newly appended slide to insert_at (1-based) if specified
            insert_at = op.get("insert_at")
            final_pos = len(prs.slides)
            if insert_at is not None:
                target_idx = max(0, min(len(prs.slides) - 1, int(insert_at) - 1))
                sld_id_lst = prs.slides._sldIdLst
                elem = sld_id_lst[-1]
                sld_id_lst.remove(elem)
                sld_id_lst.insert(target_idx, elem)
                final_pos = target_idx + 1
            rec["slide_number"] = final_pos
            rec["after"] = f"inserted '{title_txt}' at slide {final_pos}"
            modified_slides.add(final_pos)

        elif action == "add_citation_strip":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sw_in = prs.slide_width / EMU_PER_INCH
                sh_in = prs.slide_height / EMU_PER_INCH
                cit_txt = str(op.get("citation") or "")
                is_cjk_c = has_cjk(cit_txt)
                cit_font = pick_edit_font(cit_txt, fallback="Arial")
                footer_tops = [
                    sh_p.top / EMU_PER_INCH
                    for sh_p in sl.placeholders
                    if any(k in str(sh_p.placeholder_format.type).upper() for k in ("FOOTER", "SLIDE_NUMBER", "DATE"))
                    and (sh_p.top / EMU_PER_INCH) > sh_in * 0.75
                ]
                cit_y = (min(footer_tops) - 0.34) if footer_tops else (sh_in - 0.44)
                tb = sl.shapes.add_textbox(Inches(0.55), Inches(max(0.5, cit_y)), Inches(sw_in - 1.5), Inches(0.32))
                tb.text_frame.word_wrap = True
                p = tb.text_frame.paragraphs[0]
                p.text = cit_txt
                for r in p.runs:
                    set_run_font(r, cit_font, is_cjk=is_cjk_c)
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                rec["slide_number"] = sn
                rec["after"] = p.text
                modified_slides.add(sn)

        elif action == "delete_slide":
            sn = int(op.get("slide_number", 1))
            idx_del = sn - 1
            if idx_del < 0 or idx_del >= len(prs.slides):
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sld_id_lst = prs.slides._sldIdLst
                sld_id = sld_id_lst[idx_del]
                prs.part.drop_rel(sld_id.rId)
                sld_id_lst.remove(sld_id)
                rec["slide_number"] = sn
                rec["after"] = "deleted"

        elif action == "reorder_slides":
            order = [int(x) - 1 for x in (op.get("new_order") or [])]
            if sorted(order) != list(range(len(prs.slides))):
                rec["status"], rec["error"] = "failed", f"Invalid new_order {op.get('new_order')} for {len(prs.slides)} slides."
            else:
                sld_id_lst = prs.slides._sldIdLst
                elems = list(sld_id_lst)
                for e in elems:
                    sld_id_lst.remove(e)
                for oi in order:
                    sld_id_lst.append(elems[oi])
                rec["after"] = op.get("new_order")
        else:
            rec["status"], rec["error"] = "failed", f"Unsupported op '{action}'."

        records.append(rec)

    return {
        "schema_version": "1.1.0",
        "source_preserving": True,
        "summary": {
            "initial_slide_count": initial_count,
            "final_slide_count": len(prs.slides),
            "total_operations": len(ops),
            "applied": sum(1 for r in records if r["status"] == "applied"),
            "failed": sum(1 for r in records if r["status"] == "failed"),
            "modified_slide_numbers": sorted(modified_slides),
        },
        "operations": records,
    }


def record_version_snapshots(
    snapshot_dir: Path,
    in_pptx: Path,
    out_pptx: Path,
    version_label: str,
    reason: str,
    clog_path: Path,
) -> Path:
    snapshot_dir.mkdir(parents=True, exist_ok=True)
    hist_path = snapshot_dir / "version_history.json"
    hist = json.loads(hist_path.read_text(encoding="utf-8-sig")) if hist_path.exists() else {"schema_version": "1.0.0", "versions": []}
    versions: List[Dict[str, Any]] = hist["versions"]

    in_sha = sha256_file(in_pptx)
    if not versions:
        v0_path = snapshot_dir / f"v001_base_{in_pptx.name}"
        shutil.copy2(str(in_pptx), str(v0_path))
        versions.append({
            "version_id": "v001",
            "label": "initial_base",
            "parent_version": None,
            "timestamp_utc": datetime.now(timezone.utc).isoformat(),
            "snapshot_path": str(v0_path),
            "sha256": in_sha,
            "reason": "Pre-edit baseline snapshot",
            "changelog_path": None,
        })

    next_num = len(versions) + 1
    vid = f"v{next_num:03d}"
    snap_out = snapshot_dir / f"{vid}_{version_label}_{out_pptx.name}"
    shutil.copy2(str(out_pptx), str(snap_out))
    versions.append({
        "version_id": vid,
        "label": version_label,
        "parent_version": versions[-1]["version_id"],
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "snapshot_path": str(snap_out),
        "sha256": sha256_file(snap_out),
        "reason": reason,
        "changelog_path": str(clog_path),
    })
    hist_path.write_text(json.dumps(hist, ensure_ascii=False, indent=2), encoding="utf-8")
    return hist_path


def build_evidence_map_from_deck(
    prs: Any,
    in_p: Path,
    out_p: Path,
    raw_ops: Any,
    ops: List[Dict[str, Any]],
    clog: Dict[str, Any],
    base_ev: Optional[Dict[str, Any]] = None,
    case_id_override: str = "",
) -> Dict[str, Any]:
    """Emit a slide-aligned slide_evidence_map.json for Mode B edited decks (inheriting base evidence when supplied)."""
    base_by_title: Dict[str, Dict[str, Any]] = {}
    base_by_idx: Dict[int, Dict[str, Any]] = {}
    if isinstance(base_ev, dict):
        for s_rec in base_ev.get("slides") or []:
            if s_rec.get("title"):
                base_by_title[str(s_rec["title"]).strip()] = s_rec
            if s_rec.get("slide_number") is not None:
                base_by_idx[int(s_rec["slide_number"])] = s_rec

    op_meta_by_slide: Dict[int, Dict[str, Any]] = {}
    op_meta_by_title: Dict[str, Dict[str, Any]] = {}
    for op, rec in zip(ops, clog.get("operations") or []):
        if rec.get("status") != "applied":
            continue
        meta_patch = {k: op[k] for k in ("source_refs", "narrative_role", "claim", "citation") if op.get(k)}
        if not meta_patch:
            continue
        sn = rec.get("slide_number") or op.get("slide_number")
        if sn is not None:
            op_meta_by_slide.setdefault(int(sn), {}).update(meta_patch)
        if op.get("title"):
            op_meta_by_title.setdefault(str(op["title"]).strip(), {}).update(meta_patch)
        if op.get("new_title"):
            op_meta_by_title.setdefault(str(op["new_title"]).strip(), {}).update(meta_patch)

    slides_ev: List[Dict[str, Any]] = []
    for si, sl in enumerate(prs.slides, start=1):
        title_txt = sl.shapes.title.text.strip() if (sl.shapes.title and sl.shapes.title.has_text_frame) else ""
        if not title_txt:
            first_tf = next((s.text_frame.text.strip() for s in sl.shapes if s.has_text_frame and s.text_frame.text.strip()), "")
            title_txt = first_tf.splitlines()[0][:120] if first_tf else f"Slide {si}"

        all_sh = list(iter_all_shapes(sl.shapes))
        fig_cnt = sum(1 for s in all_sh if is_picture_shape(s))
        has_tbl = any(s.has_table for s in all_sh)
        notes_txt = sl.notes_slide.notes_text_frame.text.strip() if (sl.has_notes_slide and sl.notes_slide.notes_text_frame) else ""
        cit_strips = [
            s.text_frame.text.strip()
            for s in all_sh
            if s.has_text_frame and any(p in s.text_frame.text for p in ("Source:", "来源："))
        ]

        inherited = base_by_title.get(title_txt) or (base_by_idx.get(si) if len(prs.slides) == len(base_by_idx) else None) or {}
        patched = op_meta_by_title.get(title_txt) or op_meta_by_slide.get(si) or {}

        refs = list(patched.get("source_refs") or inherited.get("source_refs") or [])
        if not refs and cit_strips:
            refs = [{"citation_strip": cit_strips[0], "evidence_type": "in_deck_citation"}]
        elif not refs and patched.get("citation"):
            refs = [{"citation_strip": str(patched["citation"]), "evidence_type": "edit_op_citation"}]
        elif not refs:
            refs = [{"file": in_p.name, "section": f"Starting deck slide {si}", "evidence_type": "starting_deck_preserved"}]

        slides_ev.append({
            "slide_number": si,
            "section": inherited.get("section") or ("title" if si == 1 else "edited_content"),
            "narrative_role": patched.get("narrative_role") or inherited.get("narrative_role") or ("title_hook" if si == 1 else "edited_slide"),
            "layout_used": sl.slide_layout.name,
            "title": title_txt,
            "claim": patched.get("claim") or inherited.get("claim") or title_txt,
            "has_figure": fig_cnt > 0,
            "figure_count": fig_cnt,
            "has_table": has_tbl,
            "has_speaker_notes": bool(notes_txt),
            "citation_strip": cit_strips[0] if cit_strips else None,
            "source_refs": refs,
        })

    cid = (
        case_id_override
        or (raw_ops.get("case_id") if isinstance(raw_ops, dict) else None)
        or (base_ev.get("case_id") if isinstance(base_ev, dict) else None)
    )
    sources = (
        (raw_ops.get("sources") if isinstance(raw_ops, dict) and raw_ops.get("sources") else None)
        or (base_ev.get("sources") if isinstance(base_ev, dict) and base_ev.get("sources") else None)
        or [{"id": "S_BASE", "file": in_p.name, "notes": "Starting PPTX deck edited in place"}]
    )
    return {
        "schema_version": "1.2.0",
        "mode": "surgical_in_place_edit",
        "case_id": cid,
        "edited_from": str(in_p),
        "edited_from_sha256": sha256_file(in_p),
        "output_pptx": str(out_p),
        "output_pptx_sha256": sha256_file(out_p),
        "slide_count": len(slides_ev),
        "sources": sources,
        "slides": slides_ev,
        "uncertainties": list(base_ev.get("uncertainties", [])) if isinstance(base_ev, dict) else [],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply surgical in-place edits to an existing PPTX deck with optional version snapshots & evidence map.")
    parser.add_argument("--input-pptx", required=True)
    parser.add_argument("--ops", required=True)
    parser.add_argument("--out-pptx", required=True)
    parser.add_argument("--out-changelog", required=True)
    parser.add_argument("--snapshot-dir", default="", help="Optional directory to store versioned snapshots & version_history.json")
    parser.add_argument("--out-evidence", default="", help="Optional updated slide_evidence_map.json output path for Mode B")
    parser.add_argument("--base-evidence", default="", help="Optional prior slide_evidence_map.json to inherit slide provenance from")
    parser.add_argument("--case-id", default="", help="Optional case_id override for --out-evidence")
    args = parser.parse_args()

    from pptx import Presentation  # type: ignore

    in_p = Path(args.input_pptx)
    prs = Presentation(str(in_p))
    raw_ops = json.loads(Path(args.ops).read_text(encoding="utf-8-sig"))
    ops = raw_ops["operations"] if isinstance(raw_ops, dict) and "operations" in raw_ops else raw_ops
    v_label = str(raw_ops.get("version_label") or "edit") if isinstance(raw_ops, dict) else "edit"
    v_reason = str(raw_ops.get("reason") or "Surgical in-place edit") if isinstance(raw_ops, dict) else "Surgical in-place edit"

    clog = apply_ops(prs, ops)
    clog["input_pptx"] = str(in_p)
    clog["input_pptx_sha256"] = sha256_file(in_p)
    clog["version_label"] = v_label
    clog["reason"] = v_reason

    out_p = Path(args.out_pptx)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_p))
    clog["output_pptx"] = str(out_p)
    clog["output_pptx_sha256"] = sha256_file(out_p)

    out_c = Path(args.out_changelog)
    out_c.parent.mkdir(parents=True, exist_ok=True)
    if args.snapshot_dir:
        hist_p = record_version_snapshots(Path(args.snapshot_dir), in_p, out_p, v_label, v_reason, out_c)
        clog["version_history_path"] = str(hist_p)
    if args.out_evidence:
        base_ev = json.loads(Path(args.base_evidence).read_text(encoding="utf-8-sig")) if (args.base_evidence and Path(args.base_evidence).exists()) else None
        ev_doc = build_evidence_map_from_deck(prs, in_p, out_p, raw_ops, ops, clog, base_ev=base_ev, case_id_override=args.case_id)
        out_ev_p = Path(args.out_evidence)
        out_ev_p.parent.mkdir(parents=True, exist_ok=True)
        out_ev_p.write_text(json.dumps(ev_doc, ensure_ascii=False, indent=2), encoding="utf-8")
        clog["evidence_map_path"] = str(out_ev_p)
    out_c.write_text(json.dumps(clog, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(clog["summary"], ensure_ascii=False, indent=2))
    return 0 if clog["summary"]["failed"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
