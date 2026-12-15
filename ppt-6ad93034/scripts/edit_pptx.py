#!/usr/bin/env python3
"""Surgical In-Place PPTX Editor with Pre-Edit Snapshotting & Version History.

Preserves original Slide Master, Slide Layouts, theme colors/fonts, and ALL untouched slides.
Supported operations (10 total):
  - update_title / replace_title
  - update_bullets / replace_bullets
  - replace_text
  - update_notes
  - replace_image (exact native aspect-ratio lock)
  - update_table_cell (preserves cell run styling)
  - insert_slide (instantiates natively on target layout at insert_at position with title, bullets, optional figure/table, citation & notes)
  - add_citation_strip
  - delete_slide
  - reorder_slides

Optionally archives pre-edit and post-edit snapshots into --snapshot-dir and appends verified
SHA256 entries to version_history.json for deterministic diff & rollback.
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


def pick_layout_for_insert(prs: Any, layout_type: str, layout_index: Optional[int]) -> Any:
    layouts = prs.slide_layouts
    if layout_index is not None and 0 <= int(layout_index) < len(layouts):
        return layouts[int(layout_index)]
    lt = layout_type.lower()
    if lt == "title":
        return layouts[0]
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


def _set_ph_rect(shape: Any, left: Optional[int] = None, top: Optional[int] = None, width: Optional[int] = None, height: Optional[int] = None) -> None:
    cur_l, cur_t, cur_w, cur_h = int(shape.left), int(shape.top), int(shape.width), int(shape.height)
    shape.left = cur_l if left is None else int(left)
    shape.top = cur_t if top is None else int(top)
    shape.width = cur_w if width is None else int(width)
    shape.height = cur_h if height is None else int(height)


def _bind_run_font(run: Any, font_name: str) -> None:
    from pptx.oxml.ns import qn  # type: ignore
    from pptx.oxml.xmlchemy import OxmlElement  # type: ignore

    run.font.name = font_name
    try:
        rPr = run._r.get_or_add_rPr()
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = OxmlElement("a:ea")
            latin = rPr.find(qn("a:latin"))
            if latin is not None:
                latin.addnext(ea)
            else:
                rPr.append(ea)
        ea.set("typeface", font_name)
    except Exception:
        pass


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
                    p0 = target_sh.text_frame.paragraphs[0]
                    new_t = str(op["new_title"])
                    if p0.runs:
                        p0.runs[0].text = new_t
                        for extra_r in p0.runs[1:]:
                            extra_r.text = ""
                    else:
                        p0.text = new_t
                    rec["after"] = target_sh.text_frame.text
                    modified_slides.add(sn)

        elif action in {"update_bullets", "replace_bullets"}:
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                body_sh = next(
                    (s for s in sl.shapes if s.has_text_frame and s != sl.shapes.title and "Source:" not in s.text_frame.text and "Key Claim:" not in s.text_frame.text),
                    None,
                )
                if body_sh is None:
                    rec["status"], rec["error"] = "failed", f"No body text shape found on slide {sn}."
                else:
                    rec["slide_number"] = sn
                    rec["before"] = body_sh.text_frame.text[:300]
                    tf = body_sh.text_frame
                    bullets_list = list(op.get("bullets") or [])
                    fname, fsize = "Arial", Pt(15)
                    for p in tf.paragraphs:
                        for r in p.runs:
                            if r.font.name:
                                fname = r.font.name
                            if r.font.size:
                                fsize = r.font.size
                            break
                        break
                    fname = pick_edit_font(" ".join(str(b) for b in bullets_list), fallback=fname)
                    is_ph = bool(getattr(body_sh, "is_placeholder", False))
                    tf.clear()
                    tf.word_wrap = True
                    for bi, b in enumerate(bullets_list):
                        p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
                        b_s = str(b).strip()
                        if is_ph:
                            p.text = b_s.lstrip("•▪- ").strip() if b_s.startswith(("• ", "▪ ", "- ")) else b_s
                        else:
                            p.text = f"• {b_s}" if not b_s.startswith(("•", "-", "▪")) else b_s
                        p.space_after = Pt(6)
                        for r in p.runs:
                            _bind_run_font(r, fname)
                            r.font.size = fsize
                    rec["after"] = tf.text[:300]
                    modified_slides.add(sn)

        elif action == "replace_text":
            find_s, repl_s = str(op.get("find", "")), str(op.get("replace", ""))
            scope_sn = op.get("slide_number")
            hits = 0
            for s_i, sl in enumerate(prs.slides, start=1):
                if scope_sn is not None and s_i != int(scope_sn):
                    continue
                for sh in sl.shapes:
                    if sh.has_text_frame:
                        for p in sh.text_frame.paragraphs:
                            if find_s in p.text:
                                if any(find_s in r.text for r in p.runs):
                                    for r in p.runs:
                                        if find_s in r.text:
                                            r.text = r.text.replace(find_s, repl_s)
                                            hits += 1
                                else:
                                    p.text = p.text.replace(find_s, repl_s)
                                    hits += 1
                                modified_slides.add(s_i)
                    if sh.has_table:
                        for row in sh.table.rows:
                            for cell in row.cells:
                                if find_s in cell.text:
                                    cell.text = cell.text.replace(find_s, repl_s)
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
                ns.notes_text_frame.text = str(op.get("new_notes") or "")
                rec["after"] = ns.notes_text_frame.text[:250]
                modified_slides.add(sn)

        elif action in {"replace_image", "add_image"}:
            sn = int(op.get("slide_number", 1))
            img_p = Path(str(op.get("image_path") or ""))
            sl = get_slide(prs, sn)
            if sl is None or not img_p.exists():
                rec["status"], rec["error"] = "failed", f"Invalid slide {sn} or missing image {img_p}."
            else:
                old_pic = next((s for s in sl.shapes if s.shape_type == 13), None) if action == "replace_image" else None
                if old_pic is not None:
                    from PIL import Image  # type: ignore

                    l, t, max_w, max_h = old_pic.left, old_pic.top, old_pic.width, old_pic.height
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
                    box = op.get("box_in")
                    if isinstance(box, list) and len(box) == 4:
                        bl, bt, bw, bh = [float(v) for v in box]
                    else:
                        bl, bt, bw, bh = sw_in * 0.52, 1.45, sw_in * 0.43, max(2.2, sh_in - 2.35)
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
                tbl_sh = next((s for s in sl.shapes if s.has_table), None)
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
                        new_val = str(op.get("new_text") or "")
                        p0 = cell.text_frame.paragraphs[0]
                        if p0.runs:
                            p0.runs[0].text = new_val
                            for extra_r in p0.runs[1:]:
                                extra_r.text = ""
                        else:
                            p0.text = new_val
                        rec["after"] = cell.text
                        modified_slides.add(sn)

        elif action == "insert_slide":
            from pptx.enum.text import PP_ALIGN  # type: ignore

            fig_obj = op.get("figure") if isinstance(op.get("figure"), dict) else ({"image_path": op["image_path"]} if op.get("image_path") else None)
            tbl_obj = op.get("table") if isinstance(op.get("table"), dict) else None
            inferred_ltype = str(op.get("layout_type") or ("figure_focus" if fig_obj else ("table_slide" if tbl_obj else "content")))
            layout = pick_layout_for_insert(prs, inferred_ltype, op.get("layout_index"))
            sl = prs.slides.add_slide(layout)
            kept = set()
            sw_in = prs.slide_width / EMU_PER_INCH
            sh_in = prs.slide_height / EMU_PER_INCH
            title_txt = str(op.get("title") or "New Slide").strip()
            bullets = list(op.get("bullets") or [])
            text_blob = " ".join([title_txt, *(str(b) for b in bullets), str(op.get("citation") or "")])
            font_name = str(op.get("font_name") or pick_edit_font(text_blob, fallback="Arial"))

            content_top = 1.35
            if sl.shapes.title is not None:
                kept.add(sl.shapes.title.placeholder_format.idx)
                sl.shapes.title.text_frame.word_wrap = True
                sl.shapes.title.text = title_txt
                for p in sl.shapes.title.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.name = font_name
                        if len(title_txt) > 54:
                            r.font.size = Pt(22)
                content_top = max(1.25, min(1.85, (sl.shapes.title.top + sl.shapes.title.height) / EMU_PER_INCH + 0.16))
            else:
                tb_t = sl.shapes.add_textbox(Inches(0.55), Inches(0.40), Inches(sw_in - 1.1), Inches(0.70))
                p0 = tb_t.text_frame.paragraphs[0]
                p0.text = title_txt
                for r in p0.runs:
                    r.font.name = font_name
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

            def _write_ins_bullets(tf_obj: Any, b_items: List[str], pt_sz: float = 15.0, is_ph: bool = False) -> None:
                tf_obj.clear()
                tf_obj.word_wrap = True
                for bi, b in enumerate(b_items):
                    p = tf_obj.paragraphs[0] if bi == 0 else tf_obj.add_paragraph()
                    b_s = str(b).strip()
                    if is_ph:
                        p.text = b_s.lstrip("•▪- ").strip() if b_s.startswith(("• ", "▪ ", "- ")) else b_s
                    else:
                        p.text = f"• {b_s}" if not b_s.startswith(("•", "-", "▪")) else b_s
                    p.space_after = Pt(6)
                    for r in p.runs:
                        _bind_run_font(r, font_name)
                        r.font.size = Pt(pt_sz)
                        r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

            if fig_obj and fig_obj.get("image_path") and Path(str(fig_obj["image_path"])).exists():
                img_p = Path(str(fig_obj["image_path"]))
                if bullets:
                    lw = avail_w * 0.42
                    tb_b = sl.shapes.add_textbox(Inches(0.55), Inches(content_top), Inches(lw), Inches(avail_h))
                    _write_ins_bullets(tb_b.text_frame, bullets, 14.5)
                    add_fitted_pic(sl, img_p, 0.55 + lw + 0.28, content_top, avail_w - lw - 0.28, avail_h)
                else:
                    add_fitted_pic(sl, img_p, 0.55, content_top, avail_w, avail_h)
            elif tbl_obj and tbl_obj.get("headers") and tbl_obj.get("rows"):
                hdrs = [str(h) for h in tbl_obj["headers"]]
                rws = list(tbl_obj["rows"])[:7]
                n_r, n_c = len(rws) + 1, len(hdrs)
                th = min(avail_h * (0.62 if bullets else 0.88), 0.42 * n_r + 0.24)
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
                            r.font.name = font_name
                            r.font.size = Pt(12.0)
                            r.font.bold = True
                            r.font.color.rgb = hdr_txt_rgb
                for ri, rdata in enumerate(rws, start=1):
                    for ci in range(n_c):
                        c = tbl.cell(ri, ci)
                        c.fill.solid()
                        c.fill.fore_color.rgb = RGBColor(0xF8, 0xFA, 0xFC) if ri % 2 == 0 else RGBColor(0xFF, 0xFF, 0xFF)
                        c.text = str(rdata[ci]) if ci < len(rdata) else ""
                        for p in c.text_frame.paragraphs:
                            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                            for r in p.runs:
                                r.font.name = font_name
                                r.font.size = Pt(11.5)
                                r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
                if bullets:
                    bt = content_top + th + 0.20
                    tb_b = sl.shapes.add_textbox(Inches(0.55), Inches(bt), Inches(avail_w), Inches(max(0.85, content_bottom - bt)))
                    _write_ins_bullets(tb_b.text_frame, bullets, 13.5)
            elif bullets:
                body_ph = next(
                    (ph for ph in sl.placeholders if ph.placeholder_format.idx not in kept and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))),
                    None,
                )
                if body_ph is not None:
                    kept.add(body_ph.placeholder_format.idx)
                    max_h = int(max(1.5, content_bottom - (body_ph.top / EMU_PER_INCH)) * EMU_PER_INCH)
                    if body_ph.height > max_h:
                        _set_ph_rect(body_ph, height=max_h)
                    tf = body_ph.text_frame
                    _write_ins_bullets(tf, bullets, 15.0, is_ph=True)
                else:
                    tf = sl.shapes.add_textbox(Inches(0.60), Inches(content_top), Inches(sw_in - 1.2), Inches(avail_h)).text_frame
                    _write_ins_bullets(tf, bullets, 15.0, is_ph=False)

            remove_unused_placeholders(sl, kept)

            if op.get("citation"):
                tb_c = sl.shapes.add_textbox(Inches(0.55), Inches(cit_y), Inches(sw_in - 1.5), Inches(0.30))
                pc = tb_c.text_frame.paragraphs[0]
                pc.text = str(op["citation"])
                for r in pc.runs:
                    r.font.name = font_name
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

            if op.get("speaker_notes"):
                sl.notes_slide.notes_text_frame.text = str(op["speaker_notes"])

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
                cit_font = pick_edit_font(cit_txt, fallback="Arial")
                tb = sl.shapes.add_textbox(Inches(0.55), Inches(sh_in - 0.44), Inches(sw_in - 1.5), Inches(0.32))
                p = tb.text_frame.paragraphs[0]
                p.text = cit_txt
                for r in p.runs:
                    r.font.name = cit_font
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


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply surgical in-place edits to an existing PPTX deck with optional version snapshots.")
    parser.add_argument("--input-pptx", required=True)
    parser.add_argument("--ops", required=True)
    parser.add_argument("--out-pptx", required=True)
    parser.add_argument("--out-changelog", required=True)
    parser.add_argument("--snapshot-dir", default="", help="Optional directory to store versioned snapshots & version_history.json")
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
    out_c.write_text(json.dumps(clog, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(clog["summary"], ensure_ascii=False, indent=2))
    return 0 if clog["summary"]["failed"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
