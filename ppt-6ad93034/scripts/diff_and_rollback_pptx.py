#!/usr/bin/env python3
"""Slide-by-Slide PPTX Diff & Verified Version Rollback Engine.

Subcommands:
  diff     — Compare --before <v1.pptx> vs --after <v2.pptx> across Slide Master, theme colors,
             slide counts, and per-slide titles/text/tables/images/speaker notes. Optionally verifies
             that untouched slides and Slide Master remained 100% invariant (--expected-modified).
  rollback — Restore a prior version from version_history.json with SHA256 integrity verification
             and log the rollback event cleanly in version_history.json.
"""

from __future__ import annotations

import argparse
import difflib
import hashlib
import json
import shutil
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Set


EMU_PER_INCH = 914400.0
DRAWING_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def extract_theme_colors(prs: Any) -> Dict[str, str]:
    colors: Dict[str, str] = {}
    try:
        for rel in prs.slide_masters[0].part.rels.values():
            if "theme" in rel.reltype:
                root = ET.fromstring(rel.target_part.blob)
                clr = root.find(".//a:clrScheme", DRAWING_NS)
                if clr is not None:
                    for ch in clr:
                        tag = ch.tag.split("}")[-1]
                        srgb = ch.find("a:srgbClr", DRAWING_NS)
                        sysclr = ch.find("a:sysClr", DRAWING_NS)
                        val = srgb.attrib.get("val") if srgb is not None else (sysclr.attrib.get("lastClr") if sysclr is not None else None)
                        if val and len(val) == 6:
                            colors[tag] = "#" + val.upper()
                break
    except Exception:
        pass
    return colors


def iter_all_shapes(shapes: Any):
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):
            yield from iter_all_shapes(sh.shapes)


def fingerprint_slide(slide: Any) -> Dict[str, Any]:
    title = slide.shapes.title.text.strip() if (slide.shapes.title and slide.shapes.title.has_text_frame) else ""
    texts: List[str] = []
    tables: List[List[List[str]]] = []
    img_hashes: List[str] = []
    for sh in iter_all_shapes(slide.shapes):
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                texts.append(t)
        if sh.has_table:
            tables.append([[c.text.strip() for c in row.cells] for row in sh.table.rows])
        if sh.shape_type == 13 or (sh.shape_type == 14 and sh._element.xpath(".//*[local-name()='blip']")):
            try:
                img_hashes.append(hashlib.sha256(sh.image.blob).hexdigest()[:16])
            except Exception:
                img_hashes.append("img")
    notes = slide.notes_slide.notes_text_frame.text.strip() if (slide.has_notes_slide and slide.notes_slide.notes_text_frame) else ""
    canonical = json.dumps({"layout": slide.slide_layout.name, "title": title, "texts": texts, "tables": tables, "images": img_hashes, "notes": notes}, ensure_ascii=False, sort_keys=True)
    return {
        "layout": slide.slide_layout.name,
        "title": title,
        "text_blob": "\n".join(texts),
        "table_count": len(tables),
        "tables": tables,
        "image_hashes": img_hashes,
        "notes": notes,
        "fingerprint": hashlib.sha256(canonical.encode("utf-8")).hexdigest()[:16],
    }


def cmd_diff(args: argparse.Namespace) -> int:
    from pptx import Presentation  # type: ignore

    p_before, p_after = Path(args.before), Path(args.after)
    if not p_before.exists() or not p_after.exists():
        raise FileNotFoundError(f"Both --before and --after PPTX files must exist: {p_before}, {p_after}")

    prs_b, prs_a = Presentation(str(p_before)), Presentation(str(p_after))
    size_b = [round(prs_b.slide_width / EMU_PER_INCH, 3), round(prs_b.slide_height / EMU_PER_INCH, 3)]
    size_a = [round(prs_a.slide_width / EMU_PER_INCH, 3), round(prs_a.slide_height / EMU_PER_INCH, 3)]
    clr_b, clr_a = extract_theme_colors(prs_b), extract_theme_colors(prs_a)
    master_preserved = (size_b == size_a and len(prs_b.slide_masters) == len(prs_a.slide_masters) and clr_b == clr_a)

    fps_b = [fingerprint_slide(s) for s in prs_b.slides]
    fps_a = [fingerprint_slide(s) for s in prs_a.slides]

    # Align slides by content fingerprint using SequenceMatcher so mid-deck inserts/deletes
    # recognize shifted-but-identical slides instead of false-flagging them as modified!
    seq_b = [f["fingerprint"] for f in fps_b]
    seq_a = [f["fingerprint"] for f in fps_a]
    matcher = difflib.SequenceMatcher(None, seq_b, seq_a, autojunk=False)

    changed_slides: List[int] = []
    unchanged_slides: List[int] = []
    slide_diffs: List[Dict[str, Any]] = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for off in range(i2 - i1):
                bi, aj = i1 + off, j1 + off
                unchanged_slides.append(aj + 1)
                ctype = "unchanged" if bi == aj else "shifted_unchanged"
                slide_diffs.append({
                    "slide_number": aj + 1,
                    "before_slide_number": bi + 1,
                    "change_type": ctype,
                    "title": fps_a[aj]["title"],
                    "fields_changed": [],
                })
        elif tag == "insert":
            for aj in range(j1, j2):
                changed_slides.append(aj + 1)
                slide_diffs.append({
                    "slide_number": aj + 1,
                    "change_type": "added",
                    "after_title": fps_a[aj]["title"],
                    "fields_changed": ["added_slide"],
                })
        elif tag == "delete":
            for bi in range(i1, i2):
                changed_slides.append(bi + 1)
                slide_diffs.append({
                    "slide_number": bi + 1,
                    "change_type": "deleted",
                    "before_title": fps_b[bi]["title"],
                    "fields_changed": ["deleted_slide"],
                })
        elif tag == "replace":
            n_pair = min(i2 - i1, j2 - j1)
            for off in range(n_pair):
                bi, aj = i1 + off, j1 + off
                changed_slides.append(aj + 1)
                fields: List[str] = []
                if fps_b[bi]["layout"] != fps_a[aj]["layout"]:
                    fields.append("layout")
                if fps_b[bi]["title"] != fps_a[aj]["title"]:
                    fields.append("title")
                if fps_b[bi]["text_blob"] != fps_a[aj]["text_blob"]:
                    fields.append("body_text")
                if fps_b[bi]["tables"] != fps_a[aj]["tables"]:
                    fields.append("table")
                if fps_b[bi]["image_hashes"] != fps_a[aj]["image_hashes"]:
                    fields.append("images")
                if fps_b[bi]["notes"] != fps_a[aj]["notes"]:
                    fields.append("speaker_notes")
                slide_diffs.append({
                    "slide_number": aj + 1,
                    "before_slide_number": bi + 1,
                    "change_type": "modified",
                    "before_title": fps_b[bi]["title"],
                    "after_title": fps_a[aj]["title"],
                    "fields_changed": fields,
                })
            for aj in range(j1 + n_pair, j2):
                changed_slides.append(aj + 1)
                slide_diffs.append({"slide_number": aj + 1, "change_type": "added", "after_title": fps_a[aj]["title"], "fields_changed": ["added_slide"]})
            for bi in range(i1 + n_pair, i2):
                changed_slides.append(bi + 1)
                slide_diffs.append({"slide_number": bi + 1, "change_type": "deleted", "before_title": fps_b[bi]["title"], "fields_changed": ["deleted_slide"]})

    slide_diffs.sort(key=lambda d: (d["slide_number"], d["change_type"]))
    changed_slides = sorted(set(changed_slides))
    unchanged_slides = sorted(set(unchanged_slides))

    unexpected_changes: List[int] = []
    expected_set: Set[int] = set()
    if args.expected_modified:
        expected_set = {int(x.strip()) for x in args.expected_modified.split(",") if x.strip()}
        unexpected_changes = [sn for sn in changed_slides if sn not in expected_set]

    invariance_ok = master_preserved and (not unexpected_changes)
    report = {
        "schema_version": "1.0.0",
        "before_pptx": str(p_before),
        "before_sha256": sha256_file(p_before),
        "after_pptx": str(p_after),
        "after_sha256": sha256_file(p_after),
        "master_and_theme_invariant": master_preserved,
        "slide_count_before": len(fps_b),
        "slide_count_after": len(fps_a),
        "changed_slide_numbers": changed_slides,
        "unchanged_slide_numbers": unchanged_slides,
        "expected_modified": sorted(expected_set) if expected_set else None,
        "unexpected_modified_slides": unexpected_changes,
        "status": "PASS" if invariance_ok else "WARN",
        "slides": slide_diffs,
    }
    out_p = Path(args.out)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "status": report["status"],
        "master_and_theme_invariant": master_preserved,
        "changed_slides": changed_slides,
        "unchanged_slides": unchanged_slides,
        "unexpected_modified_slides": unexpected_changes,
    }, ensure_ascii=False, indent=2))
    return 0


def cmd_rollback(args: argparse.Namespace) -> int:
    hist_path = Path(args.history)
    if not hist_path.exists():
        raise FileNotFoundError(f"version_history.json not found: {hist_path}")
    hist = json.loads(hist_path.read_text(encoding="utf-8-sig"))
    versions = hist.get("versions") or []
    target = next((v for v in versions if v.get("version_id") == args.to_version), None)
    if target is None:
        raise ValueError(f"Version '{args.to_version}' not found in {hist_path}. Available: {[v.get('version_id') for v in versions]}")

    snap_p = Path(target["snapshot_path"])
    if not snap_p.exists():
        raise FileNotFoundError(f"Archived snapshot missing on disk: {snap_p}")
    actual_sha = sha256_file(snap_p)
    if target.get("sha256") and actual_sha != target["sha256"]:
        raise ValueError(f"Snapshot SHA256 mismatch for {args.to_version}: expected {target['sha256']}, got {actual_sha}")

    out_p = Path(args.out_pptx)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(snap_p), str(out_p))

    new_vid = f"v{len(versions) + 1:03d}"
    versions.append({
        "version_id": new_vid,
        "label": f"rollback_to_{args.to_version}",
        "parent_version": versions[-1]["version_id"],
        "restored_from": args.to_version,
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "snapshot_path": str(snap_p),
        "sha256": actual_sha,
        "reason": args.reason or f"Verified rollback to {args.to_version}",
        "changelog_path": None,
    })
    hist_path.write_text(json.dumps(hist, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "status": "ok",
        "rolled_back_to": args.to_version,
        "new_version_id": new_vid,
        "restored_pptx": str(out_p),
        "verified_sha256": actual_sha,
    }, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Slide-by-slide PPTX diff and verified version rollback.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_diff = sub.add_parser("diff", help="Compute slide-by-slide diff and check untouched-slide & Slide Master invariance.")
    p_diff.add_argument("--before", required=True, help="Baseline .pptx before edit")
    p_diff.add_argument("--after", required=True, help="Modified .pptx after edit")
    p_diff.add_argument("--expected-modified", default="", help="Optional comma-separated 1-based slide numbers expected to change")
    p_diff.add_argument("--out", required=True, help="Output slide_diff.json path")

    p_rb = sub.add_parser("rollback", help="Restore an archived PPTX version from version_history.json with SHA256 check.")
    p_rb.add_argument("--history", required=True, help="Path to version_history.json")
    p_rb.add_argument("--to-version", required=True, help="Target version_id (e.g. v001)")
    p_rb.add_argument("--out-pptx", required=True, help="Destination path for restored .pptx")
    p_rb.add_argument("--reason", default="", help="Optional reason recorded in version_history.json")

    args = parser.parse_args()
    return cmd_diff(args) if args.cmd == "diff" else cmd_rollback(args)


if __name__ == "__main__":
    raise SystemExit(main())
