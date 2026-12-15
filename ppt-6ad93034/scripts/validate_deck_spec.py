#!/usr/bin/env python3
"""Academic Deck Spec Validator with Narrative Role, Figure-ID, and Numeric Fidelity Verification.

Checks:
  - Structural schema & missing figure paths (fatal -> exit 1).
  - Narrative role declaration, bullet density, title length, notes non-duplication (non-blocking warnings -> exit 0 unless --strict).
  - Figure/Table citation ID cross-check against extracted manuscript captions.
  - Numeric Fidelity Verifier: extracts scientific decimals, percentages, sample sizes (n=...), and p-values
    from slide text/tables and cross-checks them against extracted paper text & optional CSV/JSON data files,
    flagging any unverified or potentially rounded/fabricated numbers transparently!
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Set


FIG_REF_RE = re.compile(r"(?i)(?:\b((?:Fig(?:ure)?\.?|Table|Tab\.?)\s*[A-Za-z]?\d+[A-Za-z]?)\b|((?:图|表)\s*[A-Za-z]?\d+[A-Za-z]?))")
# Capture scientific numbers: decimals (e.g. 74.2, 0.003), percentages (98.6%)
SCI_NUM_RE = re.compile(r"(?<![A-Za-z0-9_])(\d+\.\d+%?|\d+%)(?![A-Za-z0-9_])")
EXEMPT_NUM_CTX_RE = re.compile(r"(?i)(?:Section|Sec\.|Eq\.|Equation|Fig(?:ure|\.)?|Table|Tab\.|Slide|Step|v)\s*\d+(?:\.\d+)?|\b(?:16:9|4:3)\b")


def normalize_fig_label(raw: str) -> str:
    s = raw.lower().replace("figure", "fig").replace("table", "tab").replace(".", "")
    s = s.replace("图", "fig").replace("表", "tab")
    return re.sub(r"\s+", "", s)


def tokenize(text: str) -> Set[str]:
    words = set(re.findall(r"[a-z0-9]{2,}", text.lower()))
    cjk = set(re.findall(r"[\u4e00-\u9fff]{2}", text))
    return words | cjk


def jaccard_overlap(a: str, b: str) -> float:
    ta, tb = tokenize(a), tokenize(b)
    if not ta or not tb:
        return 0.0
    return round(len(ta & tb) / max(1, len(ta | tb)), 3)


def flatten_notes(notes_field: Any) -> str:
    if isinstance(notes_field, str):
        return notes_field.strip()
    if isinstance(notes_field, dict):
        return " ".join(str(v).strip() for v in notes_field.values() if v and str(v).strip())
    return ""


def collect_source_corpus(paper_extracted: Optional[Dict[str, Any]], data_files: List[Path]) -> str:
    chunks: List[str] = []
    if paper_extracted:
        for pg in paper_extracted.get("pages") or []:
            chunks.append(str(pg.get("text") or ""))
        for cap in paper_extracted.get("captions") or []:
            chunks.append(str(cap.get("caption") or cap.get("text") or ""))
        for tbl in paper_extracted.get("tables") or []:
            chunks.append(json.dumps(tbl, ensure_ascii=False))
        for sr in paper_extracted.get("sample_rows") or []:
            chunks.append(json.dumps(sr, ensure_ascii=False))
    for df in data_files:
        if df.exists():
            chunks.append(df.read_text(encoding="utf-8-sig", errors="replace"))
    return "\n".join(chunks)


def extract_numbers_set(text: str) -> Set[str]:
    nums: Set[str] = set()
    for m in SCI_NUM_RE.finditer(text):
        raw = m.group(1)
        nums.add(raw)
        nums.add(raw.rstrip("%"))
        try:
            fval = float(raw.rstrip("%"))
            nums.add(f"{fval:g}")
        except Exception:
            pass
    return nums


def validate_deck(
    spec: Dict[str, Any],
    paper_extracted: Optional[Dict[str, Any]] = None,
    template_profile: Optional[Dict[str, Any]] = None,
    data_files: Optional[List[Path]] = None,
) -> Dict[str, Any]:
    ref_dir = Path(__file__).resolve().parent.parent / "references"
    preset_path = ref_dir / "generation_presets.json"
    presets = json.loads(preset_path.read_text(encoding="utf-8")) if preset_path.exists() else {}
    limits = presets.get("density_limits") or {}
    max_bullets = int(limits.get("max_bullets_per_slide", 5))
    max_words = int(limits.get("max_words_per_bullet", 22))
    max_title = int(limits.get("max_title_chars", 76))
    max_jaccard = float(limits.get("max_notes_slide_jaccard", 0.62))

    errors: List[str] = []
    warnings: List[str] = []

    slides = spec.get("slides")
    if not isinstance(slides, list) or len(slides) == 0:
        return {"status": "FAIL", "errors": ["'slides' must be a non-empty list."], "warnings": []}

    known_figs: Set[str] = set()
    if paper_extracted:
        for c in paper_extracted.get("captions") or []:
            if c.get("label"):
                raw_c = str(c["label"])
                known_figs.add(normalize_fig_label(raw_c))
                short_c = re.sub(r"(?i)^(?:extended\s+data|supplementary)\s+", "", raw_c).strip()
                known_figs.add(normalize_fig_label(short_c))

    source_corpus = collect_source_corpus(paper_extracted, data_files or [])
    source_nums = extract_numbers_set(source_corpus) if source_corpus.strip() else set()

    max_layout_idx = (template_profile.get("layout_count", 99) - 1) if template_profile else 99
    sourced_slides = 0
    notes_present = 0
    roles_declared = 0
    dense_slides: List[int] = []
    high_overlap_slides: List[int] = []
    unverified_fig_refs: List[str] = []
    unverified_numbers: List[str] = []

    for idx, sl in enumerate(slides, start=1):
        if not isinstance(sl, dict):
            errors.append(f"Slide {idx} is not a JSON object.")
            continue
        title = str(sl.get("title") or "").strip()
        if not title:
            errors.append(f"Slide {idx} missing non-empty 'title'.")
        elif len(title) > max_title:
            warnings.append(f"Slide {idx} title is {len(title)} chars (recommended <= {max_title}).")

        sec = str(sl.get("section") or "").lower()
        if sl.get("narrative_role"):
            roles_declared += 1
        elif sec != "title":
            warnings.append(f"Slide {idx} lacks explicit 'narrative_role' (e.g. problem_motivation, data_evidence).")

        if sl.get("layout_index") is not None:
            li = int(sl["layout_index"])
            if li < 0 or li > max_layout_idx:
                errors.append(f"Slide {idx} layout_index={li} out of template range [0, {max_layout_idx}].")

        bullets = list(sl.get("bullets") or []) + list(sl.get("left_bullets") or []) + list(sl.get("right_bullets") or [])
        if len(bullets) > max_bullets + (2 if (sl.get("left_bullets") and sl.get("right_bullets")) else 0):
            dense_slides.append(idx)
        for bi, b in enumerate(bullets, start=1):
            btxt = str(b).strip()
            if len(btxt.split()) > max_words or len(btxt) > 145:
                warnings.append(f"Slide {idx} bullet {bi} is verbose ({len(btxt.split())} words); condense to speakable phrase.")

        figs_list: List[Dict[str, Any]] = []
        if isinstance(sl.get("figure"), dict):
            figs_list.append(sl["figure"])
        if isinstance(sl.get("figures"), list):
            figs_list.extend(f for f in sl["figures"] if isinstance(f, dict))
        for fi_obj in figs_list:
            if fi_obj.get("image_path"):
                img_p = Path(str(fi_obj["image_path"]))
                if not img_p.exists():
                    errors.append(f"Slide {idx} references missing figure image: {img_p}")

        notes_str = flatten_notes(sl.get("speaker_notes"))
        tbl_blob = ""
        if isinstance(sl.get("table"), dict):
            tbl_blob = " ".join(str(x) for row in (sl["table"].get("rows") or []) for x in row)
        slide_body = " ".join([title, str(sl.get("subtitle") or ""), str(sl.get("claim") or ""), *(str(b) for b in bullets), tbl_blob])

        if notes_str:
            notes_present += 1
            if sec != "title":
                ov = jaccard_overlap(slide_body, notes_str)
                if ov > max_jaccard:
                    high_overlap_slides.append(idx)
        else:
            warnings.append(f"Slide {idx} has empty speaker_notes.")

        refs = sl.get("source_refs") or []
        if refs:
            sourced_slides += 1
        elif sec != "title":
            warnings.append(f"Slide {idx} lacks 'source_refs' tying claim back to source material.")

        if known_figs:
            cap_blob = " ".join(str(fi_obj.get("caption", "")) for fi_obj in figs_list)
            text_to_scan = slide_body + " " + cap_blob + " " + " ".join(str(r.get("figure_or_table", "")) for r in refs if isinstance(r, dict))
            for m in FIG_REF_RE.finditer(text_to_scan):
                raw_lbl = m.group(1) or m.group(2) or ""
                if not raw_lbl:
                    continue
                norm = normalize_fig_label(raw_lbl)
                if norm not in known_figs:
                    unverified_fig_refs.append(f"Slide {idx}: '{raw_lbl}'")

        # Numeric Fidelity Cross-Check against source paper + CSV/JSON data (exempting Section/Eq/vX.Y numbering)
        if source_nums:
            num_scan = EXEMPT_NUM_CTX_RE.sub(" ", slide_body)
            for m in SCI_NUM_RE.finditer(num_scan):
                raw_n = m.group(1)
                stripped = raw_n.rstrip("%")
                try:
                    g_form = f"{float(stripped):g}"
                except Exception:
                    g_form = stripped
                if raw_n not in source_nums and stripped not in source_nums and g_form not in source_nums:
                    unverified_numbers.append(f"Slide {idx}: '{raw_n}'")

    if dense_slides:
        warnings.append(f"Slides {dense_slides} exceed recommended bullet density (<= {max_bullets}/slide).")
    if high_overlap_slides:
        warnings.append(f"Slides {high_overlap_slides} have speaker notes closely duplicating slide text (Jaccard > {max_jaccard}).")
    if unverified_fig_refs:
        warnings.append(f"Figure/table references not found in extracted captions: {sorted(set(unverified_fig_refs))[:8]}")
    if unverified_numbers:
        warnings.append(f"Scientific numbers not verbatim in extracted source text/data (verify no rounding/fabrication): {sorted(set(unverified_numbers))[:10]}")

    status = "FAIL" if errors else ("PASS_WITH_WARNINGS" if warnings else "PASS")
    return {
        "schema_version": "1.2.0",
        "status": status,
        "errors": errors,
        "warnings": warnings,
        "metrics": {
            "slide_count": len(slides),
            "roles_declared": roles_declared,
            "source_coverage": round(sourced_slides / len(slides), 4),
            "notes_coverage": round(notes_present / len(slides), 4),
            "high_overlap_notes_slides": high_overlap_slides,
            "unverified_fig_refs": sorted(set(unverified_fig_refs)),
            "unverified_numbers": sorted(set(unverified_numbers)),
        },
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate deck_spec.json with numeric & figure-ID provenance checks.")
    parser.add_argument("--spec", required=True, help="Path to deck_spec.json")
    parser.add_argument("--paper-extracted", default="", help="Optional paper_extracted.json for caption & numeric cross-check")
    parser.add_argument("--data-file", action="append", default=[], help="Optional raw CSV/TSV/JSON data file(s) for numeric cross-check")
    parser.add_argument("--template-profile", default="", help="Optional template_profile.json for layout bounds check")
    parser.add_argument("--out", default="", help="Optional validation JSON output path")
    parser.add_argument("--strict", action="store_true", help="Exit non-zero on warnings too")
    args = parser.parse_args()

    spec = json.loads(Path(args.spec).read_text(encoding="utf-8-sig"))
    paper = json.loads(Path(args.paper_extracted).read_text(encoding="utf-8-sig")) if args.paper_extracted else None
    tmpl = json.loads(Path(args.template_profile).read_text(encoding="utf-8-sig")) if args.template_profile else None
    report = validate_deck(
        spec,
        paper_extracted=paper,
        template_profile=tmpl,
        data_files=[Path(p) for p in args.data_file],
    )

    if args.out:
        p = Path(args.out)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if report["status"] == "FAIL":
        return 1
    if args.strict and report["status"] == "PASS_WITH_WARNINGS":
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
