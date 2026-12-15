# Academic PPT Generation, Data-Bound Charting & Versioned Editing Standard

## 1. Narrative Role & Slide Economy (Zero Paragraph Dumping)
Every slide must serve **one explicit `narrative_role`** (`title_hook`, `problem_motivation`, `method_pipeline`, `data_evidence`, `ablation_comparison`, `limitations_scope`, `conclusion_takeaway`) and express **one verifiable claim**:
- Maximum 4–5 speakable bullets per slide (≤ 20–22 words each); never paste raw manuscript paragraphs.
- Every slide must carry structured 3-part speaker notes (`transition`, `emphasis`, `qa_backup`) that expand spoken logic without duplicating on-slide bullets (`Jaccard <= 0.62`).
- Every scientific metric, percentage, p-value, sample size, and figure/table reference must trace verbatim to `/input` source files via `source_refs` — **never round by memory or invent numbers**.

## 2. Chart Insertion Policy: Redraw vs. Original Figure Boundary
Before placing any visual on a slide, classify it explicitly:
- **Redraw Allowed (`render_data_chart.py`)**: ONLY when structured numeric data (`.csv`, `.tsv`, `.json`, or explicit parsed manuscript table values) is present. Render at 300 DPI using template-matched or colorblind-safe Okabe-Ito colors, explicit axis units, value labels, and emit `chart_provenance.json` (data file SHA256 + exact plotted values).
- **Keep Original Figure (`extract_paper_assets.py --crop-box`)**: For microscopy images, photographs, instrument schematics, or raster plots whose underlying table is absent. Crop at ≥ 200 DPI and insert with exact native aspect-ratio lock (`distortion <= 8%`). **Never fabricate synthetic curves or placeholder plots.**

## 3. Surgical In-Place Editing, Untouched-Slide Invariance & Rollback
When editing an existing `.pptx` deck (`edit_pptx.py` + `diff_and_rollback_pptx.py`):
1. Always snapshot the pre-edit `.pptx` into `--snapshot-dir` so `version_history.json` records version ID, SHA256, reason, and parent version, and pass `--out-evidence` (plus `--base-evidence` on multi-round edits) to maintain page-level evidence mapping in Mode B.
2. Order content edits (`update_title`, `update_bullets`, `replace_text`, `update_table_cell`, `replace_image`, `add_image`, `update_notes`, `add_citation_strip`) **before** structural ops (`insert_slide`, `delete_slide`, `reorder_slides`) so slide numbers stay stable; modify **only** targeted slide(s)/shape(s)/cell(s) without mutating Slide Masters, untouched slides, or institutional footers.
3. Run `diff_and_rollback_pptx.py diff --before <v_prev.pptx> --after <v_curr.pptx> --expected-modified <slides>` to prove mathematically that untouched slides and the Slide Master remained 100% invariant.
4. If an edit degrades visual layout or fails audit, recover immediately with `diff_and_rollback_pptx.py rollback --history <version_history.json> --to-version <v_id> --out-pptx <restored.pptx>`.

## 4. Template Inheritance & Cross-Format Rendering Verification
- Always instantiate slides directly on `--template <target.pptx>` (true native `TITLE`/`BODY`/`Two Content` placeholder reuse, `a:clrScheme`, `a:fontScheme` + CJK `<a:ea>` binding, WCAG contrast inks, footer-safe bounds).
- Run `render_and_audit_pptx.py --template <target.pptx> --evidence-map <ev.json>` to verify 14 structural/template/contrast/consistency checks plus LibreOffice PDF/PNG per-page text, image, and embedded-font parity.
