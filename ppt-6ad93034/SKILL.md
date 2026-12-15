---
name: academic-ppt-generator-editor
description: Generate editable academic PowerPoint presentations (.pptx) from research papers, outlines, and structured data tables onto institutional/conference templates, and execute surgical versioned in-place edits with slide-by-slide diffing and SHA256 rollback. Enforces per-slide narrative roles, numeric & figure-ID provenance verification, data-bound chart redrawing vs. original-figure cropping boundaries, Slide Master/theme inheritance, LibreOffice PDF/PNG rendering, and 14-point automated auditing.
---

# Academic Presentation Generator & Versioned Editor

Use this skill for generating editable academic `.pptx` decks from scientific papers/data tables/outlines onto supplied `.pptx` templates, inserting data-bound charts or aspect-locked original figures, and executing controlled multi-round in-place edits (condensing, audience reframing, table/note fixes, inserting/reordering slides) with verified slide-by-slide diffs and rollback.

## Quick Mode Decision Table

Inspect `/input/case.json`, `/input/task.md`, and input files first, then pick the matching mode:

| Case Input | Mode | Primary Script Chain |
|---|---|---|
| Paper/PDF/MD/CSV + target `.pptx` template (or clean 16:9 fallback) → generate new deck | **Mode A — Generate Academic Deck** | `env_and_input_probe.py` → `inspect_pptx_template.py` → `extract_paper_assets.py` → (optional `render_data_chart.py` for CSV/JSON tables) → author `deck_spec.json` → `validate_deck_spec.py` → `build_deck.py --template` → `render_and_audit_pptx.py --template` → `build_result_json.py` |
| Existing starting `.pptx` deck + revision instructions (condense, change audience, fix numbers/figures/notes, insert/reorder slides) | **Mode B — Surgical Versioned Editing** | `env_and_input_probe.py` → `inspect_pptx_template.py` → (optional `extract_paper_assets.py` / `render_data_chart.py`) → author `edit_ops.json` → `edit_pptx.py --snapshot-dir` → `diff_and_rollback_pptx.py diff` → `render_and_audit_pptx.py --template` → `build_result_json.py --changelog-json --diff-json` |
| Bad revision or audit regression requiring recovery to a previous verified snapshot | **Mode C — Verified Rollback** | `diff_and_rollback_pptx.py rollback --history <version_history.json> --to-version <v_id> --out-pptx <restored.pptx>` → re-apply corrected `edit_ops.json` |

---

## Step-by-Step Execution Workflow

All commands run relative to the skill directory (`<SKILL_DIR>`, e.g. `/skills/weekly-skill` in Harbor).
- **Harbor Runtime Paths**: Read original inputs from `/input/case.json` and `/input/task.md` (plus actual `.pdf`/`.pptx`/`.csv` files under `/input`); keep scratch artifacts in `/app/work`; write final deliverables (`.pptx`, `.pdf`, `slides_png/`, `slide_evidence_map.json`, `change_log.json`, `slide_diff.json`, `pptx_audit.json`, `result.json`) under `/app/output`. Never write inside `<SKILL_DIR>`.
- **Budget Discipline**: Complete Steps 1–5 once cleanly to persist valid deliverables under `/app/output` early, then spend remaining turns only resolving concrete audit `FAIL`s or requested revision rounds.

### Step 1 — Probe Runtime Environment & Input Files
```bash
python <SKILL_DIR>/scripts/env_and_input_probe.py \
  --input-dir <INPUT_DIR> \
  --work-dir <WORK_DIR> \
  --output-dir <OUTPUT_DIR> \
  --out <WORK_DIR>/env_probe.json
```

### Step 2 — Inspect Target Template (and Starting Deck if Editing)
Extract Slide Masters, Slide Layouts, placeholder coordinates, `a:clrScheme` colors, `a:fontScheme` fonts, and `footer_top_in` safe zones:

```bash
python <SKILL_DIR>/scripts/inspect_pptx_template.py \
  --pptx <TEMPLATE_OR_STARTING_PPTX> \
  --out <WORK_DIR>/template_profile.json
```

### Step 3A — Mode A: Extract Paper Evidence, Render Data-Bound Charts & Build New Deck
1. Extract text, headings, captions, native tables, embedded images, and (for non-redrawable raster/microscopy/schematic figures) high-DPI cropped panels (`--crop-box "page:x0,y0,x1,y1:fig.png"`):

```bash
python <SKILL_DIR>/scripts/extract_paper_assets.py \
  --file <SOURCE_PAPER_PDF_OR_MD> \
  --render-pages-dir <WORK_DIR>/paper_pages \
  --extract-images-dir <WORK_DIR>/paper_images \
  --out <WORK_DIR>/paper_extracted.json
```

2. **(Only when structured CSV/TSV/JSON data exists)** Render 300 DPI data-bound charts matching the target template palette with exact provenance (`chart_provenance.json`). Never invent data to redraw raster-only plots!

```bash
python <SKILL_DIR>/scripts/render_data_chart.py \
  --data <DATA_CSV_OR_JSON> \
  --chart-type bar \
  --x-col <X_COL> \
  --y-col <Y_COL> \
  --title "<Chart Title>" \
  --xlabel "<X Label (unit)>" \
  --ylabel "<Y Label (unit)>" \
  --template <TARGET_TEMPLATE_PPTX> \
  --out-png <WORK_DIR>/fig_data_bound.png \
  --out-provenance <WORK_DIR>/chart_provenance.json
```

3. Author `<WORK_DIR>/deck_spec.json` per [references/deck_spec_template.json](references/deck_spec_template.json) and [references/deck_editing_rules.md](references/deck_editing_rules.md) (explicit `narrative_role`, single claim, ≤ 5 speakable bullets, 3-part non-duplicative speaker notes, exact `source_refs`).
4. Validate schema, figure IDs, AND **numeric fidelity** against extracted paper/data files (exits `0` on warnings, `1` only on fatal schema/missing-asset errors):

```bash
python <SKILL_DIR>/scripts/validate_deck_spec.py \
  --spec <WORK_DIR>/deck_spec.json \
  --paper-extracted <WORK_DIR>/paper_extracted.json \
  --data-file <DATA_CSV_OR_JSON> \
  --template-profile <WORK_DIR>/template_profile.json \
  --out <WORK_DIR>/spec_validation.json
```

5. Build the editable `.pptx` directly on `<TARGET_TEMPLATE_PPTX>` (omit `--template` only if no template was supplied):

```bash
python <SKILL_DIR>/scripts/build_deck.py \
  --spec <WORK_DIR>/deck_spec.json \
  --template <TARGET_TEMPLATE_PPTX> \
  --out-pptx <OUTPUT_DIR>/presentation.pptx \
  --out-evidence <OUTPUT_DIR>/slide_evidence_map.json
```

### Step 3B — Mode B: Surgical In-Place Editing, Untouched-Slide Diff & Version Snapshots
1. Author `<WORK_DIR>/edit_ops.json` per [references/edit_ops_template.json](references/edit_ops_template.json) using the 11 supported actions (`update_title`, `update_bullets`, `replace_text`, `update_notes`, `replace_image`, `add_image`, `update_table_cell`, `insert_slide`, `add_citation_strip`, `delete_slide`, `reorder_slides`) with explicit `reason` per operation. `insert_slide` natively supports `title`, `bullets`, optional `figure`/`image_path` or `table`, `citation`, `speaker_notes`, and automatic CJK font fallback.
2. Apply edits while archiving pre-edit & post-edit snapshots into `<WORK_DIR>/snapshots/version_history.json`:

```bash
python <SKILL_DIR>/scripts/edit_pptx.py \
  --input-pptx <STARTING_PPTX> \
  --ops <WORK_DIR>/edit_ops.json \
  --out-pptx <OUTPUT_DIR>/presentation.pptx \
  --out-changelog <OUTPUT_DIR>/change_log.json \
  --snapshot-dir <WORK_DIR>/snapshots
```

3. Run slide-by-slide diff to prove that the Slide Master, theme colors, and untouched slides stayed 100% invariant:

```bash
python <SKILL_DIR>/scripts/diff_and_rollback_pptx.py diff \
  --before <STARTING_PPTX> \
  --after <OUTPUT_DIR>/presentation.pptx \
  --expected-modified <COMMA_SEPARATED_SLIDES> \
  --out <OUTPUT_DIR>/slide_diff.json
```

4. **(Mode C — Rollback if needed)** Restore any prior verified snapshot by version ID:

```bash
python <SKILL_DIR>/scripts/diff_and_rollback_pptx.py rollback \
  --history <WORK_DIR>/snapshots/version_history.json \
  --to-version v001 \
  --out-pptx <WORK_DIR>/restored_v1.pptx \
  --reason "Revert unintended slide change before re-editing"
```

### Step 4 — Render PDF/PNG Previews & Run 14-Point Audit
Pass `--template <TARGET_TEMPLATE_PPTX>` whenever a target template applies so `template_master_inheritance`, `batch_consistency_check`, `wcag_color_contrast`, and cross-format PPTX↔PDF page text/image/embedded-font parity are verified:

```bash
python <SKILL_DIR>/scripts/render_and_audit_pptx.py \
  --pptx <OUTPUT_DIR>/presentation.pptx \
  --template <TARGET_TEMPLATE_PPTX> \
  --out-pdf <OUTPUT_DIR>/presentation.pdf \
  --out-png-dir <OUTPUT_DIR>/slides_png \
  --evidence-map <OUTPUT_DIR>/slide_evidence_map.json \
  --out-audit <OUTPUT_DIR>/pptx_audit.json
```

### Step 5 — Assemble Contract-Safe `result.json`
Verify every declared artifact on disk (bytes + SHA256) and write `/app/output/result.json`:

```bash
python <SKILL_DIR>/scripts/build_result_json.py \
  --case-json <CASE_JSON> \
  --status completed \
  --summary "<Truthful summary of generated/edited slides, evidence coverage, diff & audit status>" \
  --editable-source <OUTPUT_DIR>/presentation.pptx \
  --export-file <OUTPUT_DIR>/presentation.pdf \
  --evidence-map-json <OUTPUT_DIR>/slide_evidence_map.json \
  --changelog-json <OUTPUT_DIR>/change_log.json \
  --diff-json <OUTPUT_DIR>/slide_diff.json \
  --version-history-json <WORK_DIR>/snapshots/version_history.json \
  --chart-provenance-json <WORK_DIR>/chart_provenance.json \
  --audit-json <OUTPUT_DIR>/pptx_audit.json \
  --out <OUTPUT_DIR>/result.json
```
*(Omit optional flags whose artifacts were not generated in the current mode; never list a non-existent file.)*

---

## Non-Negotiable Quality Gates
1. **Zero Fabricated Numbers or Curves**: Every slide metric must match source paper/CSV verbatim (`validate_deck_spec.py`); redraw charts ONLY from real structured data, otherwise crop original figures at ≥ 200 DPI with aspect-ratio lock (`<= 8%` distortion).
2. **Surgical Locality & Version Integrity**: Editing specific slides must never alter the Slide Master, theme, or untouched slides (`diff_and_rollback_pptx.py diff`); every edit round logs pre/post SHA256 snapshots for verified rollback.
3. **True Template Inheritance & Rendering Parity**: Inherit `a:clrScheme`, `a:fontScheme` (+ CJK fallback), WCAG header contrast, and footer safe zones; verify PDF/PNG parity via LibreOffice when present and report `SKIPPED` honestly when absent.

## Reference Guides
- [references/deck_editing_rules.md](references/deck_editing_rules.md) — Narrative roles, redraw vs. original-crop policy, untouched-slide invariance & rollback rules.
- [references/generation_presets.json](references/generation_presets.json) — Audience profiles, narrative roles, Okabe-Ito palette, and density/contrast thresholds.
- [references/deck_spec_template.json](references/deck_spec_template.json) — Canonical Mode A `deck_spec.json` schema.
- [references/edit_ops_template.json](references/edit_ops_template.json) — Canonical Mode B `edit_ops.json` schema.
- [references/output_contract_guide.md](references/output_contract_guide.md) — Mandatory Harbor deliverables and `result.json` contract.
- [references/troubleshooting.md](references/troubleshooting.md) — Rapid fixes for numeric mismatches, raster-only plots, rollback, CJK fonts & rendering.
