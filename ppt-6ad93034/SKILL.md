---
name: academic-ppt-generator-editor
description: Generate editable academic PowerPoint presentations (.pptx) from research papers, outlines, and structured data tables onto institutional/conference templates, and execute surgical versioned in-place edits with slide-by-slide diffing and SHA256 rollback. Enforces per-slide narrative roles, numeric & figure-ID provenance verification, data-bound chart redrawing vs. original-figure cropping boundaries, Slide Master/theme inheritance, LibreOffice PDF/PNG rendering, and 14-point automated auditing.
---

# Academic Presentation Generator & Versioned Editor (`academic-ppt-generator-editor`)

Generate editable academic `.pptx` decks from scientific papers, structured tables, or outlines onto supplied `.pptx` templates, insert data-bound charts or aspect-locked original figures, and execute controlled multi-round in-place edits (condensing, audience reframing, table/note fixes, inserting/reordering slides) with verified slide-by-slide diffs and SHA256 rollback.

## Core Scientific & Presentation Integrity Rules (Mandatory)

1. **Read actual input files first — never fabricate numbers, figures, or curves.** Inspect `/input/case.json`, `/input/task.md`, and all primary `.pdf`/`.md`/`.csv`/`.pptx` inputs before planning slides. Every number must match source files verbatim (`validate_deck_spec.py`); redraw charts ONLY from structured CSV/TSV/JSON data via `render_data_chart.py`, otherwise crop original raster/microscopy figures at >= 200 DPI with aspect-ratio lock (`<= 8%` distortion).
2. **Rewrite into a speakable 1-slide-1-claim narrative — never paste raw paragraphs.** Assign each slide an explicit `narrative_role`, concise headline, `<= 5` speakable bullets, and distinct 3-part `speaker_notes` (`transition`, `emphasis`, `qa_backup`) that do not repeat slide text.
3. **Preserve true template inheritance & rendering parity.** Open `/input/<template.pptx>` via `--template` so Slide Masters, Layouts, native placeholders, `a:clrScheme`, `a:fontScheme` (+ CJK `<a:ea>`), WCAG contrast, and footer safe zones stay intact.
4. **Surgical locality & version integrity on edits.** Editing specific slides (`edit_pptx.py --snapshot-dir`) must never alter Slide Masters, themes, or untouched slides (`diff_and_rollback_pptx.py diff`); every edit round logs pre/post SHA256 snapshots for verified rollback.
5. **Build early, then visually refine (64 requests / 900s).** Persist complete deliverables under `/app/output` early (`.pptx`, `.pdf`, `slides_png/`, `slide_evidence_map.json`, `change_log.json`, `slide_diff.json`, `pptx_audit.json`, `result.json`), inspect `pptx_audit.json` **and** rendered `slides_png/*.png`, then fix any `FAIL` or layout/numeric defect before finalizing. Never write inside `$SKILL_DIR`.

## Quick Mode Decision Table

| Case Requirement | Primary Pipeline | Key Deliverables |
|---|---|---|
| **A. Generate New Academic Deck** (paper/MD/CSV + template) | `inspect_pptx_template.py` + `extract_paper_assets.py` -> (optional `render_data_chart.py`) -> `validate_deck_spec.py` -> `build_deck.py --template` -> `render_and_audit_pptx.py --template` | `presentation.pptx`, `presentation.pdf`, `slides_png/*.png`, `slide_evidence_map.json`, `pptx_audit.json` |
| **B. Surgical Versioned In-Place Edit** (existing `.pptx` + revisions) | `inspect_pptx_template.py` -> `edit_pptx.py --snapshot-dir` -> `diff_and_rollback_pptx.py diff` -> `render_and_audit_pptx.py --template` | `presentation.pptx`, `presentation.pdf`, `change_log.json`, `slide_diff.json`, `pptx_audit.json` |
| **C. Verified Rollback** (bad edit or audit regression) | `diff_and_rollback_pptx.py rollback --history --to-version` -> re-apply corrected `edit_ops.json` | Restored `.pptx` + updated `version_history.json` |

## Skill Paths

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
```

Workspace: `/app/work`. Final deliverables: `/app/output`.

---

## Step-by-Step Execution Playbook

### Step 0: Probe Environment, Input Contract, Fonts & LibreOffice

```bash
python3 "$SKILL_DIR"/scripts/env_and_input_probe.py \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output \
  --out /app/work/env_probe.json
```

Read `case_id`, `output_contract`, required output filenames, input files, installed fonts, and LibreOffice availability.

### Step 1: Inspect Template / Starting Deck & Extract Paper Evidence

```bash
# 1a. Inspect target .pptx template (or starting .pptx when editing)
python3 "$SKILL_DIR"/scripts/inspect_pptx_template.py \
  --pptx /input/<template_or_starting.pptx> \
  --out /app/work/template_profile.json

# 1b. Extract paper text, headings, Figure/Table captions, embedded images & page PNGs
python3 "$SKILL_DIR"/scripts/extract_paper_assets.py \
  --file /input/<source_paper.pdf> \
  --render-pages-dir /app/work/paper_pages \
  --extract-images-dir /app/work/paper_images \
  --out /app/work/paper_extracted.json
```
*(Optional: add `--crop-box "page:x0,y0,x1,y1:fig.png"` at >= 200 DPI to crop non-redrawable raster/microscopy/schematic figures.)*

### Step 2: Generate New Deck (Mode A) or Run Surgical Versioned Edit (Mode B / C)

#### Mode A: Generate Academic Deck (+ Optional Data-Bound Chart)

1. **(Only when structured CSV/TSV/JSON data exists)** Render 300 DPI data-bound charts matching the template palette:

```bash
python3 "$SKILL_DIR"/scripts/render_data_chart.py \
  --data /input/<data.csv> \
  --chart-type bar \
  --x-col <X_COL> \
  --y-col <Y_COL> \
  --title "<Chart Title>" \
  --xlabel "<X Label (unit)>" \
  --ylabel "<Y Label (unit)>" \
  --template /input/<template.pptx> \
  --out-png /app/work/fig_data_bound.png \
  --out-provenance /app/work/chart_provenance.json
```

2. **Author `/app/work/deck_spec.json`** following [references/deck_spec_template.json](references/deck_spec_template.json) and [references/deck_editing_rules.md](references/deck_editing_rules.md):
   - Top-level: `case_id`, `deck_title`, `audience`, `duration_minutes`, `slides[]`.
   - Per slide: `section`, `narrative_role`, `layout_type` (`title`, `content`, `two_column`, `figure_focus`, `table_slide`, `comparison`), optional `layout_index`, `title`, `claim`, `<= 5` `bullets` (or `left_bullets`/`right_bullets` + `left_title`/`right_title`), optional `figure` (`image_path`, `caption`, `evidence_type`) or `figures[]`, optional `table` (`headers`, `rows`, `highlight_row`), 3-part `speaker_notes`, and `source_refs[]`.

3. **Validate schema, figure IDs & numeric fidelity** (exits `0` on warnings, `1` only on fatal errors):

```bash
python3 "$SKILL_DIR"/scripts/validate_deck_spec.py \
  --spec /app/work/deck_spec.json \
  --paper-extracted /app/work/paper_extracted.json \
  --data-file /input/<data.csv> \
  --template-profile /app/work/template_profile.json \
  --out /app/work/spec_validation.json
```

4. **Build editable `.pptx` directly onto the target template** (omit `--template` only if no template was supplied):

```bash
python3 "$SKILL_DIR"/scripts/build_deck.py \
  --spec /app/work/deck_spec.json \
  --template /input/<template.pptx> \
  --out-pptx /app/output/presentation.pptx \
  --out-evidence /app/output/slide_evidence_map.json
```

#### Mode B & C: Surgical In-Place Edit, Untouched-Slide Diff & Rollback

1. **Author `/app/work/edit_ops.json`** per [references/edit_ops_template.json](references/edit_ops_template.json) (`op`: `update_title`, `update_bullets`, `replace_text`, `update_notes`, `replace_image`, `add_image`, `update_table_cell`, `insert_slide`, `add_citation_strip`, `delete_slide`, `reorder_slides`, each with `reason`) and apply with SHA256 snapshots:

```bash
python3 "$SKILL_DIR"/scripts/edit_pptx.py \
  --input-pptx /input/<starting.pptx> \
  --ops /app/work/edit_ops.json \
  --out-pptx /app/output/presentation.pptx \
  --out-changelog /app/output/change_log.json \
  --snapshot-dir /app/work/snapshots
```

2. **Verify slide-by-slide diff & untouched-slide invariance**:

```bash
python3 "$SKILL_DIR"/scripts/diff_and_rollback_pptx.py diff \
  --before /input/<starting.pptx> \
  --after /app/output/presentation.pptx \
  --expected-modified <COMMA_SEPARATED_SLIDES> \
  --out /app/output/slide_diff.json
```

3. **(Mode C — Rollback if needed)** Restore a verified prior snapshot by version ID:

```bash
python3 "$SKILL_DIR"/scripts/diff_and_rollback_pptx.py rollback \
  --history /app/work/snapshots/version_history.json \
  --to-version v001 \
  --out-pptx /app/work/restored_v1.pptx \
  --reason "Revert unintended slide change before re-editing"
```

### Step 3: Render PDF/PNG Previews & Run 14-Point Audit

```bash
python3 "$SKILL_DIR"/scripts/render_and_audit_pptx.py \
  --pptx /app/output/presentation.pptx \
  --template /input/<template.pptx> \
  --out-pdf /app/output/presentation.pdf \
  --out-png-dir /app/output/slides_png \
  --evidence-map /app/output/slide_evidence_map.json \
  --out-audit /app/output/pptx_audit.json
```

Inspect `/app/output/pptx_audit.json` **and** rendered `/app/output/slides_png/*.png` to verify zero out-of-bounds/collapsed shapes, zero distorted figures, high PPTX-to-PDF parity, distinct speaker notes, and clean visual layout; fix any `FAIL` or rough slides and re-run Step 3. (Report `SKIPPED` honestly if LibreOffice is absent.)

### Step 4: Assemble Contract-Safe `/app/output/result.json`

```bash
python3 "$SKILL_DIR"/scripts/build_result_json.py \
  --case-json /input/case.json \
  --status completed \
  --summary "<Truthful summary of generated/edited slides, evidence coverage, diff & audit status>" \
  --editable-source /app/output/presentation.pptx \
  --export-file /app/output/presentation.pdf \
  --evidence-map-json /app/output/slide_evidence_map.json \
  --changelog-json /app/output/change_log.json \
  --diff-json /app/output/slide_diff.json \
  --version-history-json /app/work/snapshots/version_history.json \
  --chart-provenance-json /app/work/chart_provenance.json \
  --audit-json /app/output/pptx_audit.json \
  --out /app/output/result.json
```
*(Omit optional flags whose files were not generated in the active mode; never declare a non-existent file.)*

## References
- [references/deck_editing_rules.md](references/deck_editing_rules.md) — Narrative roles, redraw vs. original-crop policy, untouched-slide invariance & rollback rules.
- [references/generation_presets.json](references/generation_presets.json) — Audience profiles, narrative roles, Okabe-Ito palette, and density/contrast thresholds.
- [references/deck_spec_template.json](references/deck_spec_template.json) — Canonical Mode A `deck_spec.json` schema.
- [references/edit_ops_template.json](references/edit_ops_template.json) — Canonical Mode B `edit_ops.json` schema.
- [references/output_contract_guide.md](references/output_contract_guide.md) — Mandatory Harbor deliverables and `result.json` contract.
- [references/troubleshooting.md](references/troubleshooting.md) — Rapid fixes for numeric mismatches, raster-only plots, rollback, CJK fonts & rendering.
