# Output Contract & Provenance Guide (`ppt-6ad93034`)

Every Harbor execution must write actual, disk-verified deliverables under `/app/output/` and assemble `/app/output/result.json` via `scripts/build_result_json.py`.

## Mandatory Deliverables
1. **Editable `.pptx` Deck** (`/app/output/<deck>.pptx`): Openable, editable, inheriting the supplied template's Slide Master, Layouts, `a:clrScheme`, `a:fontScheme`, and footer safe zones.
2. **Rendered Visual Previews** (when LibreOffice `soffice` is installed): `/app/output/<deck>.pdf` + `/app/output/slides_png/slide_01.png ...`. If `soffice` is unavailable, report `SKIPPED` honestly — never claim visual inspection occurred.
3. **Page-Level Evidence Map** (`slide_evidence_map.json`): Maps every slide to its `narrative_role`, claim, figures/tables, and exact source file/page/section/figure references.
4. **Version & Diff Provenance** (whenever edits occur): `change_log.json`, `slide_diff.json` (proving untouched slides & Slide Master invariance), and `version_history.json` (enabling verified rollback).
5. **Chart Provenance** (whenever data-bound charts are rendered): `chart_provenance.json` linking each plotted PNG to source CSV/JSON SHA256 and exact values.
6. **14-Point Audit Report** (`pptx_audit.json`) & **Contract-Safe `result.json`**:
   - Must contain `case_id` matching `/input/case.json`, `status` (`completed` / `partial` / `failed`), `summary`, `editable_source` (with real `exists`, `bytes`, `sha256`), `exports`, `sources`, `provenance_and_changes`, `audit_summary`, `uncertainties`, plus any additional keys declared in `case.json -> output_contract`.
   - Never declare a missing file as existing; if any declared artifact is missing, `build_result_json.py` automatically downgrades `status` to `partial` and exits non-zero.
