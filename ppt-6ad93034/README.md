# Academic Presentation Generator & Versioned Editor (`ppt-6ad93034`)

A pure UTF-8 text, zero-binary, Harbor-compatible Agent Skill for generating editable academic `.pptx` decks from scientific manuscripts/data tables onto institutional templates, inserting data-bound charts or aspect-locked original figures, and executing controlled multi-round in-place edits with slide-by-slide diffing and SHA256 rollback.

## Guard Matrix

| Failure Mode Prevented | Mechanism | Verification Gate |
|---|---|---|
| **Paragraph dumping & vague slide structure** | Mandatory `narrative_role`, single claim, ≤ 5 bullets, 3-part non-duplicative speaker notes (`validate_deck_spec.py`). | `roles_declared`, `notes_coverage`, `speaker_notes_quality` |
| **Hallucinated / rounded numbers & mismatched figure IDs** | Automated regex cross-check of slide decimals/percentages against extracted paper text & raw CSV/JSON data (`validate_deck_spec.py --data-file`). | `unverified_numbers`, `unverified_fig_refs` |
| **Fake curves / placeholder figures** | Strict boundary: `render_data_chart.py` renders 300 DPI plots ONLY from real CSV/TSV/JSON with `chart_provenance.json` SHA256; raster-only figures use `extract_paper_assets.py --crop-box` with aspect-ratio lock. | `chart_provenance.json`, `image_aspect_ratio_check` (`<= 8%`) |
| **Editing 1 slide breaks Slide Master or untouched slides** | `edit_pptx.py` performs surgical in-place edits (11 ops incl. `add_image`, `insert_slide`, `update_table_cell`, GroupShape & Picture Placeholder support) with pre/post snapshots and Mode B `--out-evidence` closure; `diff_and_rollback_pptx.py diff` proves untouched slides & Slide Master invariance and supports SHA256 `rollback`. | `master_and_theme_invariant == true`, `unexpected_modified_slides == []` |
| **Broken template theme, contrast, footer collision or PDF drift** | True native `TITLE`/`BODY`/`Two Content` placeholder reuse, `a:clrScheme`/`a:fontScheme` + CJK `<a:ea>` inheritance, WCAG auto-contrast inks, clamped placeholders, LibreOffice PDF/PNG export + 14-point audit with PPTX↔PDF per-page text/image/embedded-font parity. | `render_and_audit_pptx.py --template` (`overall_status == PASS`) |

## Script & Resource Inventory

| Path | Role | Dependencies | Usage Mode |
|---|---|---|---|
| `SKILL.md` | Agent entrypoint, Mode A/B/C decision table & exact CLI workflow | None | Always loaded |
| `SUBMISSION.md` | Submission summary (好任务 / 好作品 / 好效果) | None | Evaluation metadata |
| `scripts/env_and_input_probe.py` | Environment, LibreOffice, fonts & `/input` inventory probe | Stdlib | Step 1 (all modes) |
| `scripts/inspect_pptx_template.py` | Extracts Slide Masters, Layouts, placeholders, `a:clrScheme`, `a:fontScheme`, `footer_top_in` | `python-pptx >= 0.6.23` | Step 2 (all modes) |
| `scripts/extract_paper_assets.py` | Extracts PDF/MD/CSV text, headings, captions, native tables, images & ≥200 DPI crops | `PyMuPDF` (for PDF) | Mode A / B |
| `scripts/render_data_chart.py` | 300 DPI data-bound scientific chart renderer (`bar`, `grouped_bar`, `line`, `scatter`) + `chart_provenance.json` | `matplotlib`, `numpy`, optional `python-pptx` | Mode A / B (CSV/JSON data) |
| `scripts/validate_deck_spec.py` | Schema, density, narrative role, figure-ID & numeric-fidelity validator | Stdlib | Mode A |
| `scripts/build_deck.py` | Builds editable `.pptx` natively onto `--template` + `slide_evidence_map.json` | `python-pptx`, `Pillow` | Mode A |
| `scripts/edit_pptx.py` | 11-op surgical in-place editor (GroupShape, Picture Placeholder, `insert_slide`, `add_image`, `update_table_cell`) + version snapshots & Mode B `--out-evidence` | `python-pptx`, `Pillow` | Mode B |
| `scripts/diff_and_rollback_pptx.py` | Slide-by-slide `diff` (master & untouched-slide invariance) + SHA256-verified `rollback` | `python-pptx` | Mode B / C |
| `scripts/render_and_audit_pptx.py` | LibreOffice PDF/PNG renderer + 14-point audit (template inheritance, WCAG, batch consistency, PDF parity) | `python-pptx`, `Pillow`, `numpy`; optional `soffice`, `PyMuPDF` | Step 4 (all modes) |
| `scripts/build_result_json.py` | Disk SHA256 artifact verifier & contract-safe `result.json` assembler | Stdlib | Step 5 (all modes) |
| `references/*` | Editing rules, presets, `deck_spec`/`edit_ops` templates, contract & troubleshooting guides | JSON / Markdown | Reference |
| `examples/minimal_gen_edit_example/` | Synthetic manuscript, CSV dataset, `deck_spec`, `edit_ops` + labeled synthetic output examples | Zero binaries | Walkthrough & smoke test |
| `tests/run_self_test.py` | Automated end-to-end test suite (synthesizes real templates/decks/charts inside temp dir) | `python-pptx`, `matplotlib`, `Pillow`, `numpy` | Verification |

## Installation & Quick Verification

```bash
pip install python-pptx Pillow numpy matplotlib pymupdf
python tests/run_self_test.py
```

*(Install LibreOffice `soffice` optionally for PDF/PNG export; structural audits run completely even without `soffice`.)*

## Scope & Limitations
- Does **not** conduct literature reviews, recompute statistical hypothesis tests, or digitize raster-only plots lacking source tables.
- When `soffice` is unavailable, `pdf_export_sanity` and `png_visual_sanity` are transparently marked `SKIPPED` rather than falsely claiming visual verification.
