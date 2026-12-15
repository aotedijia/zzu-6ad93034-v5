# Troubleshooting Guide (`academic-ppt-generator-editor`)

| Issue | Root Cause | Exact Remediation |
|---|---|---|
| **Numeric verification warning in `validate_deck_spec.py`** | A decimal/percentage/sample-size on a slide was rounded or typed slightly differently from the source paper/CSV. | Check `unverified_numbers` in `spec_validation.json`, restore exact source digits from `paper_extracted.json` or raw CSV, and re-run validation. |
| **Raster plot has no underlying CSV/table** | Source figure is a bitmap/microscopy image without raw data. | **Never fabricate or guess numbers to redraw it.** Crop the original figure at ≥ 200 DPI using `extract_paper_assets.py --crop-box`, insert with aspect-ratio lock, and log the raster-only boundary in `uncertainties`. |
| **Untouched slide unexpectedly changed in `diff_and_rollback_pptx.py`** | An overly broad `replace_text` op omitted `slide_number` or mutated global text. | Run `diff_and_rollback_pptx.py rollback` to restore the pre-edit snapshot, scope `replace_text` with `"slide_number": <N>`, and re-apply `edit_pptx.py`. |
| **Title wraps onto body or body hits footer** | Long title (> 58 chars) or tall template placeholder. | Both `build_deck.py` and `edit_pptx.py` auto-scale long titles and clamp reused body placeholders above `content_bottom`; verify with `render_and_audit_pptx.py --template`. |
| **CJK tofu boxes in LibreOffice PDF** | Template Latin font lacks CJK glyphs on Linux host. | Pass `--font-name "Noto Sans CJK SC"` (or rely on automatic `fc-list` CJK detection in `build_deck.py`/`render_data_chart.py`) and verify `pdf_embedded_fonts` in `pptx_audit.json`. |
| **LibreOffice (`soffice`) unavailable or times out** | Renderer absent on local host or heavy embedded bitmap. | `render_and_audit_pptx.py` marks `pdf_export_sanity`/`png_visual_sanity` as `SKIPPED` (not `FAIL`) while completing all 12 structural/template/WCAG checks; never list a non-existent `.pdf` in `build_result_json.py`. |
