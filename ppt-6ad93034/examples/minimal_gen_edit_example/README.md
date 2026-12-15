# Minimal Synthetic Generation & Versioned Editing Example

This folder contains **pure UTF-8 text synthetic files** (zero binaries) demonstrating Mode A (generation + data-bound chart), Mode B (surgical versioned edit + untouched-slide diff), Mode C (verified rollback), and **explicitly labeled synthetic illustrative outputs**.

## Contents
- **Synthetic Inputs**: `sample_paper.md`, `sample_metrics.csv`, `sample_deck_spec.json`, `sample_edit_ops.json`
- **Labeled Synthetic Illustrative Outputs**: `sample_output_result_example.json`, `sample_slide_diff_example.json` (both stamped with `_example_notice`; not formal benchmark results).

## Minimal Walkthrough Commands
```bash
# 1. Extract manuscript evidence
python ../../scripts/extract_paper_assets.py --file sample_paper.md --out /tmp/ge_work/paper_extracted.json

# 2. Render data-bound 300 DPI bar chart from real CSV data
python ../../scripts/render_data_chart.py \
  --data sample_metrics.csv --chart-type bar \
  --x-col method --y-col mean_snr_db --yerr-col snr_sd \
  --title "Mean Spectral SNR by Policy" --xlabel "Control Policy" --ylabel "Mean SNR (dB)" \
  --out-png /tmp/ge_work/fig_snr.png --out-provenance /tmp/ge_work/chart_provenance.json

# 3. Validate deck spec (schema + figure IDs + numeric fidelity against manuscript & CSV)
python ../../scripts/validate_deck_spec.py \
  --spec sample_deck_spec.json --paper-extracted /tmp/ge_work/paper_extracted.json \
  --data-file sample_metrics.csv --out /tmp/ge_work/spec_val.json

# 4. Build v1 editable PPTX
python ../../scripts/build_deck.py \
  --spec sample_deck_spec.json --out-pptx /tmp/ge_work/deck_v1.pptx \
  --out-evidence /tmp/ge_work/slide_evidence_map.json

# 5. Apply surgical v2 revision with snapshot archiving
python ../../scripts/edit_pptx.py \
  --input-pptx /tmp/ge_work/deck_v1.pptx --ops sample_edit_ops.json \
  --out-pptx /tmp/ge_work/deck_v2.pptx --out-changelog /tmp/ge_work/change_log.json \
  --snapshot-dir /tmp/ge_work/snapshots

# 6. Verify slide-by-slide diff (Slide Master & Slide 1 untouched)
python ../../scripts/diff_and_rollback_pptx.py diff \
  --before /tmp/ge_work/deck_v1.pptx --after /tmp/ge_work/deck_v2.pptx \
  --expected-modified 2,3,4 --out /tmp/ge_work/slide_diff.json
```

For full automated testing (synthesizing a custom 16:9 institutional template + Mode A/B/C + numeric hallucination guard + 14-point audit), run:
```bash
python ../../tests/run_self_test.py
```
