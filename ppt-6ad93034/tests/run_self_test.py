#!/usr/bin/env python3
"""End-to-end self-test suite for academic-ppt-generator-editor (ppt-6ad93034).

Synthesizes all binary test fixtures (.pptx institutional template, data-bound PNG charts) inside
tempfile.TemporaryDirectory() so the skill package remains 100% pure UTF-8 text / zero-binary.
"""

from __future__ import annotations

import hashlib
import json
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import List


SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
EXAMPLES_DIR = SKILL_ROOT / "examples" / "minimal_gen_edit_example"


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def run_cmd(args: List[str], expect_ok: bool = True) -> subprocess.CompletedProcess:
    proc = subprocess.run(args, capture_output=True, text=True, check=False)
    if expect_ok and proc.returncode != 0:
        raise AssertionError(
            f"Command failed (rc={proc.returncode}): {' '.join(args)}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def test_package_integrity() -> None:
    required = [
        SKILL_ROOT / "SKILL.md",
        SKILL_ROOT / "SUBMISSION.md",
        SKILL_ROOT / "README.md",
        SKILL_ROOT / "GITHUB_URL.txt",
        SKILL_ROOT / "references" / "generation_presets.json",
        SKILL_ROOT / "references" / "deck_editing_rules.md",
        SKILL_ROOT / "references" / "deck_spec_template.json",
        SKILL_ROOT / "references" / "edit_ops_template.json",
        SKILL_ROOT / "references" / "output_contract_guide.md",
        SKILL_ROOT / "references" / "troubleshooting.md",
        EXAMPLES_DIR / "sample_paper.md",
        EXAMPLES_DIR / "sample_metrics.csv",
        EXAMPLES_DIR / "sample_deck_spec.json",
        EXAMPLES_DIR / "sample_edit_ops.json",
        EXAMPLES_DIR / "sample_output_result_example.json",
        EXAMPLES_DIR / "sample_slide_diff_example.json",
    ]
    for p in required:
        assert p.exists(), f"Missing required package file: {p}"

    sub_txt = (SKILL_ROOT / "SUBMISSION.md").read_text(encoding="utf-8")
    for heading in ("好任务", "好作品", "好效果"):
        assert heading in sub_txt, f"SUBMISSION.md missing required section: {heading}"

    for ex_out in (EXAMPLES_DIR / "sample_output_result_example.json", EXAMPLES_DIR / "sample_slide_diff_example.json"):
        doc = json.loads(ex_out.read_text(encoding="utf-8"))
        assert "ILLUSTRATIVE SYNTHETIC EXAMPLE" in str(doc.get("_example_notice", "")), f"Missing synthetic example label in {ex_out}"

    binary_exts = {".pptx", ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".docx", ".xlsx", ".zip", ".pyc", ".whl"}
    files = [p for p in SKILL_ROOT.rglob("*") if p.is_file() and "__pycache__" not in p.parts]
    assert len(files) <= 50, f"Too many files in skill package: {len(files)} > 50"
    total_bytes = 0
    for f in files:
        assert not f.is_symlink(), f"Symlink disallowed: {f}"
        assert f.suffix.lower() not in binary_exts, f"Binary file disallowed in skill package: {f}"
        sz = f.stat().st_size
        assert sz <= 500 * 1024, f"File exceeds 500 KB: {f}"
        total_bytes += sz
        text = f.read_text(encoding="utf-8")
        assert not re.search(r"ghp_[A-Za-z0-9_]{10,}", text), f"Token leak in {f}"
    assert total_bytes <= 2 * 1024 * 1024, f"Total package size exceeds 2 MB: {total_bytes}"
    print(f"[PASS] Package integrity: {len(files)} UTF-8 text files, {total_bytes / 1024:.1f} KB total, zero binaries.")


def test_cli_flag_parity() -> None:
    skill_md = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")
    blocks = re.findall(r"```bash\s*(.*?)```", skill_md, flags=re.S)
    checked = 0
    for blk in blocks:
        joined = re.sub(r"\\\s*\n", " ", blk)
        for line in joined.splitlines():
            m = re.search(r"scripts/([a-zA-Z0-9_]+\.py)\s+([a-z]+)?(.*)", line)
            if not m:
                continue
            script_name = m.group(1)
            maybe_sub = (m.group(2) or "").strip()
            rest = m.group(3)
            cmd = [sys.executable, str(SCRIPTS_DIR / script_name)]
            if maybe_sub and not maybe_sub.startswith("-"):
                cmd.append(maybe_sub)
            cmd.append("--help")
            help_out = run_cmd(cmd).stdout
            flags = re.findall(r"(--[a-z0-9][a-z0-9-]*)", rest)
            for fl in flags:
                assert fl in help_out, f"SKILL.md references unknown flag {fl} for {script_name} {maybe_sub}"
            checked += 1
    assert checked >= 10, f"Expected >=10 CLI invocations checked in SKILL.md, got {checked}"
    print(f"[PASS] CLI flag parity: verified {checked} command invocations in SKILL.md against --help.")


def make_custom_institutional_template(path: Path) -> None:
    """Create a 16:9 institutional template with custom teal/navy a:clrScheme XML and 1 starter slide."""
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches  # type: ignore

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    master = prs.slide_masters[0]
    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ET.register_namespace("a", ns)
    for rel in master.part.rels.values():
        if "theme" in rel.reltype:
            root = ET.fromstring(rel.target_part.blob)
            clr = root.find(f".//{{{ns}}}clrScheme")
            custom_map = {
                "dk2": "0F2C59",
                "accent1": "0072B2",
                "accent2": "D55E00",
                "accent3": "009E73",
            }
            if clr is not None:
                for tag, hexv in custom_map.items():
                    node = clr.find(f"{{{ns}}}{tag}")
                    if node is not None:
                        srgb = node.find(f"{{{ns}}}srgbClr")
                        if srgb is not None:
                            srgb.attrib["val"] = hexv
            fscheme = root.find(f".//{{{ns}}}fontScheme")
            if fscheme is not None:
                for blk_name in ("majorFont", "minorFont"):
                    blk = fscheme.find(f"{{{ns}}}{blk_name}")
                    if blk is not None:
                        lat = blk.find(f"{{{ns}}}latin")
                        if lat is not None:
                            lat.attrib["typeface"] = "Arial"
            rel.target_part._blob = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            break

    sample = prs.slides.add_slide(prs.slide_layouts[0])
    if sample.shapes.title:
        sample.shapes.title.text = "STARTER SLIDE TO BE CLEARED"
    prs.save(str(path))


def main() -> int:
    test_package_integrity()
    test_cli_flag_parity()

    with tempfile.TemporaryDirectory(prefix="ppt6ad_selftest_") as td:
        tmp = Path(td)
        tmpl_pptx = tmp / "institutional_template.pptx"
        make_custom_institutional_template(tmpl_pptx)

        case_json = tmp / "case.json"
        case_json.write_text(
            json.dumps({
                "case_id": "SELFTEST_PPT_6AD93034",
                "output_contract": {"required_fields": ["case_id", "status", "summary", "editable_source", "exports", "provenance_and_changes", "audit_summary"]},
            }),
            encoding="utf-8",
        )

        # Step 1 & 2: Probe & Inspect template
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "env_and_input_probe.py"),
            "--input-dir", str(tmp), "--work-dir", str(tmp / "work"), "--output-dir", str(tmp / "out"),
            "--out", str(tmp / "work" / "env_probe.json"),
        ])
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "inspect_pptx_template.py"),
            "--pptx", str(tmpl_pptx), "--out", str(tmp / "work" / "tmpl_profile.json"),
        ])

        # Mode A: Extract manuscript + Render Data-Bound Chart from CSV + Validate Numeric Fidelity + Build v1
        paper_json = tmp / "work" / "paper_extracted.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "extract_paper_assets.py"),
            "--file", str(EXAMPLES_DIR / "sample_paper.md"),
            "--out", str(paper_json),
        ])

        chart_png = tmp / "work" / "fig_snr.png"
        chart_prov = tmp / "work" / "chart_provenance.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "render_data_chart.py"),
            "--data", str(EXAMPLES_DIR / "sample_metrics.csv"),
            "--chart-type", "bar",
            "--x-col", "method", "--y-col", "mean_snr_db", "--yerr-col", "snr_sd",
            "--title", "Mean Spectral SNR Across Control Policies",
            "--xlabel", "Control Policy", "--ylabel", "Mean SNR (dB)",
            "--template", str(tmpl_pptx),
            "--out-png", str(chart_png),
            "--out-provenance", str(chart_prov),
        ])
        cp = json.loads(chart_prov.read_text(encoding="utf-8"))
        assert chart_png.exists() and len(cp["plotted_records"]) == 3 and cp["template_palette_used"] is True

        # Add a data-bound figure slide onto sample_deck_spec.json
        spec_v1 = json.loads((EXAMPLES_DIR / "sample_deck_spec.json").read_text(encoding="utf-8"))
        spec_v1["slides"].append({
            "section": "figure_evidence",
            "narrative_role": "ablation_comparison",
            "layout_type": "figure_focus",
            "title": "Data-Bound SNR Comparison Confirms +5.3 dB Gain",
            "claim": "ATAS reaches 31.7 dB mean SNR vs 26.4 dB baseline",
            "bullets": [
                "Plotted directly from sample_metrics.csv at 300 DPI",
                "Error bars depict exact SD (0.8, 0.6, 0.5 dB)"
            ],
            "figure": {
                "image_path": str(chart_png),
                "caption": "Figure 1: Mean SNR (dB) with SD error bars from sample_metrics.csv",
                "evidence_type": "data_bound_redraw"
            },
            "speaker_notes": {
                "transition": "Visualizing the exact CSV numbers clarifies the SNR margin.",
                "emphasis": "Notice the non-overlapping error bars between Fixed-Duty and ATAS.",
                "qa_backup": "Chart SHA256 logged in chart_provenance.json."
            },
            "source_refs": [{"file": "sample_metrics.csv", "section": "3. Experimental Results", "figure_or_table": "Figure 1", "evidence_type": "data_bound_redraw"}],
        })
        spec_v1_path = tmp / "work" / "spec_v1.json"
        spec_v1_path.write_text(json.dumps(spec_v1, ensure_ascii=False, indent=2), encoding="utf-8")

        # Negative test: inject hallucinated number '99.9%' -> numeric verifier MUST flag it!
        bad_spec = json.loads(json.dumps(spec_v1))
        bad_spec["slides"][1]["left_bullets"].append("Hallucinated efficiency hit 99.9% unexpectedly")
        bad_spec_path = tmp / "work" / "bad_spec.json"
        bad_spec_path.write_text(json.dumps(bad_spec, ensure_ascii=False, indent=2), encoding="utf-8")
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "validate_deck_spec.py"),
            "--spec", str(bad_spec_path),
            "--paper-extracted", str(paper_json),
            "--data-file", str(EXAMPLES_DIR / "sample_metrics.csv"),
            "--out", str(tmp / "work" / "bad_val.json"),
        ])
        bad_val = json.loads((tmp / "work" / "bad_val.json").read_text(encoding="utf-8"))
        assert any("99.9%" in x for x in bad_val["metrics"]["unverified_numbers"]), f"Failed to detect hallucinated number: {bad_val}"
        print("[PASS] Negative guard: numeric fidelity verifier caught fabricated '99.9%'.")

        # Clean spec validation + Mode A build + 14-point audit
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "validate_deck_spec.py"),
            "--spec", str(spec_v1_path),
            "--paper-extracted", str(paper_json),
            "--data-file", str(EXAMPLES_DIR / "sample_metrics.csv"),
            "--template-profile", str(tmp / "work" / "tmpl_profile.json"),
            "--out", str(tmp / "work" / "spec_v1_val.json"),
        ])
        deck_v1 = tmp / "out" / "deck_v1.pptx"
        ev_v1 = tmp / "out" / "slide_evidence_map.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "build_deck.py"),
            "--spec", str(spec_v1_path),
            "--template", str(tmpl_pptx),
            "--out-pptx", str(deck_v1),
            "--out-evidence", str(ev_v1),
        ])
        audit_v1_p = tmp / "out" / "audit_v1.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
            "--pptx", str(deck_v1), "--template", str(tmpl_pptx),
            "--evidence-map", str(ev_v1), "--out-audit", str(audit_v1_p),
        ])
        audit_v1 = json.loads(audit_v1_p.read_text(encoding="utf-8"))
        assert audit_v1["overall_status"] == "PASS", f"Mode A v1 audit failed: {json.dumps(audit_v1['checks'], indent=2)}"
        print("[PASS] Mode A (Paper + CSV Data-Bound 300 DPI Chart + Institutional Template + 14-point audit).")

        # Mode B: Surgical In-Place Edit (incl. mid-deck insert_slide WITH figure at pos 3!) + Snapshot + SequenceMatcher Diff
        ops_b = json.loads((EXAMPLES_DIR / "sample_edit_ops.json").read_text(encoding="utf-8"))
        # Operation 2 (index 2): insert a new figure slide mid-deck at position 3 (shifting old slides 3 & 4 -> 4 & 5!)
        # Note: ops execute sequentially, so op 1 updates table on slide 3 BEFORE op 2 inserts at position 3.
        ops_b["operations"][2]["insert_at"] = 3
        ops_b["operations"][2]["figure"] = {"image_path": str(chart_png)}
        ops_b_path = tmp / "work" / "ops_v2.json"
        ops_b_path.write_text(json.dumps(ops_b, ensure_ascii=False, indent=2), encoding="utf-8")

        deck_v2 = tmp / "out" / "deck_v2.pptx"
        clog_v2 = tmp / "out" / "change_log.json"
        snap_dir = tmp / "work" / "snapshots"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "edit_pptx.py"),
            "--input-pptx", str(deck_v1),
            "--ops", str(ops_b_path),
            "--out-pptx", str(deck_v2),
            "--out-changelog", str(clog_v2),
            "--snapshot-dir", str(snap_dir),
        ])
        clog = json.loads(clog_v2.read_text(encoding="utf-8"))
        assert clog["summary"]["applied"] == 3 and clog["summary"]["failed"] == 0 and clog["summary"]["final_slide_count"] == 5

        # Verify inserted slide #3 genuinely embeds the figure picture
        from pptx import Presentation as _Prs  # type: ignore

        v2_prs = _Prs(str(deck_v2))
        assert sum(1 for sh in v2_prs.slides[2].shapes if sh.shape_type == 13) == 1, "Inserted slide #3 missing embedded figure!"

        diff_p = tmp / "out" / "slide_diff.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "diff_and_rollback_pptx.py"), "diff",
            "--before", str(deck_v1), "--after", str(deck_v2),
            "--expected-modified", "2,3,4",
            "--out", str(diff_p),
        ])
        diff_doc = json.loads(diff_p.read_text(encoding="utf-8"))
        assert diff_doc["master_and_theme_invariant"] is True
        assert diff_doc["unexpected_modified_slides"] == [], f"Unexpected edits on untouched/shifted slides: {diff_doc}"
        assert 1 in diff_doc["unchanged_slide_numbers"] and 5 in diff_doc["unchanged_slide_numbers"], f"Expected slides 1 and shifted 5 unchanged: {diff_doc}"
        shifted_rec = next((s for s in diff_doc["slides"] if s["slide_number"] == 5), {})
        assert shifted_rec.get("change_type") == "shifted_unchanged", f"Expected slide 5 to be shifted_unchanged: {shifted_rec}"

        audit_v2_p = tmp / "out" / "audit_v2.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
            "--pptx", str(deck_v2), "--template", str(tmpl_pptx),
            "--out-audit", str(audit_v2_p),
        ])
        audit_v2 = json.loads(audit_v2_p.read_text(encoding="utf-8"))
        assert audit_v2["overall_status"] == "PASS", f"Mode B v2 audit failed: {json.dumps(audit_v2['checks'], indent=2)}"
        print("[PASS] Mode B (Mid-Deck insert_slide w/ Figure + SequenceMatcher Shifted-Unchanged Diff + 14-point audit).")

        # Mode C: Verified SHA256 Rollback to v001 + Contract-Safe result.json
        restored_p = tmp / "work" / "restored_v1.pptx"
        vhist_p = snap_dir / "version_history.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "diff_and_rollback_pptx.py"), "rollback",
            "--history", str(vhist_p), "--to-version", "v001",
            "--out-pptx", str(restored_p),
            "--reason", "Self-test verified rollback to v001",
        ])
        assert sha256_file(restored_p) == sha256_file(deck_v1), "Rollback SHA256 mismatch!"

        res_p = tmp / "out" / "result.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "build_result_json.py"),
            "--case-json", str(case_json),
            "--status", "completed",
            "--summary", "Generated 4-slide template-bound deck with data-bound chart, applied v2 surgical revision with untouched-slide diff PASS, and verified rollback.",
            "--editable-source", str(deck_v2),
            "--evidence-map-json", str(ev_v1),
            "--changelog-json", str(clog_v2),
            "--diff-json", str(diff_p),
            "--version-history-json", str(vhist_p),
            "--chart-provenance-json", str(chart_prov),
            "--audit-json", str(audit_v2_p),
            "--out", str(res_p),
        ])
        res_doc = json.loads(res_p.read_text(encoding="utf-8"))
        assert res_doc["status"] == "completed"
        assert res_doc["output_contract_check"]["missing_keys"] == []
        assert res_doc["provenance_and_changes"]["slide_diff_summary"]["master_and_theme_invariant"] is True
        assert res_doc["provenance_and_changes"]["version_count"] == 3
        print("[PASS] Mode C (Verified SHA256 Rollback + Complete Contract-Safe result.json).")

    print("\nALL SELF-TESTS PASSED SUCCESSFULLY!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
