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
        # Verify native placeholder reuse & zero redundant claim box on templated Mode A deck
        ev_v1_doc = json.loads(ev_v1.read_text(encoding="utf-8"))
        assert ev_v1_doc["slides"][1].get("template_placeholder_reused") is True, f"Expected native placeholder reuse on slide 2: {ev_v1_doc['slides'][1]}"
        from pptx import Presentation as _PrsCheck  # type: ignore

        v1_prs_chk = _PrsCheck(str(deck_v1))
        assert not any(
            sh.has_text_frame and "Key Claim:" in sh.text_frame.text for sl_c in v1_prs_chk.slides for sh in sl_c.shapes
        ), "Templated deck should not stamp redundant 'Key Claim:' rounded-rect box by default!"

        audit_v1_p = tmp / "out" / "audit_v1.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
            "--pptx", str(deck_v1), "--template", str(tmpl_pptx),
            "--evidence-map", str(ev_v1), "--exact-slides", "4", "--out-audit", str(audit_v1_p),
        ])
        audit_v1 = json.loads(audit_v1_p.read_text(encoding="utf-8"))
        assert audit_v1["overall_status"] == "PASS", f"Mode A v1 audit failed: {json.dumps(audit_v1['checks'], indent=2)}"
        print("[PASS] Mode A (Paper + CSV Data-Bound 300 DPI Chart + Native Template Reuse + 14-point audit).")

        # Mode B: Surgical In-Place Edit (incl. mid-deck insert_slide WITH figure + caption, dict notes, Mode B --out-evidence)
        ops_b = json.loads((EXAMPLES_DIR / "sample_edit_ops.json").read_text(encoding="utf-8"))
        ops_b["operations"][2]["insert_at"] = 3
        ops_b["operations"][2]["figure"] = {"image_path": str(chart_png), "caption": "Figure 1: Data-bound SNR", "evidence_type": "data_bound_redraw"}
        ops_b["operations"][2]["speaker_notes"] = {
            "transition": "Next we verify the data-bound SNR plot.",
            "emphasis": "Error bars confirm consistent gain over Fixed-Duty.",
            "qa_backup": "Plotted verbatim from sample_metrics.csv."
        }
        ops_b_path = tmp / "work" / "ops_v2.json"
        ops_b_path.write_text(json.dumps(ops_b, ensure_ascii=False, indent=2), encoding="utf-8")

        deck_v2 = tmp / "out" / "deck_v2.pptx"
        clog_v2 = tmp / "out" / "change_log.json"
        ev_v2 = tmp / "out" / "slide_evidence_map_v2.json"
        snap_dir = tmp / "work" / "snapshots"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "edit_pptx.py"),
            "--input-pptx", str(deck_v1),
            "--ops", str(ops_b_path),
            "--out-pptx", str(deck_v2),
            "--out-changelog", str(clog_v2),
            "--snapshot-dir", str(snap_dir),
            "--base-evidence", str(ev_v1),
            "--out-evidence", str(ev_v2),
        ])
        clog = json.loads(clog_v2.read_text(encoding="utf-8"))
        assert clog["summary"]["applied"] == 3 and clog["summary"]["failed"] == 0 and clog["summary"]["final_slide_count"] == 5
        ev_v2_doc = json.loads(ev_v2.read_text(encoding="utf-8"))
        assert ev_v2_doc["slide_count"] == 5 and all(s.get("source_refs") for s in ev_v2_doc["slides"]), f"Mode B evidence map incomplete: {ev_v2_doc}"

        # Verify inserted slide #3 embeds figure and formats dict speaker notes cleanly (never raw Python dict!)
        v2_prs = _PrsCheck(str(deck_v2))
        assert sum(1 for sh in v2_prs.slides[2].shapes if sh.shape_type == 13) == 1, "Inserted slide #3 missing embedded figure!"
        s3_notes = v2_prs.slides[2].notes_slide.notes_text_frame.text
        assert "[Transition]" in s3_notes and "{'transition'" not in s3_notes, f"Dict speaker notes not formatted cleanly: {s3_notes}"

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
            "--evidence-map", str(ev_v2), "--exact-slides", "5",
            "--out-audit", str(audit_v2_p),
        ])
        audit_v2 = json.loads(audit_v2_p.read_text(encoding="utf-8"))
        assert audit_v2["overall_status"] == "PASS", f"Mode B v2 audit failed: {json.dumps(audit_v2['checks'], indent=2)}"
        print("[PASS] Mode B (Mid-Deck insert_slide w/ Figure+Dict Notes + Mode B Evidence Map + Diff + 14-point audit).")

        # Edge-case regression suite: CJK <a:ea> XML binding + ZH localization + 12-row highlight preservation
        zh_spec = {
            "case_id": "ZH_SELFTEST",
            "deck_title": "基于自适应采样的光谱降噪汇报",
            "audience": "组会汇报",
            "duration_minutes": 10,
            "sources": [{"id": "S1", "file": "paper_zh.md", "notes": "中文测试论文"}],
            "slides": [
                {
                    "section": "title", "narrative_role": "title_hook", "layout_type": "title",
                    "title": "基于自适应时间采样的拉曼光谱信噪比提升研究",
                    "bullets": ["实验组会汇报", "郑州大学示例"],
                    "speaker_notes": {"transition": "欢迎各位老师和同学。", "emphasis": "今天汇报自适应采样结果。", "qa_backup": "详见表1。"},
                    "source_refs": [{"file": "paper_zh.md", "section": "摘要", "page": 1}],
                },
                {
                    "section": "results", "narrative_role": "data_evidence", "layout_type": "table_slide",
                    "title": "第 11 组方法取得最高信噪比 31.7 dB（详见 Section 3.2）",
                    "claim": "在 12 组对比中，本方法显著优于基线",
                    "table": {
                        "headers": ["方法", "信噪比 (dB)"],
                        "rows": [[f"基线 {i}", f"{20 + i * 0.5:.1f}"] for i in range(1, 11)] + [["本文方法", "31.7"], ["备用", "29.0"]],
                        "highlight_row": 10,
                    },
                    "speaker_notes": {"transition": "接下来看完整对比表。", "emphasis": "注意高亮行本文方法达到 31.7 dB。", "qa_backup": "来自实验记录表 1。"},
                    "source_refs": [{"file": "paper_zh.md", "section": "实验结果", "figure_or_table": "表 1"}],
                },
            ],
        }
        zh_spec_p = tmp / "work" / "zh_spec.json"
        zh_spec_p.write_text(json.dumps(zh_spec, ensure_ascii=False, indent=2), encoding="utf-8")
        zh_pptx = tmp / "out" / "zh_deck.pptx"
        zh_ev = tmp / "out" / "zh_ev.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "build_deck.py"),
            "--spec", str(zh_spec_p), "--template", str(tmpl_pptx),
            "--out-pptx", str(zh_pptx), "--out-evidence", str(zh_ev),
        ])
        zh_prs = _PrsCheck(str(zh_pptx))
        s2_xml = ET.tostring(zh_prs.slides[1]._element, encoding="unicode")
        assert ":ea " in s2_xml or "a:ea" in s2_xml or "}ea" in s2_xml, "Missing <a:ea> East Asian font binding on CJK slide!"
        assert any("来源：" in sh.text_frame.text for sh in zh_prs.slides[1].shapes if sh.has_text_frame), "Expected ZH localized '来源：' citation strip!"
        assert "【过渡】" in zh_prs.slides[1].notes_slide.notes_text_frame.text, "Expected ZH localized speaker notes!"
        tbl_s2 = next(sh.table for sh in zh_prs.slides[1].shapes if sh.has_table)
        assert any("本文方法" in row.cells[0].text for row in tbl_s2.rows), "highlight_row=10 was lost during table condensation!"

        # Edge-case regression: GroupShape replace_text + tiny-badge skip in update_bullets + negative/% CSV chart
        from pptx.util import Inches as _In, Pt as _Pt  # type: ignore

        edge_prs = _PrsCheck(str(tmpl_pptx))
        s_ed = edge_prs.slides.add_slide(edge_prs.slide_layouts[1])
        s_ed.shapes.title.text = "Edge Case Slide"
        badge = s_ed.shapes.add_textbox(_In(11.6), _In(0.2), _In(1.0), _In(0.35))
        badge.text_frame.text = "TAG"
        body_e = next(ph for ph in s_ed.placeholders if ph.placeholder_format.idx != s_ed.shapes.title.placeholder_format.idx)
        body_e.text = "Original bullet"
        grp = s_ed.shapes.add_group_shape()
        gtb = grp.shapes.add_textbox(_In(1.0), _In(5.0), _In(4.0), _In(0.6))
        gtb.text_frame.paragraphs[0].text = "OldGroupToken"
        edge_in = tmp / "work" / "edge_in.pptx"
        edge_prs.save(str(edge_in))

        edge_ops = {
            "version_label": "v2_edge",
            "reason": "Test tiny-badge skipping, GroupShape CJK replace, and dict notes",
            "operations": [
                {"action": "update_bullets", "slide_number": 2, "bullets": ["新版要点 A", "新版要点 B"], "reason": "Must pick body placeholder, not tiny TAG badge"},
                {"action": "replace_text", "slide_number": 2, "find": "OldGroupToken", "replace": "组合框新词", "reason": "GroupShape CJK edit"},
                {"action": "update_notes", "slide_number": 2, "new_notes": {"transition": "过渡句", "emphasis": "重点句", "qa_backup": "证据句"}, "reason": "Dict notes"},
            ],
        }
        edge_ops_p = tmp / "work" / "edge_ops.json"
        edge_ops_p.write_text(json.dumps(edge_ops, ensure_ascii=False, indent=2), encoding="utf-8")
        edge_out = tmp / "work" / "edge_out.pptx"
        edge_clog = tmp / "work" / "edge_clog.json"
        edge_diff = tmp / "work" / "edge_diff.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "edit_pptx.py"),
            "--input-pptx", str(edge_in), "--ops", str(edge_ops_p),
            "--out-pptx", str(edge_out), "--out-changelog", str(edge_clog),
        ])
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "diff_and_rollback_pptx.py"), "diff",
            "--before", str(edge_in), "--after", str(edge_out), "--expected-modified", "2", "--out", str(edge_diff),
        ])
        e_out_prs = _PrsCheck(str(edge_out))
        badge_after = next(sh for sh in e_out_prs.slides[1].shapes if sh.has_text_frame and sh.text_frame.text.strip() == "TAG")
        assert badge_after is not None, "update_bullets wrongly overwrote tiny TAG badge!"
        assert "组合框新词" in ET.tostring(e_out_prs.slides[1]._element, encoding="unicode"), "GroupShape replace_text failed!"
        assert 2 in json.loads(edge_diff.read_text(encoding="utf-8"))["changed_slide_numbers"]

        neg_csv = tmp / "work" / "neg_metrics.csv"
        neg_csv.write_text("stage,delta_pct\nBaseline,0%\nAblation,-12.4%\nMissing,NA\nOurs,18.5%\n", encoding="utf-8")
        neg_png = tmp / "work" / "neg_line.png"
        neg_prov = tmp / "work" / "neg_prov.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "render_data_chart.py"),
            "--data", str(neg_csv), "--chart-type", "line",
            "--x-col", "stage", "--y-col", "delta_pct",
            "--title", "Relative Gain Across Stages",
            "--out-png", str(neg_png), "--out-provenance", str(neg_prov),
        ])
        assert neg_png.exists() and neg_png.stat().st_size > 1000
        print("[PASS] Regressions (CJK <a:ea>, ZH chrome, 12-row highlight table, GroupShape/badge edit, negative/% line chart).")

        # Mode C: Verified SHA256 Rollback to v001 + Contract-Safe result.json (incl. --extra-fields-json)
        restored_p = tmp / "work" / "restored_v1.pptx"
        vhist_p = snap_dir / "version_history.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "diff_and_rollback_pptx.py"), "rollback",
            "--history", str(vhist_p), "--to-version", "v001",
            "--out-pptx", str(restored_p),
            "--reason", "Self-test verified rollback to v001",
        ])
        assert sha256_file(restored_p) == sha256_file(deck_v1), "Rollback SHA256 mismatch!"

        case_json_ext = tmp / "case_ext.json"
        case_json_ext.write_text(
            json.dumps({
                "case_id": "SELFTEST_PPT_6AD93034",
                "output_contract": {"required_fields": ["case_id", "status", "summary", "editable_source", "exports", "provenance_and_changes", "audit_summary", "custom_review_notes"]},
            }),
            encoding="utf-8",
        )
        res_p = tmp / "out" / "result.json"
        run_cmd([
            sys.executable, str(SCRIPTS_DIR / "build_result_json.py"),
            "--case-json", str(case_json_ext),
            "--status", "completed",
            "--summary", "Generated 4-slide template-bound deck with data-bound chart, applied v2 surgical revision with Mode B evidence map & diff PASS, and verified rollback.",
            "--editable-source", str(deck_v2),
            "--evidence-map-json", str(ev_v2),
            "--changelog-json", str(clog_v2),
            "--diff-json", str(diff_p),
            "--version-history-json", str(vhist_p),
            "--chart-provenance-json", str(chart_prov),
            "--audit-json", str(audit_v2_p),
            "--extra-fields-json", json.dumps({"custom_review_notes": "All 5 slides verified."}),
            "--out", str(res_p),
        ])
        res_doc = json.loads(res_p.read_text(encoding="utf-8"))
        assert res_doc["status"] == "completed"
        assert res_doc["custom_review_notes"] == "All 5 slides verified."
        assert res_doc["output_contract_check"]["missing_keys"] == []
        assert res_doc["provenance_and_changes"]["slide_diff_summary"]["master_and_theme_invariant"] is True
        assert res_doc["provenance_and_changes"]["version_count"] == 3
        print("[PASS] Mode C (Verified SHA256 Rollback + --extra-fields-json Contract-Safe result.json).")

    print("\nALL SELF-TESTS PASSED SUCCESSFULLY!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
