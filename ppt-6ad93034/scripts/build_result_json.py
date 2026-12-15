#!/usr/bin/env python3
"""Verify real presentation artifacts on disk (SHA256) and assemble contract-safe result.json."""

from __future__ import annotations

import argparse
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def verify_artifact(path_str: str) -> Dict[str, Any]:
    p = Path(path_str)
    if not p.exists():
        return {"path": str(p), "exists": False, "bytes": 0, "sha256": None}
    sz = p.stat().st_size
    if sz == 0:
        return {"path": str(p), "exists": False, "bytes": 0, "sha256": None, "error": "zero-byte artifact"}
    return {"path": str(p), "exists": True, "bytes": sz, "sha256": sha256_file(p)}


def load_opt_json(path_str: str) -> Any:
    if path_str and Path(path_str).exists():
        return json.loads(Path(path_str).read_text(encoding="utf-8-sig"))
    return None


def main() -> int:
    parser = argparse.ArgumentParser(description="Build Harbor contract-safe result.json for Academic PPT Generation & Editing.")
    parser.add_argument("--case-json", required=True)
    parser.add_argument("--status", default="completed", choices=["completed", "partial", "failed"])
    parser.add_argument("--summary", required=True)
    parser.add_argument("--editable-source", action="append", default=[])
    parser.add_argument("--export-file", action="append", default=[])
    parser.add_argument("--evidence-map-json", default="")
    parser.add_argument("--changelog-json", default="")
    parser.add_argument("--diff-json", default="")
    parser.add_argument("--version-history-json", default="")
    parser.add_argument("--chart-provenance-json", action="append", default=[])
    parser.add_argument("--audit-json", default="")
    parser.add_argument("--uncertainty", action="append", default=[])
    parser.add_argument("--extra-fields-json", default="", help="Optional JSON file or inline JSON object merging custom case.json output_contract top-level fields")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()

    case_data = json.loads(Path(args.case_json).read_text(encoding="utf-8-sig"))
    case_id = case_data.get("case_id") or case_data.get("id") or "UNKNOWN_CASE"

    editable_records = [verify_artifact(p) for p in args.editable_source]
    export_records = [verify_artifact(p) for p in args.export_file]
    missing_files = [r["path"] for r in editable_records + export_records if not r["exists"]]

    effective_status = args.status
    if missing_files and effective_status == "completed":
        effective_status = "partial"

    ev_map = load_opt_json(args.evidence_map_json)
    clog = load_opt_json(args.changelog_json)
    diff_doc = load_opt_json(args.diff_json)
    vhist = load_opt_json(args.version_history_json)
    chart_provs = [load_opt_json(p) for p in args.chart_provenance_json if load_opt_json(p)]
    audit = load_opt_json(args.audit_json)

    uncertainties: List[Any] = list(args.uncertainty)
    if ev_map and ev_map.get("uncertainties"):
        uncertainties.extend(ev_map["uncertainties"])
    if ev_map and ev_map.get("font_fallback_note"):
        fnote = ev_map["font_fallback_note"]
        if not any(fnote in str(u) for u in uncertainties):
            uncertainties.append({"severity": "info", "reason": fnote})
    if missing_files:
        uncertainties.append({"severity": "warning", "reason": f"Missing declared output artifacts: {missing_files}"})

    result: Dict[str, Any] = {
        "schema_version": "1.2.0",
        "case_id": case_id,
        "status": effective_status,
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "summary": args.summary,
        "editable_source": editable_records,
        "exports": export_records,
        "slide_evidence_map": args.evidence_map_json if ev_map else None,
        "sources": ev_map.get("sources", []) if ev_map else [],
        "provenance_and_changes": {
            "evidence_map_path": args.evidence_map_json if ev_map else None,
            "mapped_slide_count": ev_map.get("slide_count") if ev_map else None,
            "change_log_path": args.changelog_json if clog else None,
            "change_log_summary": clog.get("summary") if clog else None,
            "slide_diff_path": args.diff_json if diff_doc else None,
            "slide_diff_summary": {
                "master_and_theme_invariant": diff_doc.get("master_and_theme_invariant"),
                "changed_slide_numbers": diff_doc.get("changed_slide_numbers"),
                "unchanged_slide_numbers": diff_doc.get("unchanged_slide_numbers"),
                "unexpected_modified_slides": diff_doc.get("unexpected_modified_slides"),
            } if diff_doc else None,
            "version_history_path": args.version_history_json if vhist else None,
            "version_count": len(vhist.get("versions") or []) if vhist else None,
            "data_bound_charts": [
                {"png": cp.get("output_png"), "source_data": cp.get("source_data_file"), "chart_type": cp.get("chart_type"), "source_sha256": cp.get("source_data_sha256")}
                for cp in chart_provs
            ],
        },
        "audit_summary": {
            "audit_path": args.audit_json if audit else None,
            "overall_status": audit.get("overall_status") if audit else None,
            "checks": {k: v.get("status") for k, v in (audit.get("checks") or {}).items()} if audit else None,
        },
        "uncertainties": uncertainties,
    }

    if args.extra_fields_json:
        raw_ef = args.extra_fields_json.strip()
        ef_obj = json.loads(Path(raw_ef).read_text(encoding="utf-8-sig")) if Path(raw_ef).exists() else json.loads(raw_ef)
        if isinstance(ef_obj, dict):
            protected = {"schema_version", "case_id", "status", "generated_at_utc", "editable_source", "exports", "provenance_and_changes", "audit_summary"}
            for k, v in ef_obj.items():
                if k not in protected:
                    result[k] = v

    contract = case_data.get("output_contract")
    expected_keys: List[str] = []
    if isinstance(contract, dict):
        expected_keys = list(contract.get("required_fields", [])) or list(contract.get("fields", [])) or [k for k in contract if k not in {"required_fields", "fields", "description", "schema"}]
    elif isinstance(contract, list):
        expected_keys = [str(k) for k in contract]
    missing_keys = [k for k in expected_keys if k not in result]
    if expected_keys:
        result["output_contract_check"] = {"expected_keys": expected_keys, "missing_keys": missing_keys}

    out_p = Path(args.out)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "written": str(out_p),
        "case_id": case_id,
        "status": effective_status,
        "verified_editable": sum(1 for r in editable_records if r["exists"]),
        "verified_exports": sum(1 for r in export_records if r["exists"]),
        "missing_files": missing_files,
        "missing_contract_keys": missing_keys,
    }, ensure_ascii=False, indent=2))
    return 0 if not missing_files else 1


if __name__ == "__main__":
    raise SystemExit(main())
