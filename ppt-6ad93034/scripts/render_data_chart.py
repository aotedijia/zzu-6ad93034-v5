#!/usr/bin/env python3
"""Data-Bound Scientific Chart Renderer for Academic Presentations.

Strictly renders publication-grade 300 DPI charts ONLY from real structured data (.csv/.tsv/.json)
with zero fabricated values:
  - Supports chart types: bar, grouped_bar, line, scatter (auto-aggregating replicate rows to mean +/- SD).
  - Inherits primary/accent colors from --template <target.pptx> a:clrScheme or falls back to
    colorblind-safe Okabe-Ito palette.
  - Emits chart_provenance.json containing input SHA256, exact plotted statistics, axis labels & units.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import shutil
import subprocess
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


OKABE_ITO = ["#0072B2", "#D55E00", "#009E73", "#CC79A7", "#E69F00", "#56B4E9", "#0F172A"]


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def pick_mpl_font(blob: str) -> str:
    if has_cjk(blob):
        if shutil.which("fc-list"):
            try:
                proc = subprocess.run(["fc-list", ":lang=zh", "family"], capture_output=True, text=True, timeout=5, check=False)
                if proc.returncode == 0 and proc.stdout.strip():
                    fams = [ln.split(",")[0].strip() for ln in proc.stdout.splitlines() if ln.strip()]
                    for pref in ("Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Microsoft YaHei", "SimHei"):
                        if pref in fams:
                            return pref
                    return fams[0]
            except Exception:
                pass
        return "Microsoft YaHei"
    return "DejaVu Sans"


def extract_template_palette(template_pptx: Optional[Path]) -> List[str]:
    if not template_pptx or not template_pptx.exists():
        return list(OKABE_ITO)
    try:
        from pptx import Presentation  # type: ignore

        prs = Presentation(str(template_pptx))
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        found: Dict[str, str] = {}
        for rel in prs.slide_masters[0].part.rels.values():
            if "theme" in rel.reltype:
                root = ET.fromstring(rel.target_part.blob)
                clr = root.find(".//a:clrScheme", ns)
                if clr is not None:
                    for tag in ("accent1", "accent2", "accent3", "accent4", "dk2"):
                        node = clr.find(f"a:{tag}", ns)
                        if node is not None:
                            srgb = node.find("a:srgbClr", ns)
                            if srgb is not None and len(srgb.attrib.get("val", "")) == 6:
                                found[tag] = "#" + srgb.attrib["val"].upper()
                break
        ordered = [found[k] for k in ("accent1", "accent2", "accent3", "accent4", "dk2") if k in found]
        for c in OKABE_ITO:
            if c not in ordered:
                ordered.append(c)
        return ordered
    except Exception:
        return list(OKABE_ITO)


def to_float(val: Any) -> Optional[float]:
    if val is None:
        return None
    s = str(val).strip().rstrip("%").replace(",", "")
    if not s or s.lower() in {"na", "n/a", "nan", "null", "none", "-", "--"}:
        return None
    try:
        fv = float(s)
        return fv if (fv == fv and abs(fv) != float("inf")) else None
    except ValueError:
        return None


def load_rows(data_path: Path) -> List[Dict[str, Any]]:
    suf = data_path.suffix.lower()
    if suf == ".json":
        obj = json.loads(data_path.read_text(encoding="utf-8-sig"))
        if isinstance(obj, list):
            return [dict(r) for r in obj]
        if isinstance(obj, dict) and isinstance(obj.get("rows"), list):
            return [dict(r) for r in obj["rows"]]
        raise ValueError(f"JSON data file must be a list of objects or have a 'rows' list: {data_path}")
    delim = "\t" if suf == ".tsv" else ","
    with data_path.open("r", encoding="utf-8-sig", newline="") as f:
        return [dict(r) for r in csv.DictReader(f, delimiter=delim)]


def main() -> int:
    parser = argparse.ArgumentParser(description="Render a data-bound 300 DPI scientific chart from CSV/TSV/JSON.")
    parser.add_argument("--data", required=True, help="Path to structured .csv/.tsv/.json data file")
    parser.add_argument("--chart-type", required=True, choices=["bar", "grouped_bar", "line", "scatter"])
    parser.add_argument("--x-col", required=True, help="Column name for X axis / category")
    parser.add_argument("--y-col", required=True, help="Column name for Y numeric metric")
    parser.add_argument("--yerr-col", default="", help="Optional explicit error-bar column name")
    parser.add_argument("--group-col", default="", help="Optional series/group column for grouped_bar/line/scatter")
    parser.add_argument("--title", required=True, help="Chart title")
    parser.add_argument("--xlabel", default="", help="X-axis label with units")
    parser.add_argument("--ylabel", default="", help="Y-axis label with units")
    parser.add_argument("--template", default="", help="Optional target .pptx template to inherit theme colors")
    parser.add_argument("--dpi", type=int, default=300)
    parser.add_argument("--out-png", required=True, help="Output chart PNG path")
    parser.add_argument("--out-provenance", required=True, help="Output chart_provenance.json path")
    args = parser.parse_args()

    import matplotlib  # type: ignore

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt  # type: ignore
    import numpy as np  # type: ignore

    data_path = Path(args.data)
    if not data_path.exists():
        raise FileNotFoundError(f"Data file not found: {data_path}")
    rows = load_rows(data_path)
    if not rows:
        raise ValueError(f"Data file has 0 rows: {data_path}")

    palette = extract_template_palette(Path(args.template) if args.template else None)
    text_blob = f"{args.title} {args.xlabel} {args.ylabel} {json.dumps(rows[:10], ensure_ascii=False)}"
    font_fam = pick_mpl_font(text_blob)
    plt.rcParams["font.sans-serif"] = [font_fam, "DejaVu Sans", "Arial"]
    plt.rcParams["axes.unicode_minus"] = False

    fig, ax = plt.subplots(figsize=(7.2, 4.4), dpi=args.dpi, constrained_layout=True)
    plotted_records: List[Dict[str, Any]] = []

    if args.chart_type == "bar":
        grouped_vals: Dict[str, List[float]] = defaultdict(list)
        explicit_err: Dict[str, List[float]] = defaultdict(list)
        order: List[str] = []
        for r in rows:
            xv = str(r.get(args.x_col, "")).strip()
            yv = to_float(r.get(args.y_col))
            if not xv or yv is None:
                continue
            if xv not in grouped_vals:
                order.append(xv)
            grouped_vals[xv].append(yv)
            if args.yerr_col:
                ev = to_float(r.get(args.yerr_col))
                if ev is not None:
                    explicit_err[xv].append(ev)
        if not order:
            raise ValueError(f"No valid numeric rows found for columns ({args.x_col}, {args.y_col}).")

        means = [float(np.mean(grouped_vals[k])) for k in order]
        errs = [
            float(np.mean(explicit_err[k])) if explicit_err[k] else (float(np.std(grouped_vals[k], ddof=1)) if len(grouped_vals[k]) > 1 else 0.0)
            for k in order
        ]
        xs = np.arange(len(order))
        colors = [palette[i % len(palette)] for i in range(len(order))]
        bars = ax.bar(xs, means, yerr=errs if any(e > 0 for e in errs) else None, capsize=4, color=colors, edgecolor="#0F172A", linewidth=0.8, width=0.58)
        ax.set_xticks(xs)
        rot = 25 if (len(order) >= 5 or max((len(x) for x in order), default=0) > 14) else 0
        ax.set_xticklabels(order, fontsize=10.0, rotation=rot, ha="right" if rot else "center")
        ymin = min(m - e for m, e in zip(means, errs)) if means else 0.0
        ymax = max(m + e for m, e in zip(means, errs)) if means else 1.0
        span = max(abs(ymax - min(0.0, ymin)), 1e-6)
        lo_y = (ymin - span * 0.16) if ymin < 0 else 0.0
        hi_y = (ymax + span * 0.18) if ymax > 0 else (0.0 if ymin < 0 else 1.0)
        ax.set_ylim(lo_y, hi_y)
        if ymin < 0:
            ax.axhline(0.0, color="#334155", linewidth=0.9)
        for rect, m, e, k in zip(bars, means, errs, order):
            lbl_y = (m + e + span * 0.025) if m >= 0 else (m - e - span * 0.025)
            va = "bottom" if m >= 0 else "top"
            ax.text(rect.get_x() + rect.get_width() / 2.0, lbl_y, f"{m:.2f}".rstrip("0").rstrip("."), ha="center", va=va, fontsize=9.5, fontweight="bold")
            plotted_records.append({"x": k, "mean": round(m, 4), "sd_or_err": round(e, 4), "n": len(grouped_vals[k])})

    elif args.chart_type == "grouped_bar":
        if not args.group_col:
            raise ValueError("--group-col is required for grouped_bar")
        cats: List[str] = []
        grps: List[str] = []
        buckets: Dict[Tuple[str, str], List[float]] = defaultdict(list)
        for r in rows:
            c, g, yv = str(r.get(args.x_col, "")).strip(), str(r.get(args.group_col, "")).strip(), to_float(r.get(args.y_col))
            if not c or not g or yv is None:
                continue
            if c not in cats:
                cats.append(c)
            if g not in grps:
                grps.append(g)
            buckets[(c, g)].append(yv)
        if not cats or not grps:
            raise ValueError(f"No valid numeric rows found for grouped_bar ({args.x_col}, {args.group_col}, {args.y_col}).")
        xs = np.arange(len(cats))
        bw = 0.78 / max(1, len(grps))
        ymin, ymax = 0.0, 0.0
        for gi, g in enumerate(grps):
            ms = [float(np.mean(buckets[(c, g)])) if buckets[(c, g)] else 0.0 for c in cats]
            es = [float(np.std(buckets[(c, g)], ddof=1)) if len(buckets[(c, g)]) > 1 else 0.0 for c in cats]
            offs = xs + (gi - (len(grps) - 1) / 2.0) * bw
            ax.bar(offs, ms, width=bw * 0.92, yerr=es if any(e > 0 for e in es) else None, capsize=3, label=g, color=palette[gi % len(palette)], edgecolor="#0F172A", linewidth=0.6)
            for c, m, e in zip(cats, ms, es):
                ymin = min(ymin, m - e)
                ymax = max(ymax, m + e)
                plotted_records.append({"x": c, "group": g, "mean": round(m, 4), "sd": round(e, 4), "n": len(buckets[(c, g)])})
        ax.set_xticks(xs)
        rot = 25 if (len(cats) >= 5 or max((len(x) for x in cats), default=0) > 14) else 0
        ax.set_xticklabels(cats, fontsize=10.0, rotation=rot, ha="right" if rot else "center")
        span = max(abs(ymax - ymin), 1e-6)
        ax.set_ylim((ymin - span * 0.16) if ymin < 0 else 0.0, (ymax + span * 0.22) if ymax > 0 else 1.0)
        if ymin < 0:
            ax.axhline(0.0, color="#334155", linewidth=0.9)
        ax.legend(frameon=False, fontsize=9.5, ncol=min(4, len(grps)), loc="upper right")

    else:  # line or scatter (supports both numeric and categorical X labels!)
        raw_pts: List[Tuple[str, str, Optional[float], float]] = []
        for r in rows:
            g = str(r.get(args.group_col, "")).strip() if args.group_col else args.y_col
            raw_x = str(r.get(args.x_col, "")).strip()
            fx = to_float(raw_x)
            fy = to_float(r.get(args.y_col))
            if not raw_x or fy is None:
                continue
            raw_pts.append((g, raw_x, fx, fy))
        if not raw_pts:
            raise ValueError(f"No valid rows found for {args.chart_type} ({args.x_col}, {args.y_col}).")
        all_x_numeric = all(p[2] is not None for p in raw_pts)
        if all_x_numeric:
            series_map: Dict[str, List[Tuple[float, float]]] = defaultdict(list)
            for g, _, fx, fy in raw_pts:
                assert fx is not None
                series_map[g].append((fx, fy))
            for si, (g, pts) in enumerate(series_map.items()):
                pts_sorted = sorted(pts, key=lambda t: t[0]) if args.chart_type == "line" else pts
                xs_v = [p[0] for p in pts_sorted]
                ys_v = [p[1] for p in pts_sorted]
                col = palette[si % len(palette)]
                if args.chart_type == "line":
                    ax.plot(xs_v, ys_v, marker="o", linewidth=2.0, markersize=5.5, color=col, label=g)
                else:
                    ax.scatter(xs_v, ys_v, s=42, color=col, alpha=0.88, edgecolors="#0F172A", linewidths=0.5, label=g)
                plotted_records.append({"series": g, "point_count": len(pts_sorted), "x_range": [min(xs_v), max(xs_v)], "y_range": [min(ys_v), max(ys_v)]})
        else:
            x_cats: List[str] = []
            cat_series: Dict[str, List[Tuple[int, float]]] = defaultdict(list)
            for g, rx, _, fy in raw_pts:
                if rx not in x_cats:
                    x_cats.append(rx)
                cat_series[g].append((x_cats.index(rx), fy))
            for si, (g, pts) in enumerate(cat_series.items()):
                xs_v = [p[0] for p in pts]
                ys_v = [p[1] for p in pts]
                col = palette[si % len(palette)]
                if args.chart_type == "line":
                    ax.plot(xs_v, ys_v, marker="o", linewidth=2.0, markersize=5.5, color=col, label=g)
                else:
                    ax.scatter(xs_v, ys_v, s=42, color=col, alpha=0.88, edgecolors="#0F172A", linewidths=0.5, label=g)
                plotted_records.append({"series": g, "point_count": len(pts), "x_categories": x_cats, "y_range": [min(ys_v), max(ys_v)]})
            ax.set_xticks(range(len(x_cats)))
            rot = 25 if (len(x_cats) >= 6 or max((len(x) for x in x_cats), default=0) > 12) else 0
            ax.set_xticklabels(x_cats, fontsize=10.0, rotation=rot, ha="right" if rot else "center")
            series_map = cat_series  # type: ignore
        if len(series_map) > 1:
            ax.legend(frameon=False, fontsize=9.5)

    ax.set_title(args.title, fontsize=12.5, fontweight="bold", pad=10, color="#0F172A")
    ax.set_xlabel(args.xlabel or args.x_col, fontsize=11.0, color="#1E293B")
    ax.set_ylabel(args.ylabel or args.y_col, fontsize=11.0, color="#1E293B")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")

    out_png = Path(args.out_png)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out_png), dpi=args.dpi)
    plt.close(fig)

    prov = {
        "schema_version": "1.0.0",
        "chart_type": args.chart_type,
        "evidence_type": "data_bound_redraw",
        "source_data_file": str(data_path),
        "source_data_sha256": sha256_file(data_path),
        "source_row_count": len(rows),
        "x_col": args.x_col,
        "y_col": args.y_col,
        "group_col": args.group_col or None,
        "template_palette_used": bool(args.template and Path(args.template).exists()),
        "output_png": str(out_png),
        "output_png_sha256": sha256_file(out_png),
        "dpi": args.dpi,
        "plotted_records": plotted_records,
    }
    out_prov = Path(args.out_provenance)
    out_prov.parent.mkdir(parents=True, exist_ok=True)
    out_prov.write_text(json.dumps(prov, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"status": "ok", "png": str(out_png), "rows": len(rows), "records": len(plotted_records)}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
