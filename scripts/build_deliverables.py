#!/usr/bin/env python3
"""V3 Step 2 — Compile data.json (+ optional ai_insights.json) into mode-specific final deliverables.

Mode-specific final deliverable matrix (`DELIVERABLE_MATRIX`) — ZERO .html / .md / .pdf anywhere:
  - `compare`    : Word (.docx) + data.json (RETIRE .html / .xlsx / .md / .pdf)
  - `compliance` : Word (.docx) + data.json (RETIRE .html / .xlsx / .md / .pdf)
  - `standard`   : Word (.docx) + Excel (.xlsx) + data.json (RETIRE .html / .md / .pdf)

Chart HTML/SVG is rendered strictly in memory solely to rasterize 2x Retina PNG figures
into the Word deliverable so ZERO `.html` files ever land on disk.
`--pdf` is retained as a harmless CLI compatibility no-op.
Automatically executes `verify_gate.py` at completion.
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import pathlib
import re
import sys
from typing import Any, Dict, List, Mapping, Optional

from common import json_dumps, print_json
from deliver_qual_scenarios import (
    build_scenario_docx,
    build_standard_qual_docx,
    render_compare_cockpit_html,
    render_compliance_cockpit_html,
)
from deliver_qual_wall import render_qual_wall_html
from deliver_qual_workbook import build_qual_workbook
from qual_expiry_model import build_qual_expiry_model
from qual_scenarios import get_scenario_meta, resolve_scenario_mode
from v2_visual_kit import sanitize_scope_copy
from verify_gate import verify_directory


DELIVERABLE_MATRIX: Dict[str, Dict[str, bool]] = {
    "compare": {"emit_html": False, "emit_docx": True, "emit_xlsx": False, "emit_md": False, "emit_pdf": False},
    "compliance": {"emit_html": False, "emit_docx": True, "emit_xlsx": False, "emit_md": False, "emit_pdf": False},
    "standard": {"emit_html": False, "emit_docx": True, "emit_xlsx": True, "emit_md": False, "emit_pdf": False},
}


def get_deliverable_spec(mode: str) -> Dict[str, bool]:
    key = str(mode or "standard").strip().lower()
    return dict(DELIVERABLE_MATRIX.get(key, DELIVERABLE_MATRIX["standard"]))


def _safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "").strip()).strip("_")
    return (cleaned or "企业分析")[:40]


def _purge_stale_outputs(out_dir: pathlib.Path, keep_paths: set[pathlib.Path]) -> None:
    resolved_keep = {p.resolve() for p in keep_paths}
    for legacy_name in ("report.html", "report.md"):
        leg = out_dir / legacy_name
        if leg.is_file():
            leg.unlink()
    for ext in ("*.html", "*.md", "*.pdf", "*.pptx", "*.xlsx", "*.docx"):
        for f in out_dir.glob(ext):
            if f.is_file() and f.resolve() not in resolved_keep:
                f.unlink()


def _merge_ai_insights(payload: Dict[str, Any], insights: Mapping[str, Any]) -> Dict[str, Any]:
    out = copy.deepcopy(payload)
    if isinstance(insights, Mapping) and isinstance(insights.get("data_insights"), list) and insights.get("data_insights"):
        out["data_insights"] = list(insights["data_insights"])
        out["data_insights_source"] = "ai_override"
    ds = out.setdefault("data_source", {})
    exec_hl = insights.get("executive_highlights")
    if isinstance(exec_hl, list) and exec_hl:
        out["executive_highlights"] = [dict(c) for c in exec_hl if isinstance(c, Mapping) and c.get("body")][:4]
    if isinstance(insights.get("executive_summary"), list) and insights["executive_summary"]:
        out["executive_summary"] = [str(x) for x in insights["executive_summary"] if str(x).strip()]
    if isinstance(insights.get("insights"), list) and insights["insights"]:
        out["insights"] = [dict(x) for x in insights["insights"] if isinstance(x, Mapping)]
    if insights.get("summary"):
        out["summary"] = str(insights["summary"])
    ds["ai_insights_applied"] = True
    ds["ai_insights_at"] = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    return out


def _scrub_user_copy(obj: Any, *, key: str = "") -> Any:
    if key in (
        "mcp_server", "mcp_servers", "server", "server_name", "server_dir",
        "tool", "tools", "analysis_mode", "keywordType", "schema_version",
        "report_type", "domain", "kind", "path", "url", "scenario_mode",
        "product_id", "certId", "punishId",
    ):
        return obj
    if key == "products" and isinstance(obj, list):
        return [_scrub_user_copy(x) for x in obj]
    if isinstance(obj, str):
        return sanitize_scope_copy(obj)
    if isinstance(obj, list):
        return [_scrub_user_copy(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _scrub_user_copy(v, key=str(k)) for k, v in obj.items()}
    return obj


def _clean_v3_bundle(payload: Mapping[str, Any]) -> Dict[str, Any]:
    out = _scrub_user_copy(copy.deepcopy(dict(payload)))
    out["schema_version"] = "v3"
    ds = out.setdefault("data_source", {})
    ds.pop("semantic_review", None)
    scen_mode = resolve_scenario_mode(out)
    ds["scenario_mode"] = scen_mode
    core = out.setdefault("core_analysis", {})
    core["scenario_mode"] = scen_mode
    if scen_mode == "standard" and "qual_expiry" not in core:
        core["qual_expiry"] = build_qual_expiry_model(out, dry_run=bool(ds.get("dry_run")))
    for k in ("abstract", "summary"):
        if out.get(k):
            out[k] = sanitize_scope_copy(out[k])
    if isinstance(out.get("executive_summary"), list):
        out["executive_summary"] = [sanitize_scope_copy(x) for x in out["executive_summary"]]
    if isinstance(out.get("caliber"), dict) and out["caliber"].get("limit"):
        out["caliber"]["limit"] = sanitize_scope_copy(out["caliber"]["limit"])
    return out


def compile_deliverables(
    payload: Mapping[str, Any],
    output_dir: pathlib.Path,
    *,
    ai_insights: Optional[Mapping[str, Any]] = None,
    emit_pdf: bool = False,
) -> Dict[str, Any]:
    _ = emit_pdf  # Retained as harmless CLI compatibility no-op under V3 (standalone .pdf retired)
    _ndg_dir = str(pathlib.Path(__file__).resolve().parent)
    if _ndg_dir not in sys.path:
        sys.path.insert(0, _ndg_dir)
    from no_data_guard import abort_if_no_data as _abort_if_no_data
    _abort_if_no_data(payload, domain_slug="qualification-skill", domain_label="企业资质证照与合规")

    out_dir = pathlib.Path(output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    _purge_stale_outputs(out_dir, set())

    bundle = _clean_v3_bundle(payload)
    if isinstance(ai_insights, Mapping) and ai_insights:
        bundle = _merge_ai_insights(bundle, ai_insights)

    from report_evidence import enrich_report
    enrich_report(bundle, "qualification")

    from qual_report_language import present_qualification_report
    bundle = present_qualification_report(bundle)

    if bundle.get("data_insights_source") != "ai_override":
        from data_insights_engine import build_data_insights as _build_di
        bundle["data_insights"] = _build_di(bundle)

    bundle = present_qualification_report(bundle)

    scen_mode = resolve_scenario_mode(bundle)
    spec = get_deliverable_spec(scen_mode)
    meta = get_scenario_meta(scen_mode)
    subj = bundle.get("subject") or {}
    safe_name = _safe_filename(
        str(subj.get("enterprise") or subj.get("keywords") or subj.get("matchKeyword") or subj.get("match_raw") or "企业分析")
    )

    docx_path = out_dir / f"{meta['docx_prefix']}_{safe_name}.docx"
    xlsx_path = out_dir / f"{meta['xlsx_prefix']}_{safe_name}.xlsx"
    data_path = out_dir / "data.json"

    if scen_mode == "compliance":
        # Render chart HTML strictly in memory solely to rasterize high-DPI PNG charts into Word
        in_memory_html = render_compliance_cockpit_html(bundle)
        build_scenario_docx(bundle, docx_path, cockpit_html=in_memory_html)
    elif scen_mode == "compare":
        in_memory_html = render_compare_cockpit_html(bundle)
        build_scenario_docx(bundle, docx_path, cockpit_html=in_memory_html)
    else:  # standard
        in_memory_html = render_qual_wall_html(bundle)
        build_standard_qual_docx(bundle, docx_path, cockpit_html=in_memory_html)
        if spec["emit_xlsx"]:
            build_qual_workbook(bundle, xlsx_path)

    from report_layout_flow import apply_institutional_docx_flow as _apply_docx_flow
    _apply_docx_flow(docx_path, bundle)

    deliverables: List[Dict[str, str]] = []
    keep_paths: set[pathlib.Path] = set()
    if spec["emit_docx"]:
        deliverables.append({"kind": "docx", "title": f"{meta['docx_prefix']}（Word可编辑专报）", "path": str(docx_path)})
        keep_paths.add(docx_path)
    if spec["emit_xlsx"]:
        deliverables.append({"kind": "xlsx", "title": f"{meta['xlsx_prefix']}（Excel台账）", "path": str(xlsx_path)})
        keep_paths.add(xlsx_path)
    deliverables.append({"kind": "data_json", "title": "结构化分析数据包", "path": str(data_path)})

    # Final purge guarantee: zero retired or stale files remain in out_dir
    _purge_stale_outputs(out_dir, keep_paths)

    bundle["deliverables"] = deliverables
    data_path.write_text(json_dumps(bundle, pretty=True), encoding="utf-8")

    from workbook_metric_sheet import add_workbook_metrics
    add_workbook_metrics(deliverables, bundle, sanitize_scope_copy=sanitize_scope_copy)

    from workbook_style import style_deliverables
    style_deliverables(deliverables, bundle)

    gate = verify_directory(out_dir)
    return {
        "ok": gate["ok"],
        "scenario_mode": scen_mode,
        "output_dir": str(out_dir),
        "ai_insights_applied": bool((bundle.get("data_source") or {}).get("ai_insights_applied")),
        "deliverables": deliverables,
        "verify_gate": gate,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="V3 Step 2: Compile data.json (+ optional ai_insights.json) into mode-specific final deliverables.")
    parser.add_argument("--input", required=True, help="Input data.json path")
    parser.add_argument("--insights", help="Optional ai_insights.json from host AI agent")
    parser.add_argument("--output-dir", required=True, help="Output directory")
    parser.add_argument("--pdf", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()

    payload = json.loads(pathlib.Path(args.input).expanduser().resolve().read_text(encoding="utf-8"))
    ai_ins = json.loads(pathlib.Path(args.insights).expanduser().resolve().read_text(encoding="utf-8")) if args.insights else None
    res = compile_deliverables(payload, pathlib.Path(args.output_dir), ai_insights=ai_ins, emit_pdf=args.pdf)
    print_json(res)
    if not res["ok"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
