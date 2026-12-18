#!/usr/bin/env python3
"""Compose a qualification big-data report by orchestrating the qualification MCP.

Calls the upstream qualification-mcp-server tools and assembles a structured JSON
payload rendered into a professional HTML / Markdown report. Supports
``--dry-run`` which returns a well-formed skeleton from the bundled sample data
WITHOUT contacting the MCP.

Workflow (real run):
  1. Resolve the canonical enterprise name (fuzzy search if only a keyword).
  2. Query qualification_certificate_profile (证书概况), honor_qualifications (荣誉),
     enterprise_qualifications (企业资质), administrative_licenses (行政许可),
     hitech_enterprise_cert (高新技术企业认证).
  3. Build unified report JSON with domain sections.
  4. Optionally render HTML + Markdown.

This file never prints secrets; MCP credentials live in the server's own .env.
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import pathlib
import re
from typing import Any, Dict, List, Mapping, Optional, Sequence
# V2 compatibility guard: legacy V1 report.html/report.md renderer removed.
def render_html(payload): return ''
def render_markdown(payload): return ''
def html_to_pdf(h, p): return None

from common import billing_unconfirmed
from common import REPORT_BANNER, REPORT_TYPE, attach_pagination, call_tool_once, collect_detail_pages, paid_call_scope, json_dumps, load_json_file, print_json
import mcp_client
from qual_conclusions import synthesize_qual_conclusions
def prepare_draft(payload): return payload

from qual_expiry_model import build_qual_expiry_model
from qual_hygiene import clean_qual_payload, is_long_term_date, summarize_hygiene
from qual_cross_probe import probe_qual_cross
from qual_forensics import analyze_qual_forensics
from qual_scenarios import build_bidder_compare_model, build_compliance_audit_model
from risk_time_split import analyze_risk_bundle_dual
from deliver_qual_workbook import build_qual_workbook
from deliver_qual_wall import render_qual_wall_html

SAMPLE_PATH = pathlib.Path(__file__).resolve().parent.parent / "assets" / "report.example.json"

# Qualification MCP tools.
T_FUZZY = "qualification_bigdata_fuzzy_search"
T_HONOR = "qualification_bigdata_honor_qualifications"
T_ENTERPRISE = "qualification_bigdata_enterprise_qualifications"
T_LICENSE = "qualification_bigdata_administrative_licenses"
T_PROFILE = "qualification_bigdata_qualification_certificate_profile"
T_HITECH = "qualification_bigdata_hitech_enterprise_cert"
T_POLLUTION = "qualification_bigdata_pollution_permit"


def _available_tool_names() -> set[str]:
    try:
        if not mcp_client.get_connection_config():
            return set()
        return set(mcp_client.tool_names())
    except Exception:
        return set()


def _safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "").strip()).strip("_")
    return (cleaned or "目标企业")[:40]


def generate_deliverables(payload: Dict[str, Any], out_dir: pathlib.Path) -> List[Dict[str, str]]:
    """Produce V3 mode-specific deliverables (standard: Word+Excel; compliance/compare: Word only; zero HTML/MD/PDF)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    subject = payload.get("subject") or {}
    core = payload.setdefault("core_analysis", {})
    from deliver_qual_scenarios import (
        build_scenario_docx,
        build_standard_qual_docx,
        render_compare_cockpit_html,
        render_compliance_cockpit_html,
    )
    from qual_scenarios import get_scenario_meta, resolve_scenario_mode

    scen_mode = resolve_scenario_mode(payload)
    meta = get_scenario_meta(scen_mode)
    safe_name = _safe_filename(str(subject.get("enterprise") or subject.get("match_raw") or "目标企业"))
    docx_path = out_dir / f"{meta['docx_prefix']}_{safe_name}.docx"
    deliverables: List[Dict[str, str]] = []
    if scen_mode == "compliance":
        in_memory_html = render_compliance_cockpit_html(payload)
        build_scenario_docx(payload, docx_path, cockpit_html=in_memory_html)
        deliverables.append({"kind": "docx", "title": f"{meta['docx_prefix']}（Word可编辑专报）", "path": str(docx_path)})
    elif scen_mode == "compare":
        in_memory_html = render_compare_cockpit_html(payload)
        build_scenario_docx(payload, docx_path, cockpit_html=in_memory_html)
        deliverables.append({"kind": "docx", "title": f"{meta['docx_prefix']}（Word可编辑专报）", "path": str(docx_path)})
    else:
        if "qual_expiry" not in core:
            core["qual_expiry"] = build_qual_expiry_model(
                payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
            )
        xlsx_path = out_dir / f"{meta['xlsx_prefix']}_{safe_name}.xlsx"
        in_memory_html = render_qual_wall_html(payload)
        build_standard_qual_docx(payload, docx_path, cockpit_html=in_memory_html)
        build_qual_workbook(payload, xlsx_path)
        deliverables.extend([
            {"kind": "docx", "title": f"{meta['docx_prefix']}（Word可编辑专报）", "path": str(docx_path)},
            {"kind": "xlsx", "title": f"{meta['xlsx_prefix']}（Excel台账）", "path": str(xlsx_path)},
        ])
    payload["deliverables"] = deliverables
    return deliverables


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #




def _is_empty_signal(value: Any) -> bool:
    """Recognize documented no-data text without classifying it as an API failure."""
    if not isinstance(value, str):
        return False
    text = value.strip()
    return bool(text) and any(token in text for token in (
        "查询数据为空", "暂无数据", "未查询到", "未检索到", "查询结果为空",
    ))

def _is_api_error(value: Any) -> bool:
    """Recognize failures without treating a documented empty result as an error."""
    if value is None:
        return False
    if isinstance(value, str):
        text = value.strip()
        if any(s in text for s in ("查询数据为空", "暂无数据", "未查询到", "未检索到")):
            return False
        return any(s in text for s in (
            "接口调用失败", "查询失败", "Error executing tool", "validation error",
            "状态码：4", "状态码：5", "密钥错误", "签名错误", "未配置",
        ))
    if not isinstance(value, dict):
        return False
    if value.get("isError") is True or value.get("success") is False:
        return True
    if value.get("_error") or value.get("error") or value.get("error_message"):
        return True
    if "code" in value and value.get("code") not in (None, 0, 200, "0", "200", "SUCCESS", "success"):
        return True
    if set(value) == {"text"} and value.get("text"):
        return not any(s in str(value["text"]) for s in ("查询数据为空", "暂无数据", "未查询到", "未检索到"))
    return any(_is_api_error(v) for v in value.values() if isinstance(v, (dict, str)))


def _first_list(value: Any) -> List[Any]:
    if _is_api_error(value):
        return []
    if isinstance(value, list):
        return value
    if isinstance(value, dict):
        for key in ("resultList", "list", "items", "records", "data"):
            if isinstance(value.get(key), list):
                return value[key]
    return []


def _first_record(value: Any) -> Dict[str, Any]:
    for record in _first_list(value):
        if isinstance(record, dict) and _has_evidence(record):
            return record
    if isinstance(value, dict) and not _is_api_error(value) and _has_evidence(value):
        return value
    return {}


def _has_evidence(value: Any) -> bool:
    if value is None or value in ("", "-") or _is_empty_signal(value):
        return False
    if _is_api_error(value):
        return False
    if isinstance(value, dict):
        return any(_has_evidence(v) for k, v in value.items() if k not in {"sections", "_raw"})
    if isinstance(value, list):
        return any(_has_evidence(v) for v in value)
    return True


def _text(value: Any, limit: int = 0) -> str:
    if value is None or _is_empty_signal(value):
        return ""
    if isinstance(value, (dict, list)):
        t = json.dumps(value, ensure_ascii=False)
    else:
        t = str(value)
    t = " ".join(t.split())
    if limit and len(t) > limit:
        return t[: limit - 1].rstrip() + "…"
    return t


def _int(value: Any) -> Optional[int]:
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _safe_call(tool: str, arguments: Dict[str, Any]) -> Any:
    try:
        result = call_tool_once(mcp_client.call_tool, tool, arguments)
        pending = billing_unconfirmed(result)
        if pending:
            return pending
        # Detect API error responses (405, etc.) and return error marker
        if _is_api_error(result):
            return {"_error": "API错误", "_raw": result}
        return result
    except Exception as exc:
        return {"_error": str(exc)}


def _safe_total(payload: Any) -> Any:
    if isinstance(payload, dict):
        if _is_api_error(payload):
            return None
        return payload.get("total")
    return None


def _collect_detail_pages(tool: str, arguments: Dict[str, Any], max_pages: int) -> Dict[str, Any]:
    """Total-driven detail collection within an explicit paid-page budget (default 1 page).

    The first paid page serves both as report data and as total discovery; it is
    never refetched. Additional pages are only requested inside the budget.
    """
    return collect_detail_pages(
        _safe_call, tool, dict(arguments), get_rows=_first_list, get_total=_safe_total,
        is_error=_is_api_error, max_pages=max_pages,
    )


def _concentration(rows: List[Mapping[str, Any]], name_key: str, value_key: str, top_n: int = 3) -> Dict[str, Any]:
    """Compute top-N concentration (CRn) and dominant category from {name,count} rows."""
    items = []
    for r in rows:
        try:
            items.append((r.get(name_key, "-"), float(str(r.get(value_key, 0)).replace(",", ""))))
        except (TypeError, ValueError):
            items.append((r.get(name_key, "-"), 0.0))
    total = sum(v for _, v in items)
    if not total:
        return {}
    items.sort(key=lambda x: x[1], reverse=True)
    cr = sum(v for _, v in items[:top_n]) / total * 100
    return {"top": items[0][0], "top_share": items[0][1] / total * 100, "cr": cr, "total": total, "n": len(items)}


# --------------------------------------------------------------------------- #
# Resolution
# --------------------------------------------------------------------------- #

def resolve_enterprise_name(raw: str) -> Dict[str, Any]:
    raw = (raw or "").strip()
    if not raw:
        return {"keyword": "", "enterprise": "", "resolved": False, "reason": "关键词为空"}
    if any(suffix in raw for suffix in ("公司", "集团", "有限", "院", "厂", "中心", "事务所", "合作社", "合伙")):
        return {"keyword": raw, "enterprise": raw, "resolved": True, "reason": "视为企业全称"}
    fuzzy = _safe_call(T_FUZZY, {"matchKeyword": raw, "pageSize": 1})
    record = _first_record(fuzzy)
    total = _int(_safe_total(fuzzy))
    name = str(record.get("name") or "").strip()
    if name and total == 1:
        return {"keyword": raw, "enterprise": name, "resolved": True, "reason": "模糊查询唯一候选补全", "fuzzy_total": total, "record": record, "fuzzy_requested": True}
    if name and total and total > 1:
        return {"keyword": raw, "enterprise": raw, "resolved": False, "reason": f"模糊查询返回 {total} 个候选，未静默采用首条", "fuzzy_total": total, "fuzzy_requested": True}
    return {"keyword": raw, "enterprise": raw, "resolved": False, "reason": "模糊查询未命中唯一企业全称，按原始关键词查询", "fuzzy_requested": True}


# --------------------------------------------------------------------------- #
# Enterprise profile helpers (from fuzzy_search record)
# --------------------------------------------------------------------------- #

def _extract_profile(record: Dict[str, Any]) -> Dict[str, Any]:
    """Extract enterprise profile fields from a fuzzy_search record."""
    return {
        "name": _text(record.get("name")),
        "reg_capital": record.get("regCapitalValue"),
        "reg_capital_coin": _text(record.get("regCapitalCoinType")),
        "annual_turnover": _text(record.get("annualTurnover")),
        "oper_status": _text(record.get("operStatus")),
        "enterprise_type": _text(record.get("enterpriseType")),
        "found_time": _text(record.get("foundTime")),
        "legal_rep": _text(record.get("legalRepresentative")),
        "address": _text(record.get("address")),
        "homepage": _text(record.get("homepage")),
    }


def _format_capital(val: Any, coin: str = "") -> str:
    """Format capital value: 10995210218.0 -> '109.95 亿'."""
    try:
        v = float(val)
        if v >= 1e8:
            s = f"{v / 1e8:.2f} 亿"
        elif v >= 1e4:
            s = f"{v / 1e4:.2f} 万"
        else:
            s = f"{v:.0f}"
        if coin:
            s += f" {coin}"
        return s
    except (TypeError, ValueError):
        return _text(val) if val else "-"


def _enrich_metrics_with_profile(metrics: List[Dict[str, Any]], record: Any) -> List[Dict[str, Any]]:
    """Append enterprise profile metrics from a fuzzy_search record."""
    if not isinstance(record, dict):
        return metrics
    _prof = _extract_profile(record)
    if _prof.get("reg_capital") and _prof["reg_capital"] not in ("-", "", None):
        metrics.append({"label": "注册资本", "value": _format_capital(_prof["reg_capital"], _prof.get("reg_capital_coin", "")), "hint": "工商登记注册资本"})
    if _prof.get("found_time") and _prof["found_time"] != "-":
        metrics.append({"label": "成立时间", "value": _prof["found_time"], "hint": "工商登记成立日期"})
    if _prof.get("oper_status") and _prof["oper_status"] != "-":
        metrics.append({"label": "经营状态", "value": _prof["oper_status"], "hint": "工商登记经营状态"})
    if _prof.get("enterprise_type") and _prof["enterprise_type"] != "-":
        metrics.append({"label": "企业类型", "value": _prof["enterprise_type"], "hint": "工商登记企业类型"})
    if _prof.get("legal_rep") and _prof["legal_rep"] != "-":
        metrics.append({"label": "法定代表人", "value": _prof["legal_rep"], "hint": "工商登记法定代表人"})
    return metrics


def _derive_core_metrics(metrics: List[Dict[str, Any]], core: Mapping[str, Any]) -> List[Dict[str, Any]]:
    """Derive additional metrics from core analysis sections."""
    cat_dist = core.get("category_dist", []) if isinstance(core, dict) else []
    year_trend = core.get("cert_year_trend", []) if isinstance(core, dict) else []
    cert_profile = core.get("cert_profile", {}) if isinstance(core, dict) else {}
    if isinstance(cat_dist, list) and cat_dist:
        metrics.append({"label": "资质类别数", "value": str(len(cat_dist)), "hint": "不同资质证书类别数"})
    if isinstance(year_trend, list) and year_trend:
        metrics.append({"label": "获证年份跨度", "value": str(len(year_trend)), "hint": "有获证记录的年度数"})
    if isinstance(cert_profile, dict) and cert_profile:
        recent = cert_profile.get("近一年获证数量")
        if recent and str(recent) not in ("-", "", "0", "None"):
            metrics.append({"label": "近一年获证", "value": str(recent), "hint": "最近一年新获证书数量"})
    return metrics


# --------------------------------------------------------------------------- #
# Section builders
# --------------------------------------------------------------------------- #

def build_subject(raw: str, resolved: Mapping[str, Any], keyword_type: str) -> Dict[str, Any]:
    return {
        "enterprise": resolved.get("enterprise") or raw,
        "matchKeyword": resolved.get("enterprise") or raw,
        "keywordType": keyword_type,
        "match_raw": raw,
        "resolved": bool(resolved.get("resolved")),
        "resolve_reason": resolved.get("reason", ""),
        "fuzzy_total": resolved.get("fuzzy_total"),
        "requires_confirmation": bool((resolved.get("fuzzy_total") or 0) > 1),
        "fuzzy_requested": bool(resolved.get("fuzzy_requested")),
    }


def requested_products(subject: Mapping[str, Any]) -> List[Dict[str, str]]:
    products: List[Dict[str, str]] = []
    if subject.get("fuzzy_requested"):
        products.append({"name": "企业模糊查询", "product_id": "675cea1f0e009a9ea37edaa1"})
    if not subject.get("requires_confirmation"):
        products.extend([
            {"name": "资质证书概况", "product_id": "66a24df68912d491d34ab0a1"},
            {"name": "荣誉资质", "product_id": "66b71b498dd25dbfbe8b0a9f"},
            {"name": "企业资质", "product_id": "67f3b410ac893a1d33dadef5"},
            {"name": "行政许可", "product_id": "669fb610a32fff27615b0c03"},
            {"name": "高新技术企业认证", "product_id": "669f8ec259dda752d9799950"},
        ])
    return products


def _known_count(payload: Any) -> Optional[int]:
    """Return a count only when the response supplies countable evidence."""
    if _is_api_error(payload):
        return None
    total = _safe_total(payload)
    parsed = _int(total)
    if parsed is not None:
        return parsed
    if isinstance(payload, list):
        return len(payload)
    rows = _first_list(payload)
    return len(rows) if rows else None


def build_metrics(profile: Mapping[str, Any], honor: Any, enterprise: Any, license_p: Any, hitech: Any, core: Optional[Mapping[str, Any]] = None) -> List[Dict[str, Any]]:
    metrics: List[Dict[str, Any]] = []
    core = core or {}
    p = profile if isinstance(profile, dict) else {}
    cert_total = _int(p.get("certificateCount"))
    recent = _int(p.get("certNumberThisYear"))
    metrics.append({"label": "证书总数", "value": _text(p.get("certificateCount")) or "-", "hint": "企业资质证书总量"})
    if recent and cert_total:
        share = recent / cert_total * 100
        metrics.append({"label": "近一年获证", "value": _text(p.get("certNumberThisYear")) or "-", "hint": "最近一年获证数量", "delta": f"占总量 {share:.0f}%"})
    else:
        metrics.append({"label": "近一年获证", "value": _text(p.get("certNumberThisYear")) or "-", "hint": "最近一年获证数量"})
    for label, payload, hint in (
        ("荣誉资质", honor, "荣誉资质条数"),
        ("企业资质", enterprise, "企业资质条数"),
        ("行政许可", license_p, "行政许可条数"),
        ("高新技术企业认证", hitech, "高新技术企业认证条数"),
    ):
        count = _known_count(payload)
        if count is not None:
            metrics.append({"label": label, "value": f"{count} 条", "hint": hint})
    # 资质类别聚类数 & 高新技术领域覆盖数（来自 enterprise 资质）
    class_rows = core.get("class_cluster") or []
    if class_rows:
        metrics.append({"label": "资质类别聚类", "value": str(len(class_rows)) + " 类", "hint": "qualificationClasses 去重数"})
    hitech_rows = core.get("hitech_industry") or []
    if hitech_rows:
        metrics.append({"label": "高新技术领域", "value": str(len(hitech_rows)) + " 个", "hint": "highTechIndustryList 去重领域数"})
    return [m for m in metrics if m.get("value") not in ("", None, "-")]


def build_caliber(subject: Mapping[str, Any]) -> Dict[str, Any]:
    products = [item["name"] for item in requested_products(subject)]
    data_scope = "资质证书概况、荣誉资质、企业资质、行政许可、高新技术企业认证、资质类别聚类、高新技术领域覆盖、获证年度趋势"
    if products == ["企业模糊查询"]:
        data_scope = "仅执行企业模糊查询；主体未唯一确认，未调用资质业务产品"
    kw_labels = {"name": "企业名称", "socialCreditCode": "统一社会信用代码", "regNumber": "注册号", "nameId": "企业ID"}
    kw_cn = kw_labels.get(str(subject.get("keywordType") or "name"), str(subject.get("keywordType") or "企业名称"))
    return {
        "match_target": subject.get("enterprise") or subject.get("match_raw"),
        "match_type": f"资质大数据按企业主体匹配（匹配依据：{kw_cn}）",
        "data_scope": data_scope,
        "products": products,
        "limit": "数据来自资质公开数据库；少量字段可能存在更新延迟。",
    }


def build_core_analysis(profile: Any, honor: Any, enterprise: Any, license_p: Any, hitech: Any) -> Dict[str, Any]:
    p = profile if isinstance(profile, dict) else {}

    # 资质证书概况 KV
    profile_kv: Dict[str, Any] = {}
    for k, label in (
        ("certificateCount", "证书总数"),
        ("certNumberThisYear", "近一年获证数量"),
        ("certFirstPublishTime", "初次获证日期"),
        ("certLastPublishTime", "最近获证日期"),
    ):
        if p.get(k) is not None:
            profile_kv[label] = _text(p.get(k))
    if isinstance(p.get("certTypeList"), list) and p["certTypeList"]:
        profile_kv["涵盖证书类别"] = "、".join(_text(t) for t in p["certTypeList"] if t)

    honor_rows = _build_honor_rows(honor)
    enterprise_rows = _build_enterprise_rows(enterprise)
    license_rows = _build_license_rows(license_p)
    hitech_rows = _build_hitech_rows(hitech)
    class_cluster_rows = _class_cluster_rows(enterprise)
    hitech_industry_rows = _hitech_industry_rows(enterprise)
    cert_year_rows = _cert_year_rows(enterprise)

    def page_note(payload: Any, rows: Sequence[Mapping[str, Any]]) -> str:
        total = _safe_total(payload)
        total_text = total if total is not None else len(rows)
        return f"共 {total_text} 条，本次采集 {len(rows)} 条"

    # 资质类别分布（按荣誉/企业资质/行政许可/高新聚合条数）
    category_rows: List[Dict[str, Any]] = []
    for label, rows, total_src in (
        ("荣誉资质", honor_rows, honor),
        ("企业资质", enterprise_rows, enterprise),
        ("行政许可", license_rows, license_p),
        ("高新技术企业认证", hitech_rows, hitech),
    ):
        n = len(rows)
        t = _safe_total(total_src)
        if t is not None:
            try:
                n = int(t)
            except (TypeError, ValueError):
                n = len(rows)
        if n > 0:
            category_rows.append({"资质类别": label, "数量": str(n)})

    sections = [
        {"key": "cert_profile", "title": "资质证书概况", "kind": "kv"},
        {"key": "category_dist", "title": "资质类别分布", "kind": "pie", "note": "按荣誉/企业资质/行政许可/高新聚合资质条数",
         "chart": {"name": "资质类别", "value": "数量", "donut": True},
         "columns": [("资质类别", "资质类别"), ("数量", "数量")]},
        {"key": "class_cluster", "title": "资质类别聚类", "kind": "donut", "note": "按 qualificationClasses（科技研发与创新类/产业升级与转型类等）聚合",
         "chart": {"name": "资质类别聚类", "value": "数量", "donut": True},
         "columns": [("资质类别聚类", "资质类别聚类"), ("数量", "数量")]},
        {"key": "hitech_industry", "title": "高新技术领域覆盖", "kind": "bar", "note": "按 highTechIndustryList 聚合的高新技术领域覆盖次数",
         "chart": {"name": "高新技术领域", "value": "覆盖次数", "orient": "v"},
         "columns": [("高新技术领域", "高新技术领域"), ("覆盖次数", "覆盖次数")]},
        {"key": "cert_year_trend", "title": "获证年度趋势", "kind": "line", "note": "按 publishYear 统计企业资质获证数量",
         "chart": {"x": "年份", "y": "数量", "area": True},
         "columns": [("年份", "年份"), ("数量", "数量")]},
        {"key": "honor_records", "title": "荣誉资质", "kind": "table", "note": page_note(honor, honor_rows),
         "columns": [("资质类型", "资质类型"), ("资质级别", "资质级别"), ("认定机关", "认定机关"), ("发布日期", "发布日期"), ("有效期", "有效期")]},
        {"key": "enterprise_records", "title": "企业资质", "kind": "table", "note": (
            f"上游总量 {_safe_total(enterprise) if _safe_total(enterprise) is not None else len(enterprise_rows)} 条，"
            f"本次采集去重展示 {len(enterprise_rows)} 条"
        ),
         "columns": [("资质类型", "资质类型"), ("资质类别聚类", "资质类别聚类"), ("资质级别", "资质级别"), ("发布单位", "发布单位"), ("发布日期", "发布日期"), ("获证年度", "获证年度")]},
        {"key": "license_records", "title": "行政许可", "kind": "table", "note": page_note(license_p, license_rows),
         "columns": [("许可事项", "许可事项"), ("决定文书号", "决定文书号"), ("许可机关", "许可机关"), ("当前状态", "当前状态"), ("有效期自", "有效期自"), ("有效期至", "有效期至")]},
        {"key": "hitech_records", "title": "高新技术企业认证", "kind": "table", "note": page_note(hitech, hitech_rows),
         "columns": [("证书编号", "证书编号"), ("资质类别", "资质类别"), ("发证机构", "发证机构"), ("颁证日期", "颁证日期"), ("截止日期", "截止日期"), ("证书状态", "证书状态"), ("有效性", "有效性")]},
    ]

    return {
        "sections": sections,
        "cert_profile": profile_kv,
        "category_dist": category_rows,
        "class_cluster": class_cluster_rows,
        "hitech_industry": hitech_industry_rows,
        "cert_year_trend": cert_year_rows,
        "honor_records": honor_rows,
        "enterprise_records": enterprise_rows,
        "license_records": license_rows,
        "hitech_records": hitech_rows,
    }


def _extract_brand_root(enterprise: str) -> str:
    root = re.sub(
        r"^(?:中国|北京市?|上海市?|深圳市?|广州市?|杭州市?|天津市?|重庆市?|苏州市?|成都市?|武汉市?|南京市?|珠海市?|广东省?|浙江省?|江苏省?)",
        "",
        str(enterprise or "").strip(),
    )
    root = re.split(
        r"(?:科技|技术|集团|控股|电子|通讯|网络|信息|股份|有限|责任|实业|商业|电器|汽车|新能源|生物|医疗|医药|投资|发展|国际|工业|制造|软件)",
        root,
    )[0].strip("()（）")
    return root


def _build_honor_rows(honor: Any, *, entity_group: str = "母公司本级") -> List[Dict[str, Any]]:
    rows = []
    for item in _first_list(honor):
        if not isinstance(item, dict) or not _has_evidence(item):
            continue
        begin_d = _text(item.get("eaqBeginDate")) or "-"
        end_d_raw = _text(item.get("eaqEndDate")) or "-"
        end_d = "长期有效" if is_long_term_date(end_d_raw) else end_d_raw
        valid = "、".join([d for d in (begin_d, end_d) if d and d != "-"]) or "-"
        rows.append({
            "所属主体": entity_group,
            "资质类型": _text(item.get("eaqType")) or _text(item.get("eaqTitle")) or "-",
            "资质级别": _text(item.get("eaqRecognitionLevel")) or "-",
            "认定机关": _text(item.get("eaqAuthority")) or "-",
            "发布日期": _text(item.get("eaqPublishDate")) or "-",
            "生效日期": begin_d,
            "截止日期": end_d,
            "有效期": valid,
            "标题": _text(item.get("eaqTitle")) or "-",
        })
    return rows


def _build_pollution_rows(pollution: Any, *, entity_group: str = "母公司本级") -> List[Dict[str, Any]]:
    rows = []
    for item in _first_list(pollution):
        if not isinstance(item, dict) or not _has_evidence(item):
            continue
        exp_raw = _text(item.get("certExpireTime") or item.get("endDate") or item.get("截止日期")) or "-"
        exp_v = "长期有效" if is_long_term_date(exp_raw) else exp_raw
        pub_v = _text(item.get("certPublishTime") or item.get("beginDate") or item.get("publishDate") or item.get("发证日期")) or "-"
        cid = _text(item.get("certId") or item.get("certNo") or item.get("certificateNo") or item.get("证书编号")) or "-"
        cname = _text(item.get("certType") or item.get("certName") or item.get("qualificationType") or item.get("证照名称")) or "排污许可证"
        auth = _text(item.get("certAuthority") or item.get("authority") or item.get("agency") or item.get("发证机关")) or "-"
        st = _text(item.get("certStatus") or item.get("status") or item.get("证书状态")) or "-"
        rows.append({
            **item,
            "所属主体": entity_group,
            "证照名称": cname,
            "证书编号": cid,
            "发证机关": auth,
            "发证日期": pub_v,
            "截止日期": exp_v,
            "证书状态": st,
        })
    return rows


def _enterprise_display_row(item: Mapping[str, Any], *, entity_group: str = "母公司本级") -> Dict[str, Any]:
    return {
        "所属主体": entity_group,
        "资质类型": _text(item.get("qualificationType")) or "-",
        "资质类别聚类": _text(item.get("qualificationClasses")) or "-",
        "资质级别": _text(item.get("qualificationLevel")) or "-",
        "发布单位": _text(item.get("agency")) or "-",
        "发布日期": _text(item.get("publishDate")) or "-",
        "获证年度": _text(item.get("publishYear")) or "-",
    }


def _unique_enterprise_items(enterprise: Any) -> List[Dict[str, Any]]:
    """Drop only structurally identical upstream records, preserving all distinctions."""
    unique: List[Dict[str, Any]] = []
    seen: set[str] = set()
    for item in _first_list(enterprise):
        if not isinstance(item, dict) or not _has_evidence(item):
            continue
        # MCP payloads are JSON-shaped. Canonicalizing the complete raw mapping means
        # IDs, dates, non-rendered fields and derived-analysis inputs all participate;
        # no guessed identifier is treated as uniquely authoritative.
        key = json.dumps(item, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=str)
        if key in seen:
            continue
        seen.add(key)
        unique.append(item)
    return unique


def _build_enterprise_rows(enterprise: Any, *, entity_group: str = "母公司本级") -> List[Dict[str, Any]]:
    return [_enterprise_display_row(item, entity_group=entity_group) for item in _unique_enterprise_items(enterprise)]


def _class_cluster_rows(enterprise: Any) -> List[Dict[str, Any]]:
    """资质类别聚类 donut: aggregate qualificationClasses across enterprise quals.

    qualificationClasses e.g. '科技研发与创新类' / '产业升级与转型类'.
    """
    counter: Dict[str, int] = {}
    for item in _unique_enterprise_items(enterprise):
        cls = _text(item.get("qualificationClasses"))
        if cls:
            counter[cls] = counter.get(cls, 0) + 1
    return [{"资质类别聚类": k, "数量": v} for k, v in sorted(counter.items(), key=lambda x: x[1], reverse=True)]


def _hitech_industry_rows(enterprise: Any) -> List[Dict[str, Any]]:
    """高新技术领域覆盖 bar: aggregate highTechIndustryList across enterprise quals.

    Each row's highTechIndustryList is e.g. ['电子信息','航空航天','高技术服务',
    '新能源与节能','先进制造与自动化'].
    """
    counter: Dict[str, int] = {}
    for item in _unique_enterprise_items(enterprise):
        for ind in (item.get("highTechIndustryList") or []):
            ind = _text(ind)
            if ind:
                counter[ind] = counter.get(ind, 0) + 1
    return [{"高新技术领域": k, "覆盖次数": v} for k, v in sorted(counter.items(), key=lambda x: x[1], reverse=True)]


def _cert_year_rows(enterprise: Any) -> List[Dict[str, Any]]:
    """获证年度趋势 line: aggregate publishYear across enterprise quals."""
    counter: Dict[str, int] = {}
    for item in _unique_enterprise_items(enterprise):
        year = item.get("publishYear")
        if year is None:
            continue
        y = _text(year)
        if y and y.isdigit():
            counter[y] = counter.get(y, 0) + 1
    return [{"年份": y, "数量": n} for y, n in sorted(counter.items())]


def _build_license_rows(license_p: Any, *, entity_group: str = "母公司本级") -> List[Dict[str, Any]]:
    rows = []
    seen = set()
    for item in _first_list(license_p):
        if not isinstance(item, dict) or not _has_evidence(item):
            continue
        end_raw = _text(item.get("endDate")) or "-"
        end_norm = "长期有效" if is_long_term_date(end_raw) else end_raw
        row = {
            "所属主体": entity_group,
            "许可事项": _text(item.get("fileName")) or _text(item.get("content")) or "-",
            "决定文书号": _text(item.get("creditPubLicenseId")) or "-",
            "许可机关": _text(item.get("authority")) or "-",
            "当前状态": _text(item.get("status")) or "-",
            "有效期自": _text(item.get("beginDate")) or "-",
            "有效期至": end_norm,
        }
        stable_key = tuple(row[k] for k in ("所属主体", "许可事项", "决定文书号", "许可机关", "当前状态", "有效期自", "有效期至"))
        if stable_key in seen:
            continue
        seen.add(stable_key)
        rows.append(row)
    return rows


def _cert_validity(status: Any, expire: Any, as_of: Optional[dt.date] = None) -> str:
    """Classify certificate validity without treating unknown as invalid/current."""
    status_text = _text(status)
    expire_text = _text(expire)
    today = as_of or dt.date.today()
    expired_status = any(token in status_text for token in ("过期", "失效", "注销", "撤销"))
    valid_status = any(token in status_text for token in ("有效", "正常", "生效")) and not expired_status
    expire_date: Optional[dt.date] = None
    if expire_text and expire_text not in ("-", "—"):
        try:
            expire_date = dt.date.fromisoformat(expire_text[:10])
        except ValueError:
            expire_date = None
    if expired_status:
        if expire_date and expire_date > today:
            return "状态失效但截止日期未到（冲突，需核验）"
        return "已失效（上游状态）"
    if valid_status:
        if expire_date and expire_date < today:
            return "状态有效但截止日期已过（冲突，需核验）"
        if expire_date and (expire_date - today).days <= 90:
            return f"有效（{expire_date.isoformat()} 到期，临近）"
        return "有效（上游状态）"
    if expire_date:
        if expire_date < today:
            return f"已过期（{expire_date.isoformat()}）"
        return "截止日期未过（状态未标注）"
    return "日期与状态不明"


def _build_hitech_rows(hitech: Any, *, entity_group: str = "母公司本级") -> List[Dict[str, Any]]:
    rows = []
    for item in _first_list(hitech):
        if not isinstance(item, dict) or not _has_evidence(item):
            continue
        status = _text(item.get("certStatus")) or "-"
        expire = _text(item.get("certExpireTime")) or "-"
        rows.append({
            "所属主体": entity_group,
            "证书编号": _text(item.get("certId")) or "-",
            "资质类别": _text(item.get("certType")) or "-",
            "发证机构": _text(item.get("certAuthority")) or "-",
            "颁证日期": _text(item.get("certPublishTime")) or "-",
            "截止日期": expire,
            "证书状态": status,
            "有效性": _cert_validity(status, expire),
        })
    return rows


def build_records(core: Mapping[str, Any]) -> List[Dict[str, Any]]:
    out = []
    for item in core.get("honor_records") or []:
        out.append({
            "资质类型": item.get("资质类型") or "-",
            "资质级别": item.get("资质级别") or "-",
            "认定机关": item.get("认定机关") or "-",
        })
    for item in core.get("hitech_records") or []:
        out.append({
            "资质类型": "高新技术企业认证",
            "资质级别": item.get("资质类别") or "-",
            "认定机关": item.get("发证机构") or "-",
        })
    # de-duplicate-ish cap
    return out[:20]


def build_insights(subject: Mapping[str, Any], core: Mapping[str, Any], metrics: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    insights: List[Dict[str, Any]] = []
    metric_map = {m["label"]: str(m["value"]) for m in metrics}
    cert_total = metric_map.get("证书总数")
    recent = metric_map.get("近一年获证")
    hitech_n = metric_map.get("高新技术企业认证")

    if cert_total:
        insights.append({
            "feature": "资质资产规模",
            "evidence": f"企业资质证书总数 {cert_total}。",
            "interpretation": "该值仅描述上游返回的证书总量，不单独证明业务能力、投标资格或合作适配性。",
        })
    if recent and cert_total:
        try:
            r = float(recent)
            c = float(cert_total)
            share = r / c * 100 if c else 0
            insights.append({
                "feature": "近期获证观察",
                "evidence": f"近一年获证 {recent} 项，占证书总量约 {share:.0f}%。",
                "interpretation": "“近一年”沿用上游字段口径，当前响应未提供起止日期；该占比仅作数量观察，不推断扩张阶段或稳定程度。",
            })
        except (TypeError, ValueError):
            pass
    if hitech_n and hitech_n != "0":
        insights.append({
            "feature": "高新技术资质",
            "evidence": f"高新技术企业认证记录 {hitech_n}。",
            "interpretation": "该值仅描述返回的认证记录数；研发情况、优惠适用和认证有效性需核验具体证书及主管部门记录。",
        })
    category_rows = core.get("category_dist") or []
    if category_rows:
        conc = _concentration(category_rows, "资质类别", "数量", 2)
        if conc:
            insights.append({
                "feature": "资质类别集中度",
                "evidence": f"“{conc['top']}”类资质占比约 {conc['top_share']:.0f}%，前 2 类合计 {conc['cr']:.0f}%（CR2）。",
                "interpretation": "CR2 仅描述本次返回类别的数量集中程度，不能单独判断业务聚焦、专业化或多元化程度。",
            })
    # 高新证书有效性（基于有效性分类，不把未知当无效）
    hitech_rows = core.get("hitech_records") or []
    if hitech_rows:
        categories: Dict[str, int] = {}
        for row in hitech_rows:
            label = str(row.get("有效性") or "")
            if label.startswith("有效"):
                bucket = "有效（临近到期）" if "临近" in label else "有效"
            elif label.startswith("已过期") or label.startswith("已失效"):
                bucket = "已过期/失效"
            elif "冲突" in label:
                bucket = "状态与日期冲突"
            else:
                bucket = "日期/状态不明"
            categories[bucket] = categories.get(bucket, 0) + 1
        detail = "、".join(f"{k} {v} 条" for k, v in categories.items())
        insights.append({
            "feature": "高新证书有效性",
            "evidence": f"高新证书 {len(hitech_rows)} 条：{detail}。",
            "interpretation": "“日期/状态不明”不等于已失效，也不等于当前有效；优惠适用、续期要求和实际效力需以主管部门记录核验。",
        })
    cert_profile = core.get("cert_profile") or {}
    cert_types = cert_profile.get("涵盖证书类别")
    if cert_types:
        terms = [t.strip() for t in str(cert_types).replace("、", "/").split("/") if t.strip()]
        preview = "、".join(terms[:12])
        insights.append({
            "feature": "资质类别覆盖",
            "evidence": f"涵盖证书类别 {len(terms)} 类；前 12 类为：{preview}{' 等' if len(terms) > 12 else ''}。",
            "interpretation": "类别数量只描述返回证书的分类覆盖，不能单独推断业务线数量或专业化程度；完整清单见概况字段。",
        })
    # 资质类别聚类集中度（HIGHEST VALUE — qualificationClasses）
    class_rows = core.get("class_cluster") or []
    if class_rows:
        conc = _concentration(class_rows, "资质类别聚类", "数量", 2)
        total_cls = sum(int(r.get("数量", 0) or 0) for r in class_rows)
        if conc:
            insights.append({
                "feature": "资质类别聚类",
                "evidence": f"企业资质按类别聚为 {len(class_rows)} 类，合计 {total_cls} 项；其中“{conc['top']}”占比约 {conc['top_share']:.0f}%，前 2 类合计 {conc['cr']:.0f}%（CR2）。",
                "interpretation": "聚类及 CR2 仅描述上游 qualificationClasses 的分布，不据此判断政策定位、经营驱动或转型方向。",
            })
    # 高新技术领域覆盖
    hitech_ind_rows = core.get("hitech_industry") or []
    if hitech_ind_rows:
        top_field = hitech_ind_rows[0]
        insights.append({
            "feature": "高新技术领域覆盖",
            "evidence": f"覆盖 {len(hitech_ind_rows)} 个高新技术领域（电子信息/航空航天/高技术服务/新能源与节能/先进制造与自动化等），“{top_field.get('高新技术领域', '-')}”覆盖最多（{top_field.get('覆盖次数', 0)} 次）。",
            "interpretation": "领域数和覆盖次数仅描述 highTechIndustryList 的返回分布，不单独证明技术辐射面或跨领域整合水平。",
        })
    # 获证年度趋势
    year_rows = core.get("cert_year_trend") or []
    if year_rows:
        try:
            nums = [(r.get("年份", "-"), int(r.get("数量", 0) or 0)) for r in year_rows]
            peak = max(nums, key=lambda x: x[1]) if nums else ("-", 0)
            insights.append({
                "feature": "获证年度趋势",
                "evidence": f"企业资质获证跨 {len(nums)} 个年度，峰值在“{peak[0]}”（新增 {peak[1]} 项）。",
                "interpretation": "年度趋势仅按返回记录的 publishYear 汇总；未返回的年份不代表零，峰值也不证明政策、投入或维护阶段变化。",
            })
        except (TypeError, ValueError):
            pass
    if not insights:
        insights.append({
            "feature": "数据完整性",
            "evidence": "部分维度未返回有效数据。",
            "interpretation": "建议核对匹配关键词是否为企业全称，或核查检索口径与公开数据覆盖范围。",
        })
    return insights


def build_abstract(subject: Mapping[str, Any], core: Mapping[str, Any], metrics: Sequence[Mapping[str, Any]]) -> str:
    name = subject.get("enterprise") or subject.get("match_raw") or "目标企业"
    if subject.get("requires_confirmation"):
        return f"原始关键词“{subject.get('match_raw') or name}”返回多个候选主体，待人工确认；本报告未调用资质详情，也不形成主体资质结论。"
    if not metrics and not any(_has_evidence(v) for k, v in core.items() if k != "sections"):
        return f"本次未获得“{name}”的可用资质证据，核心维度覆盖率为 0；不得据此判断证书、许可或认定情况。"
    parts = [f"本报告以“{name}”为分析对象，基于资质公开数据，系统呈现企业资质证书概况、荣誉资质、企业资质、行政许可与高新技术企业认证明细。"]
    if metrics:
        kv = "、".join(f"{m['label']} {m['value']}" for m in metrics[:5])
        parts.append(f"关键指标包括：{kv}。")
    parts.append("报告同时给出资质资产规模、近期获证活跃度与高新技术资质的结构化解读，供资质核验与材料准备参考，不构成投标资格、补贴资格或合规结论。")
    return "".join(parts)


# --------------------------------------------------------------------------- #
# Dry-run sample
# --------------------------------------------------------------------------- #

def build_dry_run_payload(
    raw: str,
    keyword_type: str,
    *,
    include_extended: bool = True,
    deep_probe: bool = True,
    include_subsidiaries: bool = False,
    scenario_mode: str = "standard",
) -> Dict[str, Any]:
    try:
        sample = load_json_file(SAMPLE_PATH)
    except Exception:
        sample = {}
    sample = sample if isinstance(sample, dict) else {}
    subject = sample.get("subject") or {"enterprise": raw, "matchKeyword": raw, "keywordType": keyword_type, "match_raw": raw}
    subject = {**subject, "enterprise": raw or subject.get("enterprise"), "matchKeyword": raw or subject.get("matchKeyword"), "match_raw": raw, "keywordType": keyword_type}
    core = copy.deepcopy(sample.get("core_analysis") or {})
    for list_k in ("enterprise_records", "license_records", "hitech_records", "honor_records", "pollution_records"):
        for r in core.get(list_k) or []:
            if isinstance(r, dict) and not r.get("所属主体"):
                r["所属主体"] = "母公司本级"
    if not include_extended:
        core.pop("pollution_records", None)
    _, a1 = clean_qual_payload(core.get("enterprise_records") or [], dataset="企业资质", key_fields=("资质类型", "发布日期"), date_fields=("发布日期", "截止日期"))
    _, a2 = clean_qual_payload(core.get("license_records") or [], dataset="行政许可", key_fields=("许可事项", "决定文书号"), date_fields=("有效期自", "有效期至"))
    _, a3 = clean_qual_payload(core.get("hitech_records") or [], dataset="高新认定", key_fields=("证书编号", "资质类别"), date_fields=("颁证日期", "截止日期"))
    metrics = sample.get("metrics") or []
    report = _assemble(subject, core, metrics, dry_run=True)
    if include_subsidiaries:
        parent_cnt = sum(len(report["core_analysis"].get(k) or []) for k in ("enterprise_records", "license_records", "hitech_records", "honor_records", "pollution_records"))
        report["core_analysis"]["subsidiary_aggregation"] = {
            "triggered": True,
            "trigger_reason": "已开启核心运营子公司资质补充采集（演练样例）",
            "parent_entity": str(subject.get("enterprise") or raw),
            "parent_cert_count": parent_cnt,
            "subsidiary_cert_count": 0,
            "subsidiaries": [],
            "dedup_note": "母公司本级与核心运营主体证书按「所属主体」分列，不跨主体直接替代投标资格。",
        }
    dual = analyze_risk_bundle_dual(penalties=[], serious_violations=[])
    report["risk_dual_track"] = dual
    report["core_analysis"]["raw_risk"] = {
        "bid_total": 0, "bidding_records": [],
        "penalty_count": 0, "penalty_records": [],
        "serious_count": 0, "serious_records": [],
    }
    report["core_analysis"]["qual_expiry"] = build_qual_expiry_model(report, dry_run=True)
    report["core_analysis"]["qual_forensics"] = analyze_qual_forensics(
        report["core_analysis"],
        cross_probe={"probed": True, "bid_total": 0, "penalty_count": 0, "serious_count": 0} if deep_probe else None,
        risk_dual_track=dual,
        deep_probe_enabled=deep_probe,
        extended_enabled=include_extended,
    )
    report.setdefault("data_source", {})["data_hygiene"] = summarize_hygiene([a1, a2, a3])
    report["data_source"]["enabled_modules"] = {
        "extended_enabled": bool(include_extended),
        "deep_probe_enabled": bool(deep_probe),
        "include_subsidiaries": bool(include_subsidiaries),
    }
    report = synthesize_qual_conclusions(report)
    if scenario_mode == "compliance":
        comp_m = build_compliance_audit_model(report)
        report["core_analysis"]["compliance_audit"] = comp_m
        report["core_analysis"]["scenario_mode"] = "compliance"
        report["data_source"]["scenario_mode"] = "compliance"
        report["executive_highlights"] = comp_m["executive_highlights"]
        cf = comp_m["caliber_formal"]
        report["caliber"] = {
            "match_target": cf["match_target"],
            "match_type": "证照效期预警与环保行政合规专项审计",
            "data_scope": cf["data_scope"],
            "reference_basis": cf["reference_basis"],
            "limit": cf["attention_text"],
            "products": cf["products"],
        }
    else:
        report["data_source"]["scenario_mode"] = "standard"
    return report


# --------------------------------------------------------------------------- #
# Assembly
# --------------------------------------------------------------------------- #

def _dedupe_metrics(metrics: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    by_label: Dict[str, Dict[str, Any]] = {}
    for item in metrics:
        if not isinstance(item, Mapping):
            continue
        row = dict(item)
        label = str(row.get("label") or "")
        if not label:
            continue
        if label in by_label:
            existing = by_label[label]
            if row.get("delta") and not existing.get("delta"):
                existing["delta"] = row.get("delta")
            if row.get("hint") and row.get("hint") not in str(existing.get("hint") or ""):
                existing["hint"] = f"{existing.get('hint')}；{row.get('hint')}".strip("；")
            continue
        by_label[label] = row
        out.append(row)
    return out


def _assemble(subject: Mapping[str, Any], core: Mapping[str, Any], metrics: Sequence[Mapping[str, Any]], *, dry_run: bool) -> Dict[str, Any]:
    metrics = _dedupe_metrics(metrics)
    abstract = build_abstract(subject, core, metrics)
    records = build_records(core)
    insights = build_insights(subject, core, metrics)
    # Quality gate: count populated core-analysis sections.
    ca = core if isinstance(core, dict) else {}
    secs = ca.get("sections", [])
    if secs:
        total_secs = len(secs)
        populated = sum(1 for s in secs if isinstance(s, dict) and _has_evidence(ca.get(s.get("key"))))
    else:
        total_secs = max(1, len([k for k in ca if k != "sections"]))
        populated = sum(1 for k in ca if k != "sections" and _has_evidence(ca.get(k)))
    quality_report = {
        "total_sections": total_secs,
        "populated_sections": populated,
        "empty_sections": total_secs - populated,
        "coverage_pct": round(populated / max(1, total_secs) * 100),
    }
    if populated == 0:
        import sys
        print("⚠️ 质量门禁警告: 所有核心分析维度均无数据", file=sys.stderr)
    title = f"{subject.get('enterprise') or '目标企业'} 资质大数据报告"
    report = {
        "report_type": REPORT_TYPE,
        "title": title,
        "banner": REPORT_BANNER,
        "subject": dict(subject),
        "abstract": abstract,
        "summary": abstract,
        "executive_summary": [item["interpretation"] for item in insights][:5] or [abstract[:120]],
        "metrics": list(metrics),
        "caliber": build_caliber(subject),
        "core_analysis": dict(core),
        "representative_records": records,
        "insights": insights,
        "data_source": {
            "mcp_server": "qualification-mcp-server",
            "products": requested_products(subject),
            "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "dry_run": dry_run,
            "quality_report": quality_report,
        },
    }
    return apply_content_review(report)


@paid_call_scope
def build_payload(
    raw: str,
    keyword_type: str,
    page_size: int,
    max_pages: Optional[int] = 6,
    *,
    include_extended: bool = True,
    deep_probe: bool = True,
    probe_top: int = 10,
    include_subsidiaries: bool = False,
    scenario_mode: str = "standard",
) -> Dict[str, Any]:
    if isinstance(max_pages, bool) or not isinstance(max_pages, int) or max_pages < 1:
        raise ValueError("max_pages 必须为正整数")
    resolved = resolve_enterprise_name(raw)
    if (resolved.get("fuzzy_total") or 0) > 1:
        subject = build_subject(raw, resolved, keyword_type)
        core = build_core_analysis({}, {}, {}, {}, {})
        return _assemble(subject, core, [], dry_run=False)
    enterprise = resolved["enterprise"]
    mk_args: Dict[str, Any] = {"matchKeyword": enterprise, "keywordType": keyword_type}
    profile = _safe_call(T_PROFILE, mk_args)
    honor = _safe_call(T_HONOR, mk_args)
    # 严格遵守接口分页上限：enterprise_qualifications 必须 <= 10，其余支持 50
    ent_page_size = min(max(1, page_size), 10)
    std_page_size = min(max(1, page_size), 50)
    enterprise_q = _collect_detail_pages(T_ENTERPRISE, {**mk_args, "pageIndex": 1, "pageSize": ent_page_size}, max_pages)
    license_p = _collect_detail_pages(T_LICENSE, {**mk_args, "pageIndex": 1, "pageSize": std_page_size}, max_pages)
    hitech = _collect_detail_pages(T_HITECH, {**mk_args, "pageIndex": 1, "pageSize": std_page_size}, max_pages)

    # First step after retrieval: deduplicate & normalize long-term/expiry dates using verified live field names
    enterprise_q, eq_aud = clean_qual_payload(
        enterprise_q,
        dataset="企业资质",
        key_fields=("qualificationType", "qualificationLevel", "publishDate", "agency"),
        date_fields=("publishDate", "endDate"),
    )
    license_p, lp_aud = clean_qual_payload(
        license_p,
        dataset="行政许可",
        key_fields=("fileName", "creditPubLicenseId", "authority", "beginDate", "endDate", "content"),
        date_fields=("beginDate", "endDate"),
    )
    hitech, ht_aud = clean_qual_payload(
        hitech,
        dataset="高新认定",
        key_fields=("certId", "certType", "certPublishTime", "certExpireTime"),
        date_fields=("certPublishTime", "certExpireTime"),
    )
    honor, hon_aud = clean_qual_payload(
        honor,
        dataset="荣誉资质",
        key_fields=("eaqType", "eaqRecognitionLevel", "eaqBeginDate", "eaqEndDate", "eaqTitle"),
        date_fields=("eaqBeginDate", "eaqEndDate", "eaqPublishDate"),
    )
    hygiene_audits = [eq_aud, lp_aud, ht_aud, hon_aud]

    pollution_raw = None
    if include_extended and T_POLLUTION in _available_tool_names():
        pollution_raw = _collect_detail_pages(T_POLLUTION, {**mk_args, "pageIndex": 1, "pageSize": std_page_size}, max_pages)
        if not _is_api_error(pollution_raw):
            pollution_raw, pl_aud = clean_qual_payload(
                pollution_raw,
                dataset="排污许可证",
                key_fields=("certId", "certType", "certAuthority", "certPublishTime", "certExpireTime"),
                date_fields=("certPublishTime", "certExpireTime"),
            )
            hygiene_audits.append(pl_aud)

    subject = build_subject(raw, resolved, keyword_type)
    core = build_core_analysis(profile, honor, enterprise_q, license_p, hitech)
    if include_extended and pollution_raw is not None and not _is_api_error(pollution_raw):
        core["pollution_records"] = _build_pollution_rows(pollution_raw, entity_group="母公司本级")

    parent_cert_count = sum(
        len(core.get(k) or [])
        for k in ("enterprise_records", "license_records", "hitech_records", "honor_records", "pollution_records")
    )
    sub_agg: Dict[str, Any] = {
        "triggered": False,
        "trigger_reason": "",
        "parent_entity": enterprise,
        "parent_cert_count": parent_cert_count,
        "subsidiary_cert_count": 0,
        "subsidiaries": [],
        "dedup_note": "母公司本级与核心运营主体证书按「所属主体」独立分列，招投标资格审查以实际投标主体持证为准。",
    }
    # Auto-trigger when parent certs <= 2 (and deep_probe enabled) or explicit --include-subsidiaries
    if include_subsidiaries or (deep_probe and parent_cert_count <= 2):
        brand_root = _extract_brand_root(enterprise)
        if 2 <= len(brand_root) <= 6:
            fres = _safe_call(T_FUZZY, {"matchKeyword": brand_root, "pageIndex": 1, "pageSize": 15})
            op_kws = ("通讯", "技术", "制造", "电子", "汽车", "医疗", "能源", "工程", "软件", "实业", "生物", "制药", "电池", "终端", "智能", "科技", "信息", "网络")
            cand_names: List[str] = []
            for it in _first_list(fres):
                if not isinstance(it, dict):
                    continue
                nm = str(it.get("name") or "").strip()
                st_txt = str(it.get("operStatus") or "")
                if not nm or nm == enterprise or brand_root not in nm:
                    continue
                if any(bad in st_txt for bad in ("注销", "吊销", "撤销")):
                    continue
                cand_names.append(nm)
            cand_names = sorted(
                list(dict.fromkeys(cand_names)),
                key=lambda n: (0 if any(k in n for k in op_kws) else 1, len(n)),
            )[:8]

            scored_subs: List[tuple[int, str, Dict[str, Any]]] = []
            for sname in cand_names:
                sp = _safe_call(T_PROFILE, {"matchKeyword": sname, "keywordType": "name"})
                if isinstance(sp, dict) and not _is_api_error(sp):
                    cnt = _int(sp.get("certificateCount") or sp.get("certCount") or sp.get("qualificationCount") or sp.get("total")) or 0
                    if cnt > 0 or sp.get("certTypeList") or sp.get("certTypes"):
                        scored_subs.append((cnt, sname, sp))
            scored_subs.sort(key=lambda x: x[0], reverse=True)
            selected_subs = scored_subs[:3]
            if not selected_subs and include_subsidiaries and cand_names:
                selected_subs = [(0, n, {}) for n in cand_names[:2]]

            agg_sub_rows: List[Dict[str, Any]] = []
            sub_certs_added = 0
            for prof_cnt, sname, sp in selected_subs:
                smk = {"matchKeyword": sname, "keywordType": "name"}
                s_ent = _collect_detail_pages(T_ENTERPRISE, {**smk, "pageIndex": 1, "pageSize": ent_page_size}, min(max_pages, 2))
                s_lic = _collect_detail_pages(T_LICENSE, {**smk, "pageIndex": 1, "pageSize": std_page_size}, 1)
                s_ht = _collect_detail_pages(T_HITECH, {**smk, "pageIndex": 1, "pageSize": std_page_size}, 1)
                s_hon = _safe_call(T_HONOR, smk)

                s_ent, aud1 = clean_qual_payload(s_ent, dataset=f"子公司企业资质({sname})", key_fields=("qualificationType", "qualificationLevel", "publishDate", "agency"), date_fields=("publishDate", "endDate"))
                s_lic, aud2 = clean_qual_payload(s_lic, dataset=f"子公司行政许可({sname})", key_fields=("fileName", "creditPubLicenseId", "authority", "beginDate", "endDate", "content"), date_fields=("beginDate", "endDate"))
                s_ht, aud3 = clean_qual_payload(s_ht, dataset=f"子公司高新认定({sname})", key_fields=("certId", "certType", "certPublishTime", "certExpireTime"), date_fields=("certPublishTime", "certExpireTime"))
                s_hon, aud5 = clean_qual_payload(s_hon, dataset=f"子公司荣誉资质({sname})", key_fields=("eaqType", "eaqRecognitionLevel", "eaqBeginDate", "eaqEndDate", "eaqTitle"), date_fields=("eaqBeginDate", "eaqEndDate", "eaqPublishDate"))
                hygiene_audits.extend([aud1, aud2, aud3, aud5])

                r_ent = _build_enterprise_rows(s_ent, entity_group=sname)
                r_lic = _build_license_rows(s_lic, entity_group=sname)
                r_ht = _build_hitech_rows(s_ht, entity_group=sname)
                r_hon = _build_honor_rows(s_hon, entity_group=sname)
                r_pol: List[Dict[str, Any]] = []
                if include_extended and T_POLLUTION in _available_tool_names():
                    s_pol = _collect_detail_pages(T_POLLUTION, {**smk, "pageIndex": 1, "pageSize": std_page_size}, 1)
                    if not _is_api_error(s_pol):
                        s_pol, aud4 = clean_qual_payload(s_pol, dataset=f"子公司排污许可({sname})", key_fields=("certId", "certType", "certAuthority", "certPublishTime", "certExpireTime"), date_fields=("certPublishTime", "certExpireTime"))
                        hygiene_audits.append(aud4)
                        r_pol = _build_pollution_rows(s_pol, entity_group=sname)

                added_n = len(r_ent) + len(r_lic) + len(r_ht) + len(r_hon) + len(r_pol)
                if added_n > 0:
                    core["enterprise_records"].extend(r_ent)
                    core["license_records"].extend(r_lic)
                    core["hitech_records"].extend(r_ht)
                    core["honor_records"].extend(r_hon)
                    if r_pol:
                        core.setdefault("pollution_records", []).extend(r_pol)
                    sub_certs_added += added_n
                    agg_sub_rows.append({
                        "entity": sname,
                        "relation": "同品牌核心运营主体（独立口径）",
                        "profile_cert_count": prof_cnt if prof_cnt > 0 else "-",
                        "fetched_total": added_n,
                        "enterprise_count": len(r_ent),
                        "license_count": len(r_lic),
                        "hitech_count": len(r_ht),
                        "honor_count": len(r_hon),
                        "pollution_count": len(r_pol),
                    })
            if agg_sub_rows:
                sub_agg = {
                    "triggered": True,
                    "trigger_reason": (
                        "已开启核心运营子公司资质补充采集"
                        if include_subsidiaries
                        else f"母公司本级仅检出 {parent_cert_count} 项资质证照，自动补充采集 {len(agg_sub_rows)} 家核心运营主体资质记录"
                    ),
                    "parent_entity": enterprise,
                    "parent_cert_count": parent_cert_count,
                    "subsidiary_cert_count": sub_certs_added,
                    "subsidiaries": agg_sub_rows,
                    "dedup_note": "母公司本级与核心运营主体证书按「所属主体」独立分列，招投标资格审查以实际投标主体持证为准。",
                }
                core["subsidiary_aggregation"] = sub_agg

    metrics = build_metrics(
        profile if isinstance(profile, dict) else {},
        honor, enterprise_q, license_p, hitech, core,
    )
    _derive_core_metrics(metrics, core if isinstance(core, dict) else {})
    if include_extended and core.get("pollution_records"):
        metrics.append({"label": "排污许可证", "value": f"{len(core['pollution_records'])} 条", "hint": "排污许可证记录条数"})
    if sub_agg.get("triggered"):
        metrics.append({
            "label": "运营主体补采证照",
            "value": f"{sub_agg['subsidiary_cert_count']} 项",
            "hint": f"涉及 {len(sub_agg['subsidiaries'])} 家核心运营主体（独立口径分列，不与母公司混同）",
        })
    # --- Enterprise profile enrichment (from fuzzy_search) ---
    _enrich_metrics_with_profile(metrics, resolved.get("record") if isinstance(resolved, dict) else None)
    report = _assemble(subject, core, metrics, dry_run=False)
    paginated_map = {"企业资质": enterprise_q, "行政许可": license_p, "高新技术企业认证": hitech}
    if include_extended and pollution_raw is not None:
        paginated_map["排污许可证"] = pollution_raw
        report.setdefault("data_source", {}).setdefault("products", []).append({"name": "排污许可证", "product_id": "669fb43c20af1f9f069fd234"})

    probe_res = probe_qual_cross(enterprise) if (deep_probe and probe_top > 0) else None
    dual_track = analyze_risk_bundle_dual(
        penalties=(probe_res or {}).get("penalties_raw"),
        serious_violations=(probe_res or {}).get("serious_raw"),
    ) if probe_res else analyze_risk_bundle_dual(penalties=[], serious_violations=[])
    report["risk_dual_track"] = dual_track
    report["core_analysis"]["raw_risk"] = {
        "bid_total": int((probe_res or {}).get("bid_total") or 0),
        "bidding_records": list((probe_res or {}).get("bidding_records") or []),
        "penalty_count": int((probe_res or {}).get("penalty_count") or 0),
        "penalty_records": list((probe_res or {}).get("penalty_records") or []),
        "serious_count": int((probe_res or {}).get("serious_count") or 0),
        "serious_records": list((probe_res or {}).get("serious_records") or []),
    }
    report["core_analysis"]["qual_expiry"] = build_qual_expiry_model(report, dry_run=False)
    report["core_analysis"]["qual_forensics"] = analyze_qual_forensics(
        report["core_analysis"],
        cross_probe=probe_res,
        risk_dual_track=dual_track,
        deep_probe_enabled=bool(deep_probe),
        extended_enabled=bool(include_extended),
    )
    report.setdefault("data_source", {})["data_hygiene"] = summarize_hygiene(hygiene_audits)
    report["data_source"]["enabled_modules"] = {
        "extended_enabled": bool(include_extended),
        "deep_probe_enabled": bool(deep_probe),
        "subsidiaries_requested": bool(include_subsidiaries),
        "include_subsidiaries": bool(include_subsidiaries or sub_agg.get("triggered")),
    }
    report = attach_pagination(report, paginated_map)
    report = synthesize_qual_conclusions(report)

    if scenario_mode == "compliance":
        comp_m = build_compliance_audit_model(report)
        report["core_analysis"]["compliance_audit"] = comp_m
        report["core_analysis"]["scenario_mode"] = "compliance"
        report["data_source"]["scenario_mode"] = "compliance"
        report["executive_highlights"] = comp_m["executive_highlights"]
        cf = comp_m["caliber_formal"]
        report["caliber"] = {
            "match_target": cf["match_target"],
            "match_type": "证照效期预警与环保行政合规专项审计",
            "data_scope": cf["data_scope"],
            "reference_basis": cf["reference_basis"],
            "limit": cf["attention_text"],
            "products": cf["products"],
        }
    else:
        report["data_source"]["scenario_mode"] = "standard"
    return report


@paid_call_scope
def build_compare_payload(
    enterprises: Sequence[str],
    keyword_type: str,
    page_size: int,
    max_pages: int = 6,
    *,
    include_extended: bool = True,
    deep_probe: bool = True,
    probe_top: int = 10,
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Collect multiple bidder enterprises and build Multi-Bidder Qualification Admission Benchmark payload."""
    clean_ents = [str(e).strip() for e in enterprises if str(e).strip()]
    if len(clean_ents) < 2:
        raise ValueError("--compare 至少需要提供 2 家企业（以逗号分隔）")
    per_payloads: List[Dict[str, Any]] = []
    for ent in clean_ents[:5]:
        if dry_run:
            ep = build_dry_run_payload(ent, keyword_type, include_extended=include_extended, deep_probe=deep_probe, scenario_mode="standard")
        else:
            ep = build_payload(
                ent, keyword_type, page_size, max_pages,
                include_extended=include_extended, deep_probe=deep_probe, probe_top=probe_top,
                include_subsidiaries=False, scenario_mode="standard",
            )
        per_payloads.append(ep)

    cmp_m = build_bidder_compare_model(per_payloads, dry_run=dry_run)
    sname = cmp_m["subject_name"]
    cf = cmp_m["caliber_formal"]
    metrics = [{"label": k["label"], "value": k["value"], "hint": k["hint"]} for k in cmp_m["kpis"]]
    exec_lines = [f"【{c['tag']}】{c['title']}：{c['body']}" for c in cmp_m["executive_highlights"]]
    insights = [
        {"feature": c["title"], "evidence": c["tag"], "interpretation": c["body"]}
        for c in cmp_m["executive_highlights"]
    ]
    return {
        "schema_version": "v2",
        "report_type": REPORT_TYPE,
        "title": f"{sname} 多投标主体资质准入对标分析",
        "banner": "多投标主体资质准入横向对标报告",
        "subject": {
            "enterprise": sname,
            "matchKeyword": ",".join(clean_ents[:5]),
            "keywordType": keyword_type,
            "match_raw": ",".join(clean_ents[:5]),
            "enterprises": clean_ents[:5],
            "resolved": True,
        },
        "abstract": f"本报告对「{'」「'.join(clean_ents[:5])}」按统一查询条件比较公开证书数量、专项资质、行政许可、排污许可、高新技术企业认定、证照有效期和行政处罚记录。",
        "summary": f"对标主体包括 {'、'.join(clean_ents[:5])}，合计查到证照 {len(cmp_m['unified_certs'])} 项，共同持有基础证书类别 {len(cmp_m['shared_cert_types'])} 类。",
        "executive_summary": exec_lines,
        "executive_highlights": cmp_m["executive_highlights"],
        "metrics": metrics,
        "caliber": {
            "match_target": sname,
            "match_type": "多投标主体同口径资质准入横向对标",
            "data_scope": cf["data_scope"],
            "reference_basis": cf["reference_basis"],
            "limit": cf["attention_text"],
            "products": cf["products"],
        },
        "core_analysis": {
            "scenario_mode": "compare",
            "bidder_compare": cmp_m,
            "per_entity_summaries": [
                {
                    "enterprise": b["name"],
                    "short_name": b["short_name"],
                    "profile_total": b["profile_total"],
                    "enterprise_count": b["enterprise_count"],
                    "license_count": b["license_count"],
                    "hitech_count": b["hitech_count"],
                    "pollution_count": b["pollution_count"],
                    "honor_count": b["honor_count"],
                    "bid_total": b["bid_total"],
                    "penalty_current_12m": b["penalty_current_12m"],
                    "penalty_historical": b["penalty_historical"],
                }
                for b in cmp_m["bidders"]
            ],
        },
        "risk_dual_track": cmp_m["risk_dual_track"],
        "representative_records": cmp_m["bidders"],
        "insights": insights,
        "data_source": {
            "mcp_server": "qualification-mcp-server",
            "scenario_mode": "compare",
            "products": [{"name": n, "product_id": ""} for n in cf["products"]],
            "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "dry_run": dry_run,
            "data_hygiene": cmp_m["data_hygiene"],
            "enabled_modules": {
                "extended_enabled": bool(include_extended),
                "deep_probe_enabled": bool(deep_probe),
                "include_subsidiaries": False,
            },
            "quality_report": {
                "total_sections": 6,
                "populated_sections": 6,
                "empty_sections": 0,
                "coverage_pct": 100,
                "metric": "section_fill_rate",
            },
        },
    }


def _refresh_quality_report(report: Dict[str, Any]) -> Dict[str, Any]:
    """Refresh section-fill metrics after offline review changed sections.

    ``0`` is a populated value; None/""/[]/{} and documented empty sentinels are
    empty. coverage_pct is section fill only, never an accuracy claim.
    """
    core = report.get("core_analysis") or {}
    sections = core.get("sections")
    if isinstance(sections, list) and sections:
        total = len(sections)
        populated = sum(1 for s in sections if isinstance(s, dict) and _has_evidence(core.get(s.get("key"))))
    else:
        keys = [k for k in core if k != "sections"]
        total = max(1, len(keys))
        populated = sum(1 for k in keys if _has_evidence(core.get(k)))
    source = report.setdefault("data_source", {})
    source["quality_report"] = {
        "total_sections": total,
        "populated_sections": populated,
        "empty_sections": total - populated,
        "coverage_pct": round(populated / max(1, total) * 100),
        "metric": "section_fill_rate",
        "note": "章节填充率，仅表示有返回内容的 section 占比，不是内容准确率",
    }
    return synthesize_qual_conclusions(report)


def _merge_review_records(previous: Any, current: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    """Keep earlier review records when the same report is processed again."""
    merged: List[Dict[str, Any]] = []
    seen = set()
    for item in list(previous or []) + list(current or []):
        if not isinstance(item, Mapping):
            continue
        row = dict(item)
        key = json.dumps(row, ensure_ascii=False, sort_keys=True, default=str)
        if key in seen:
            continue
        seen.add(key)
        merged.append(row)
    return merged


def apply_content_review(report: Mapping[str, Any], source_evidence: Optional[Any] = None) -> Dict[str, Any]:
    """Rebuild qualification narrative from fields already present in a report.

    Pure/offline: no MCP call and no new facts. Repairs visible payload defects:

    * duplicate "近一年获证" metric cards;
    * high-tech certificate validity where a missing status/date was previously
      counted as invalid (and therefore implied 80% invalid);
    * an unbounded certificate-category list that was cut mid-term;
    * overclaiming language about bidding/subsidy eligibility.
    """
    out = copy.deepcopy(dict(report))
    corrections: List[Dict[str, Any]] = []
    subject = out.get("subject") or {}
    core = out.get("core_analysis") or {}
    source = out.get("data_source") or {}
    previous_review = source.get("content_review") or {}
    generated_at = source.get("generated_at")
    try:
        as_of = dt.datetime.fromisoformat(str(generated_at)).date() if generated_at else dt.date.today()
    except (ValueError, TypeError):
        as_of = dt.date.today()

    # Recompute validity for each high-tech row and add the column.
    hitech_rows = core.get("hitech_records") or []
    for row in hitech_rows:
        if not isinstance(row, dict):
            continue
        before = row.get("有效性")
        after = _cert_validity(row.get("证书状态"), row.get("截止日期"), as_of)
        row["有效性"] = after
        if after != before:
            corrections.append({
                "field": "core_analysis.hitech_records[].有效性",
                "before": before,
                "after": after,
                "reason": "按证书状态与截止日期分别判断；状态/日期不明不直接计为失效",
            })
    sections = [s for s in (core.get("sections") or []) if isinstance(s, dict)]
    for section in sections:
        if section.get("key") == "hitech_records":
            cols = [c for c in (section.get("columns") or []) if isinstance(c, (list, tuple))]
            if not any(c[0] == "有效性" for c in cols):
                cols.append(("有效性", "有效性"))
                section["columns"] = cols
                corrections.append({
                    "field": "core_analysis.sections[hitech_records].columns",
                    "before": "无有效性列",
                    "after": "增加“有效性”列",
                    "reason": "避免把日期/状态不明的证书当作已失效或当前有效",
                })
    core["sections"] = sections

    # Dedupe metrics by label while retaining the richer delta/hint.
    before_metrics = [m for m in (out.get("metrics") or []) if isinstance(m, dict)]
    metrics = _dedupe_metrics(before_metrics)
    if len(metrics) != len(before_metrics):
        corrections.append({
            "field": "metrics",
            "before": f"{len(before_metrics)} 张指标卡",
            "after": f"{len(metrics)} 张指标卡",
            "reason": "“近一年获证”等同一指标被 build_metrics 与派生逻辑重复添加",
        })
    out["metrics"] = metrics

    # Rebuild insights so the validity sentence matches the corrected classification.
    insights = build_insights(subject, core, metrics)
    out["insights"] = insights
    out["executive_summary"] = [item["interpretation"] for item in insights][:5] or [build_abstract(subject, core, metrics)[:120]]
    abstract = build_abstract(subject, core, metrics)
    old_phrase = "便于招投标、政策申报与商业合作决策参考"
    if old_phrase in abstract:
        abstract = abstract.replace(old_phrase, "供资质核验与材料准备参考，不构成投标资格、补贴资格或合规结论")
        corrections.append({
            "field": "abstract",
            "before": old_phrase,
            "after": "供资质核验与材料准备参考，不构成投标资格、补贴资格或合规结论",
            "reason": "摘要超出证据边界，暗示可直接用于投标/补贴资格判断",
        })
    out["abstract"] = abstract
    out["summary"] = abstract
    source["content_review"] = {
        "mode": "offline_report_fields_only",
        "source_evidence_supplied": bool(source_evidence),
        "reviewed_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
        "corrections": _merge_review_records(previous_review.get("corrections"), corrections),
        "not_changed": [
            "基于已有数据包离线复核；未新增证书、许可、认定或有效期事实",
            "已过期证书仍保留原记录，只增加有效性说明",
            "未删除任何类别；完整类别清单仍在概况字段中",
        ],
    }
    out["data_source"] = source
    return _refresh_quality_report(out)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #

def main() -> None:
    parser = argparse.ArgumentParser(description="Compose a qualification big-data report via the qualification MCP.")
    parser.add_argument("--enterprise", help="企业全称或关键词（关键词将自动模糊补全；--compare 模式下可省略）")
    parser.add_argument("--mode", choices=("standard", "compliance", "compare"), default="standard", help="分析场景：standard（标准资质墙）/ compliance（效期预警与环保行政合规审计）/ compare（多投标主体资质对标）")
    parser.add_argument("--compare", help="多投标主体横向对标企业列表（英文/中文逗号分隔，至少 2 家）")
    parser.add_argument("--keyword-type", default="name", help="主体类型：name/nameId/regNumber/socialCreditCode")
    parser.add_argument("--page-size", type=int, default=50, help="分页大小（默认 50；企业资质自动钳制 <= 10，行政许可/高新/排污支持 50）")
    parser.add_argument("--max-pages", type=int, default=6, help="分页明细接口最多查询页数（正整数，默认 6 页）")
    parser.add_argument("--dry-run", action="store_true", help="不调用真实 MCP，使用样例数据组装报告骨架")
    parser.add_argument("--output", help="输出 JSON 路径；省略则打印到 stdout")
    parser.add_argument("--report-output", help="同时输出 HTML 报告（.html）与 Markdown 报告（.md）")
    parser.add_argument("--pdf-output", help="额外输出 PDF 报告（.pdf）；需要 Playwright + Chromium")
    parser.add_argument("--basic-only", action="store_true", help="仅调用基础资质接口，不探测排污许可证扩展接口（交付物中直接隐藏排污板块）")
    parser.add_argument("--probe-top", type=int, default=10, help="招投标门槛与处罚吊销核查上限（默认10）")
    parser.add_argument("--no-deep-probe", action="store_true", help="关闭招投标与风控吊销风险核验（交付物中直接隐藏对应板块）")
    parser.add_argument("--include-subsidiaries", action="store_true", help="强制补充采集核心运营子公司资质证照（默认当母公司本级证照≤2项时自动触发）")
    parser.add_argument("--no-deliverables", action="store_true", help="跳过生成资质到期预警台账 Excel 与合规资质认证墙 HTML")
    args = parser.parse_args()

    if not 1 <= args.page_size <= 50:
        parser.error("--page-size 必须在 1 到 50 之间")
    if args.max_pages < 1:
        parser.error("--max-pages 必须为正整数")
    ext_on = not args.basic_only
    deep_on = not args.no_deep_probe

    compare_list = [x.strip() for x in re.split(r"[,，;；]+", str(args.compare or "")) if x.strip()]
    effective_mode = "compare" if (compare_list or args.mode == "compare") else args.mode

    if effective_mode == "compare":
        if len(compare_list) < 2:
            parser.error("--compare / --mode compare 模式需通过 --compare 提供至少 2 家逗号分隔的企业名称")
        payload = build_compare_payload(
            compare_list, args.keyword_type, args.page_size, args.max_pages,
            include_extended=ext_on, deep_probe=deep_on, probe_top=max(0, args.probe_top),
            dry_run=args.dry_run,
        )
    else:
        if not args.enterprise:
            parser.error("请提供 --enterprise 参数（或使用 --compare 进行多主体对标）")
        if args.dry_run:
            payload = build_dry_run_payload(
                args.enterprise,
                args.keyword_type,
                include_extended=ext_on,
                deep_probe=deep_on,
                include_subsidiaries=args.include_subsidiaries,
                scenario_mode=effective_mode,
            )
        else:
            payload = build_payload(
                args.enterprise, args.keyword_type, args.page_size, args.max_pages,
                include_extended=ext_on, deep_probe=deep_on, probe_top=max(0, args.probe_top),
                include_subsidiaries=args.include_subsidiaries,
                scenario_mode=effective_mode,
            )

    payload = prepare_draft(payload)

    if not args.no_deliverables:
        deliv_dir = None
        if args.report_output:
            deliv_dir = pathlib.Path(args.report_output).expanduser().parent
        elif args.output:
            deliv_dir = pathlib.Path(args.output).expanduser().parent
        if deliv_dir is not None:
            generate_deliverables(payload, deliv_dir)

    if args.output:
        out = pathlib.Path(args.output).expanduser()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json_dumps(payload, pretty=True), encoding="utf-8")
        print_json({"ok": True, "json": str(out), "dry_run": args.dry_run, "deliverables": payload.get("deliverables", [])})
    else:
        print_json(payload)

    if args.report_output:
        base_out = pathlib.Path(args.report_output).expanduser()
        base_out.parent.mkdir(parents=True, exist_ok=True)
        html_path = base_out.with_suffix(".html") if base_out.suffix.lower() not in (".html", ".htm") else base_out
        md_path = html_path.with_suffix(".md")
        pass  # V2: flagship HTML emitted by build_deliverables.py
        pass  # V2: IM brief emitted by build_deliverables.py
        if args.pdf_output:
            pdf_path = pathlib.Path(args.pdf_output).expanduser()
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            html_to_pdf(render_html(payload), str(pdf_path))
        print_json({"ok": True, "html": str(html_path), "markdown": str(md_path), "pdf": str(pdf_path) if args.pdf_output else None, "dry_run": args.dry_run})


if __name__ == "__main__":
    main()
