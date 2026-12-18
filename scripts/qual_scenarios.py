#!/usr/bin/env python3
"""Multi-scenario analytical models for qualification-skill.

Supports two empirically verified high-value scenarios beyond standard qualification wall:
  1. `compliance` — Certificate Expiry Warning & Environmental/Administrative Compliance Audit
  2. `compare`    — Multi-Bidder Qualification Admission Benchmark
"""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

from qual_expiry_model import build_qual_expiry_model
from qual_hygiene import summarize_hygiene
from risk_time_split import analyze_risk_bundle_dual
from v2_visual_kit import DOMAIN_REF_BASIS, sanitize_scope_copy

# --------------------------------------------------------------------------- #
# Scenario metadata & filename registry
# --------------------------------------------------------------------------- #

SCENARIO_META: Dict[str, Dict[str, str]] = {
    "standard": {
        "label": "企业合规资质与到期预警核查",
        "html_prefix": "企业合规资质认证墙",
        "xlsx_prefix": "企业合规资质与到期预警台账",
        "docx_prefix": "企业合规资质核查专报",
        "brief_prefix": "资质预警速报",
        "cover_tag": "企业合规资质与效期预警 · 专项核查报告",
    },
    "compliance": {
        "label": "证照效期预警与环保行政合规专项审计",
        "html_prefix": "证照效期预警与环保合规审计看板",
        "xlsx_prefix": "证照效期预警与合规审计台账",
        "docx_prefix": "证照有效期预警与合规审计专报",
        "brief_prefix": "证照效期与合规审计速报",
        "cover_tag": "证照效期预警与环保行政合规 · 专项审计报告",
    },
    "compare": {
        "label": "多投标主体资质准入横向对标",
        "html_prefix": "多投标主体资质准入对标看板",
        "xlsx_prefix": "多投标主体资质准入对标台账",
        "docx_prefix": "多投标主体资质准入对标专报",
        "brief_prefix": "多主体资质准入对标速报",
        "cover_tag": "多投标主体资质准入对标 · 专项评审报告",
    },
}


def resolve_scenario_mode(payload: Mapping[str, Any]) -> str:
    ds = payload.get("data_source") or {}
    core = payload.get("core_analysis") or {}
    raw = str(ds.get("scenario_mode") or core.get("scenario_mode") or "").strip().lower()
    if raw in SCENARIO_META:
        return raw
    if core.get("bidder_compare"):
        return "compare"
    if core.get("compliance_audit"):
        return "compliance"
    return "standard"


def get_scenario_meta(mode: str) -> Dict[str, str]:
    return dict(SCENARIO_META.get(mode, SCENARIO_META["standard"]))


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #

_CN_SHORT_RE = re.compile(r"^中国建筑第([一二三四五六七八九十]+)工程局(?:有限公司|有限责任公司)?$")


def short_entity_name(name: str) -> str:
    s = str(name or "").strip()
    m = _CN_SHORT_RE.match(s)
    if m:
        return f"中建{m.group(1)}局"
    if len(s) <= 8:
        return s
    s2 = re.sub(r"^(?:深圳|上海|北京|杭州|浙江|广州|江苏|合肥|成都|武汉|中国)", "", s)
    for suf in (
        "生物医疗电子股份有限公司",
        "工程局有限公司",
        "医疗科技股份有限公司",
        "技术股份有限公司",
        "科技股份有限公司",
        "股份有限公司",
        "集团有限公司",
        "有限责任公司",
        "有限公司",
    ):
        if s2.endswith(suf) and len(s2) - len(suf) >= 2:
            return s2[: -len(suf)]
        if s.endswith(suf) and len(s) - len(suf) >= 2:
            return s[: -len(suf)]
    return s[:10]


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _to_int(v: Any) -> int:
    if isinstance(v, bool):
        return 0
    if isinstance(v, (int, float)):
        return int(v)
    if isinstance(v, str):
        m = re.search(r"-?\d+", v.replace(",", ""))
        if m:
            try:
                return int(m.group(0))
            except ValueError:
                return 0
    return 0


def _build_formal_caliber(
    *,
    target: str,
    data_scope: str,
    attention_points: Sequence[str],
    products: Sequence[str],
) -> Dict[str, Any]:
    pts = [sanitize_scope_copy(p).strip() for p in attention_points if str(p or "").strip()]
    if not pts:
        pts = [
            "公开性边界：本报告基于公开登记与行业主管部门公示数据形成，未公开受理回执与内部换证台账需结合原件核验。",
            "有效期分层口径：按「已过期 / 90天内临期 / 91至180天内到期 / 有效在期 / 长期有效 / 未披露到期日」六类分层，9999-12-31/2099-12-31 自动归一为「长期有效」。",
            "按最近12个月与较早记录列示行政处罚，严重违法失信按当前在列及历史移出状态列示。",
            "适用场景：用于招投标资格预审、供应商准入与证照续期预警，正式签约或申报前请复核原件扫描件与最新公示。",
        ]
    return {
        "match_target": target,
        "data_scope": sanitize_scope_copy(data_scope),
        "reference_basis": DOMAIN_REF_BASIS,
        "attention_points": pts,
        "attention_text": " ".join(f"{i}. {pt}" for i, pt in enumerate(pts, start=1)),
        "products": list(products),
    }


# --------------------------------------------------------------------------- #
# Scenario 1: Certificate Expiry Warning & Environmental/Administrative Compliance Audit (`compliance`)
# --------------------------------------------------------------------------- #

_ENV_AND_CORE_KEYWORDS = (
    "排污", "排水", "环保", "环境", "辐射", "危废", "固废", "污水", "排放", "节能",
    "医疗器械", "药品", "生产许可", "经营许可", "特种设备", "安全生产", "施工许可", "消防", "计量",
)


def build_compliance_audit_model(payload: Mapping[str, Any]) -> Dict[str, Any]:
    """Build deep Compliance Audit model from a fully collected single-enterprise payload."""
    subj = payload.get("subject") or {}
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    canon = _s(subj.get("enterprise") or subj.get("match_raw"), "目标企业")
    is_dry = bool(ds.get("dry_run"))

    qm = core.get("qual_expiry") if isinstance(core.get("qual_expiry"), Mapping) else build_qual_expiry_model(payload, dry_run=is_dry)
    ec = dict(qm.get("expiry_counts") or {})
    certs = [dict(c) for c in (qm.get("unified_certs") or []) if isinstance(c, Mapping)]
    ht_chk = dict(qm.get("hitech_renewal_check") or {})
    cert_profile = dict(qm.get("cert_profile") or {})
    raw_risk = core.get("raw_risk") if isinstance(core.get("raw_risk"), Mapping) else {}
    dual = payload.get("risk_dual_track") if isinstance(payload.get("risk_dual_track"), Mapping) else {}

    # 1. Urgent renewal queue (unrenewed expired + 90d + 180d)
    urgent_certs: List[Dict[str, Any]] = []
    for c in certs:
        st = str(c.get("alert_status") or "")
        if (st == "已过期" and not c.get("superseded")) or st in ("90天内临期", "91至180天内到期"):
            priority = "P0 紧急处置" if (st == "已过期" or (st == "90天内临期" and isinstance(c.get("days_left"), int) and c["days_left"] <= 30)) else (
                "P1 近期续办" if st == "90天内临期" else "P2 季度规划"
            )
            urgent_certs.append({**c, "priority": priority})

    # 2. Environmental & Mandatory Core Licenses Audit
    env_core_permits: List[Dict[str, Any]] = []
    for c in certs:
        if c.get("kind") == "排污许可证" or any(k in str(c.get("name") or "") for k in _ENV_AND_CORE_KEYWORDS):
            env_core_permits.append(c)

    # 3. License category breakdown (by fileName/事项 top 10)
    lic_type_counter: Dict[str, Dict[str, Any]] = {}
    for c in certs:
        if c.get("kind") != "行政许可":
            continue
        nm = _s(c.get("name"), "其他行政许可")
        slot = lic_type_counter.setdefault(nm, {"name": nm, "total": 0, "valid_or_lt": 0, "expiring": 0, "expired": 0})
        slot["total"] += 1
        st = str(c.get("alert_status") or "")
        if st in ("有效在期", "长期有效"):
            slot["valid_or_lt"] += 1
        elif st in ("90天内临期", "91至180天内到期"):
            slot["expiring"] += 1
        elif st == "已过期":
            slot["expired"] += 1
    license_category_summary = sorted(lic_type_counter.values(), key=lambda x: (-x["total"], x["name"]))[:12]

    # 4. High-tech & Honor continuity timeline
    hitech_audit_rows: List[Dict[str, Any]] = []
    for h in (core.get("hitech_records") or []):
        if isinstance(h, Mapping):
            hitech_audit_rows.append({
                "来源维度": "高新技术企业认证库",
                "资质名称": _s(h.get("资质类别"), "高新技术企业"),
                "编号/级别": _s(h.get("证书编号")),
                "认定机构": _s(h.get("发证机构")),
                "生效/颁证日": _s(h.get("颁证日期")),
                "截止日期": _s(h.get("截止日期")),
                "状态判定": _s(h.get("证书状态")) + " / " + _s(h.get("有效性")),
            })
    for hr in (core.get("honor_records") or []):
        if isinstance(hr, Mapping):
            hitech_audit_rows.append({
                "来源维度": "荣誉资质公示库",
                "资质名称": _s(hr.get("资质类型")),
                "编号/级别": _s(hr.get("资质级别")),
                "认定机构": _s(hr.get("认定机关")),
                "生效/颁证日": _s(hr.get("生效日期") or hr.get("发布日期")),
                "截止日期": _s(hr.get("截止日期") or hr.get("有效期")),
                "状态判定": "交叉核对参考",
            })

    # 5. Bidding eligibility correlation
    bid_total = _to_int(raw_risk.get("bid_total"))
    bid_recs = [b for b in (raw_risk.get("bidding_records") or []) if isinstance(b, Mapping)]
    win_cnt = sum(1 for b in bid_recs if "中标" in str(b.get("role") or "") or "中标" in str(b.get("infoType") or ""))
    tender_cnt = sum(1 for b in bid_recs if "招标" in str(b.get("role") or "") or "采购" in str(b.get("infoType") or ""))
    subj_counter: Dict[str, int] = {}
    reg_counter: Dict[str, int] = {}
    for b in bid_recs:
        for sm in (b.get("subjectMatterList") or []):
            t = _s(sm, "")
            if t and t != "-":
                subj_counter[t] = subj_counter.get(t, 0) + 1
        pr = b.get("projectRegion")
        if isinstance(pr, Mapping) and pr.get("province"):
            pv = _s(pr.get("province"))
            reg_counter[pv] = reg_counter.get(pv, 0) + 1
    top_subjects = [k for k, _ in sorted(subj_counter.items(), key=lambda x: -x[1])[:6]]
    top_regions = [k for k, _ in sorted(reg_counter.items(), key=lambda x: -x[1])[:6]]

    pen_records = [p for p in (raw_risk.get("penalty_records") or []) if isinstance(p, Mapping)]
    ser_records = [s for s in (raw_risk.get("serious_records") or []) if isinstance(s, Mapping)]
    pen_dim = (dual.get("dimensions") or {}).get("penalties") if isinstance(dual.get("dimensions"), Mapping) else {}
    pen_cur = _to_int((pen_dim or {}).get("current"))
    pen_hist = _to_int((pen_dim or {}).get("historical"))
    sv_dim = (dual.get("dimensions") or {}).get("serious_violations") if isinstance(dual.get("dimensions"), Mapping) else {}
    sv_cur = _to_int((sv_dim or {}).get("current"))

    if sv_cur > 0:
        bid_verdict = "须核查准入限制（存在在列严重违法失信记录）"
    elif pen_cur > 0 and (ec.get("expired_active", 0) > 0 or ec.get("expiring_90d", 0) > 0):
        bid_verdict = "须核查处罚影响及续证（近12个月有行政处罚，并有重要证照即将到期或已过期未见续证）"
    elif ht_chk.get("severity") == "高关注" or ec.get("expiring_90d", 0) > 0:
        bid_verdict = "须核验续证回执（高新技术企业认定已过期或重要许可在90天内到期）"
    else:
        bid_verdict = "按项目要求核验投标资格"

    bidding_correlation = {
        "bid_total": bid_total,
        "sample_count": len(bid_recs),
        "sample_win_count": win_cnt,
        "sample_tender_count": tender_cnt,
        "top_subjects": top_subjects,
        "top_regions": top_regions,
        "recent_bids": [
            {
                "日期": _s(b.get("publishDate"))[:10],
                "角色": _s(b.get("role") or b.get("infoType")),
                "地区": _s((b.get("projectRegion") or {}).get("province") if isinstance(b.get("projectRegion"), Mapping) else "-"),
                "标的物": "、".join(_s(x) for x in (b.get("subjectMatterList") or [])[:3]) or "-",
                "项目标题": _s(b.get("title"))[:72],
            }
            for b in bid_recs[:8]
        ],
        "eligibility_verdict": bid_verdict,
    }

    # 6. Executive Highlights (4 cards)
    pol_recs = [p for p in (core.get("pollution_records") or []) if isinstance(p, Mapping)]
    pol_valid = sum(1 for c in certs if c.get("kind") == "排污许可证" and c.get("alert_status") in ("有效在期", "长期有效"))
    ent_total = len(core.get("enterprise_records") or [])
    lic_total_fetched = len(core.get("license_records") or [])
    pag = ds.get("pagination") if isinstance(ds.get("pagination"), Mapping) else {}
    lic_up_total = _to_int(((pag.get("行政许可") or {}) if isinstance(pag.get("行政许可"), Mapping) else {}).get("upstream_total")) or lic_total_fetched
    ent_up_total = _to_int(((pag.get("企业资质") or {}) if isinstance(pag.get("企业资质"), Mapping) else {}).get("upstream_total")) or ent_total

    seen_90: set[str] = set()
    u90_parts: List[str] = []
    for c in urgent_certs:
        if c.get("alert_status") != "90天内临期":
            continue
        nm = str(c.get("name") or "")[:24]
        if nm in seen_90:
            continue
        seen_90.add(nm)
        u90_parts.append(f"「{nm}」({c['expire_date']}/剩{c['days_left']}天)")
        if len(u90_parts) >= 3:
            break
    urgent_90_names = "、".join(u90_parts)

    exec_cards: List[Dict[str, str]] = [
        {
            "tone": "warn" if ht_chk.get("severity") in ("高关注", "中关注") else "ok",
            "tag": "高企续期核查",
            "title": str(ht_chk.get("status") or "高新技术企业认定核查"),
            "body": str(ht_chk.get("summary") or "已完成高新技术企业认定与荣誉库交叉核对。") + " 建议：" + str(ht_chk.get("action") or "核验原件。"),
        },
        {
            "tone": "warn" if (ec.get("expired_active", 0) > 0 or ec.get("expiring_90d", 0) > 0) else "ok",
            "tag": "证照有效期分类",
            "title": f"已过期未见续证 {ec.get('expired_active', 0)} 项 · 90天临期 {ec.get('expiring_90d', 0)} 项 · 91至180天内到期 {ec.get('expiring_180d', 0)} 项",
            "body": (
                f"本次核查的 {len(certs)} 项证照中，有效在期 {ec.get('valid', 0)} 项、长期有效 {ec.get('long_term', 0)} 项，"
                f"90天内临期 {ec.get('expiring_90d', 0)} 项、91至180天内到期 {ec.get('expiring_180d', 0)} 项，"
                f"已过期未见续证 {ec.get('expired_active', 0)} 项（另有历史换证旧批 {ec.get('expired_superseded', 0)} 项）。"
                + (f"优先查验的证照包括 {urgent_90_names}。" if urgent_90_names else "建议按到期日期核对原件和续证受理回执。")
            ),
        },
        {
            "tone": "warn" if (pen_cur > 0 or sv_cur > 0) else "ok",
            "tag": "排污许可与处罚记录",
            "title": f"排污许可 {len(pol_recs)} 张（有效 {pol_valid} 张）｜近12月处罚 {pen_cur} 条 / 历史 {pen_hist} 条",
            "body": (
                f"取得排污许可证记录 {len(pol_recs)} 张（有效在期 {pol_valid} 张）；"
                f"公开行政处罚及严重违法失信记录中，当前存续/近12个月新增行政处罚 {pen_cur} 条、在列严重违法 {sv_cur} 条，"
                f"12个月前历史处罚 {pen_hist} 条（{dual.get('verdict') or '处罚核查结果待确认'}）。"
            ),
        },
        {
            "tone": "navy" if bid_total > 0 else "accent",
            "tag": "招投标适配研判",
            "title": f"关联招投标 {bid_total:,} 条 · {bid_verdict.split('（')[0]}",
            "body": (
                f"企业总公开证书 {cert_profile.get('证书总数', '-')} 项（近一年新获 {cert_profile.get('近一年获证数量', '-')} 项），"
                f"已全量采集企业资质 {ent_total}/{ent_up_total} 项、行政许可样本 {lic_total_fetched}/{lic_up_total} 项。"
                f"主体关联招投标 {bid_total:,} 条"
                + (f"（近期核心标的：{'、'.join(top_subjects[:4])}）" if top_subjects else "")
                + f"；准入建议：{bid_verdict}。"
            ),
        },
    ]

    caliber_formal = _build_formal_caliber(
        target=canon,
        data_scope=(
            f"针对「{canon}」执行证照效期预警与环保行政合规专项审计：覆盖证书总概况（总量 {cert_profile.get('证书总数', '-')} 项）、"
            f"企业资质（{ent_total}/{ent_up_total} 项）、行政许可（{lic_total_fetched}/{lic_up_total} 项）、"
            f"高新技术企业认证（{len(core.get('hitech_records') or [])} 条）、排污许可证（{len(pol_recs)} 条）、"
            f"荣誉资质（{len(core.get('honor_records') or [])} 条），并关联招投标记录（总量 {bid_total:,} 条）及行政处罚和严重违法失信记录。"
        ),
        attention_points=[
            "公开性边界：公开证照库与发证主管部门公示间可能存在换证公示时滞（如高企复审、医疗器械延续注册），已过期/临期记录须向主体索取受理回执或最新电子证照核验。",
            "五档效期与长期许可归一：统一划分为「已过期 / 90天内临期 / 91至180天内到期 / 有效在期 / 长期有效 / 未披露到期日」，9999-12-31 与 2099-12-31 已自动归一为「长期有效」。有后续证书的历史记录单独列示。",
            "行政许可分页口径：当主体历史行政许可总量较大时（如超 300 条），台账优先覆盖最新分页样本并列明样本量/上游总量，核心行业准入许可建议对照发证机关官网做全量原件抽查。",
            "分别列出当前存续及近12个月新增的处罚、较早的处罚记录。涉及投标禁入或资质吊销时，核对处罚决定及招标条款。",
        ],
        products=[p.get("name") for p in (ds.get("products") or []) if isinstance(p, Mapping) and p.get("name")],
    )

    kpis = [
        {"label": "公开证书总量", "value": f"{cert_profile.get('证书总数', len(certs))} 项", "hint": f"近一年新获 {cert_profile.get('近一年获证数量', '-')} 项", "tone": "navy"},
        {"label": "已过期未见续证 / 历史旧批", "value": f"{ec.get('expired_active', 0)} / {ec.get('expired_superseded', 0)}", "hint": f"已过期合计 {ec.get('expired', 0)} 项", "tone": "red"},
        {"label": "90天临期 / 91至180天内到期", "value": f"{ec.get('expiring_90d', 0)} / {ec.get('expiring_180d', 0)}", "hint": "近半年需重点跟进续办", "tone": "amber"},
        {"label": "有效在期 / 长期有效", "value": f"{ec.get('valid', 0)} / {ec.get('long_term', 0)}", "hint": f"有效合计 {ec.get('valid_total', 0)} 项", "tone": "green"},
        {"label": "排污许可 / 高企状态", "value": f"{pol_valid}/{len(pol_recs)} 张 · {'过期' if ht_chk.get('severity') == '高关注' else ('有效' if ht_chk.get('has_hitech') else '无')}", "hint": ht_chk.get("latest_expire_date", "-"), "tone": "sky"},
        {"label": "近12月处罚 / 招投标", "value": f"{pen_cur} 条 / {bid_total:,} 条", "hint": f"历史处罚 {pen_hist} 条 · 严重违法 {sv_cur} 条", "tone": "red" if (pen_cur > 0 or sv_cur > 0) else "green"},
    ]

    return {
        "scenario_mode": "compliance",
        "subject_name": canon,
        "as_of": qm.get("as_of") or dt.date.today().isoformat(),
        "dry_run": is_dry,
        "kpis": kpis,
        "executive_highlights": exec_cards,
        "qual_expiry": qm,
        "hitech_renewal_check": ht_chk,
        "urgent_certs": urgent_certs,
        "env_core_permits": env_core_permits,
        "license_category_summary": license_category_summary,
        "hitech_audit_rows": hitech_audit_rows,
        "bidding_correlation": bidding_correlation,
        "risk_dual_track": dict(dual),
        "penalty_records": pen_records,
        "serious_records": ser_records,
        "caliber_formal": caliber_formal,
        "data_hygiene": dict(ds.get("data_hygiene") or {}),
    }


# --------------------------------------------------------------------------- #
# Scenario 2: Multi-Bidder Qualification Admission Benchmark (`compare`)
# --------------------------------------------------------------------------- #

def build_bidder_compare_model(
    entity_payloads: Sequence[Mapping[str, Any]],
    *,
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Build Multi-Bidder Qualification Admission Benchmark from 2-5 collected entity payloads."""
    as_of = dt.date.today().isoformat()
    bidders: List[Dict[str, Any]] = []
    all_certs: List[Dict[str, Any]] = []
    all_hygiene_audits: List[Dict[str, Any]] = []
    all_penalties_tagged: List[Dict[str, Any]] = []
    combined_current_risks: List[Dict[str, Any]] = []
    combined_historical_risks: List[Dict[str, Any]] = []
    cert_type_sets: Dict[str, set[str]] = {}

    for ep in entity_payloads:
        subj = ep.get("subject") or {}
        core = ep.get("core_analysis") or {}
        ds = ep.get("data_source") or {}
        name = _s(subj.get("enterprise") or subj.get("match_raw"), "目标主体")
        sname = short_entity_name(name)
        qm = core.get("qual_expiry") if isinstance(core.get("qual_expiry"), Mapping) else build_qual_expiry_model(ep, dry_run=dry_run)
        ec = dict(qm.get("expiry_counts") or {})
        ht_chk = dict(qm.get("hitech_renewal_check") or {})
        prof = dict(qm.get("cert_profile") or {})
        raw_risk = core.get("raw_risk") if isinstance(core.get("raw_risk"), Mapping) else {}
        dual = ep.get("risk_dual_track") if isinstance(ep.get("risk_dual_track"), Mapping) else {}
        as_of = qm.get("as_of") or as_of

        # Hygiene audits aggregation
        hyg = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}
        for a in (hyg.get("datasets") or []):
            if isinstance(a, Mapping):
                all_hygiene_audits.append({**dict(a), "dataset": f"{sname}·{a.get('dataset', '资质')}"})

        # Cert types from profile
        raw_types = str(prof.get("涵盖证书类别") or "")
        ctypes = {t.strip() for t in raw_types.split("、") if t.strip() and t.strip() != "-"}
        cert_type_sets[sname] = ctypes

        # Tag unified certs with bidder name
        for c in (qm.get("unified_certs") or []):
            if isinstance(c, Mapping):
                all_certs.append({**dict(c), "entity_group": sname, "bidder_full": name})

        pen_recs = [dict(p) for p in (raw_risk.get("penalty_records") or []) if isinstance(p, Mapping)]
        ser_recs = [dict(s) for s in (raw_risk.get("serious_records") or []) if isinstance(s, Mapping)]
        pen_dim = (dual.get("dimensions") or {}).get("penalties") if isinstance(dual.get("dimensions"), Mapping) else {}
        sv_dim = (dual.get("dimensions") or {}).get("serious_violations") if isinstance(dual.get("dimensions"), Mapping) else {}
        pen_cur = _to_int((pen_dim or {}).get("current"))
        pen_hist = _to_int((pen_dim or {}).get("historical"))
        sv_cur = _to_int((sv_dim or {}).get("current"))
        sv_hist = _to_int((sv_dim or {}).get("historical"))
        cutoff = str(dual.get("cutoff_date") or "")

        for p in pen_recs:
            d_str = _s(p.get("punishDecisionDate"))[:10]
            track = "当前/近12个月新增" if (cutoff and d_str >= cutoff) else "历史/12个月前"
            all_penalties_tagged.append({
                "主体简称": sname,
                "主体全称": name,
                "时效轨道": track,
                "处罚决定日": d_str,
                "违法类型": _s(p.get("punishType")),
                "执法机关": _s(p.get("punishAuthority")),
                "文书号": _s(p.get("punishId")),
                "处罚摘要": _s(p.get("punishContent"))[:130],
            })
        for ci in (dual.get("current_items") or []):
            if isinstance(ci, Mapping):
                combined_current_risks.append({
                    **dict(ci),
                    "category": f"【{sname}】{ci.get('category', '')}",
                })
        for hi in (dual.get("historical_items") or []):
            if isinstance(hi, Mapping):
                combined_historical_risks.append({
                    **dict(hi),
                    "category": f"【{sname}】{hi.get('category', '')}",
                })

        profile_total = _to_int(prof.get("证书总数"))
        recent_year = _to_int(prof.get("近一年获证数量"))
        ent_cnt = len(core.get("enterprise_records") or [])
        lic_cnt = len(core.get("license_records") or [])
        ht_cnt = len(core.get("hitech_records") or [])
        pol_cnt = len(core.get("pollution_records") or [])
        hon_cnt = len(core.get("honor_records") or [])
        bid_total = _to_int(raw_risk.get("bid_total"))

        ht_valid = bool(ht_chk.get("has_hitech") and ht_chk.get("severity") == "合规有效")
        ht_label = (
            f"有效至 {ht_chk.get('latest_expire_date')}" if ht_valid else (
                f"已过期({ht_chk.get('latest_expire_date')})" if ht_chk.get("has_hitech") else "未见记录"
            )
        )
        pol_valid = sum(
            1 for c in (qm.get("unified_certs") or [])
            if isinstance(c, Mapping) and c.get("kind") == "排污许可证" and c.get("alert_status") in ("有效在期", "长期有效")
        )

        # Cleanliness score (absolute compliance rubric 0-100)
        clean_score = max(0, 100 - sv_cur * 60 - pen_cur * 18 - pen_hist * 6 - min(20, _to_int(ec.get("expired_active")) * 2))

        bidders.append({
            "name": name,
            "short_name": sname,
            "profile_total": profile_total,
            "recent_year": recent_year,
            "cert_type_count": len(ctypes),
            "first_cert_date": _s(prof.get("初次获证日期")),
            "last_cert_date": _s(prof.get("最近获证日期")),
            "enterprise_count": ent_cnt,
            "license_count": lic_cnt,
            "hitech_count": ht_cnt,
            "hitech_valid": ht_valid,
            "hitech_status": ht_label,
            "pollution_count": pol_cnt,
            "pollution_valid": pol_valid,
            "honor_count": hon_cnt,
            "bid_total": bid_total,
            "tracked_total": len(qm.get("unified_certs") or []),
            "expired_total": _to_int(ec.get("expired")),
            "expired_active": _to_int(ec.get("expired_active")),
            "expired_superseded": _to_int(ec.get("expired_superseded")),
            "expiring_90d": _to_int(ec.get("expiring_90d")),
            "expiring_180d": _to_int(ec.get("expiring_180d")),
            "valid_count": _to_int(ec.get("valid")),
            "long_term_count": _to_int(ec.get("long_term")),
            "valid_total": _to_int(ec.get("valid_total")),
            "unknown_date": _to_int(ec.get("unknown_date")),
            "penalty_total": _to_int(raw_risk.get("penalty_count")),
            "penalty_current_12m": pen_cur,
            "penalty_historical": pen_hist,
            "serious_current": sv_cur,
            "serious_historical": sv_hist,
            "risk_verdict": _s(dual.get("verdict"), "未取得处罚核查结果"),
            "clean_score": clean_score,
            "cert_types": sorted(ctypes),
        })

    # Compute 5-dimension relative radar scores across bidders
    max_vol = max([b["profile_total"] + b["cert_type_count"] * 5 for b in bidders] or [1])
    max_perm = max([b["valid_total"] + b["pollution_valid"] * 3 + b["license_count"] for b in bidders] or [1])
    max_tech = max([b["enterprise_count"] * 2 + b["honor_count"] * 2 + (25 if b["hitech_valid"] else b["hitech_count"] * 2) for b in bidders] or [1])
    max_bid = max([b["bid_total"] for b in bidders] or [1])

    radar_series: List[Dict[str, Any]] = []
    for b in bidders:
        s_vol = round((b["profile_total"] + b["cert_type_count"] * 5) / max(1, max_vol) * 100, 1)
        s_perm = round((b["valid_total"] + b["pollution_valid"] * 3 + b["license_count"]) / max(1, max_perm) * 100, 1)
        s_tech = round((b["enterprise_count"] * 2 + b["honor_count"] * 2 + (25 if b["hitech_valid"] else b["hitech_count"] * 2)) / max(1, max_tech) * 100, 1)
        s_bid = round(b["bid_total"] / max(1, max_bid) * 100, 1)
        s_clean = float(b["clean_score"])
        b["radar_scores"] = {
            "资质体量与广度": s_vol,
            "行业与环保许可": s_perm,
            "科创高新荣誉": s_tech,
            "招采市场活跃度": s_bid,
            "监管处罚清洁度": s_clean,
        }
        b["composite_score"] = round(s_vol * 0.25 + s_perm * 0.20 + s_tech * 0.20 + s_bid * 0.15 + s_clean * 0.20, 1)
        radar_series.append({
            "name": b["short_name"],
            "value": [s_vol, s_perm, s_tech, s_bid, s_clean],
        })

    # Shared vs Exclusive certificate types
    all_sets = [cert_type_sets.get(b["short_name"], set()) for b in bidders]
    shared_types = sorted(set.intersection(*all_sets)) if all_sets else []
    exclusive_by_bidder: List[Dict[str, Any]] = []
    for b in bidders:
        sn = b["short_name"]
        others = set().union(*(cert_type_sets.get(o["short_name"], set()) for o in bidders if o["short_name"] != sn))
        uniq = sorted(cert_type_sets.get(sn, set()) - others)
        exclusive_by_bidder.append({
            "short_name": sn,
            "name": b["name"],
            "total_types": len(cert_type_sets.get(sn, set())),
            "shared_count": len(shared_types),
            "exclusive_count": len(uniq),
            "exclusive_types": uniq,
            "exclusive_preview": "、".join(uniq[:14]) + (f" 等共 {len(uniq)} 类" if len(uniq) > 14 else "") if uniq else "无独有证书类别",
        })

    # Combined dual-track summary for top-level rendering
    cutoff_dt = (dt.date.today() - dt.timedelta(days=365)).isoformat()
    cur_rec_sum = sum(max(1, _to_int(x.get("count"))) for x in combined_current_risks)
    hist_rec_sum = sum(max(1, _to_int(x.get("count"))) for x in combined_historical_risks)
    if combined_current_risks:
        comb_verdict = f"各候选合计有 {cur_rec_sum} 条当前存续或近12个月新增处罚记录。按企业核对处罚内容和处理进展。"
    elif combined_historical_risks:
        comb_verdict = f"公开记录中未见近12个月新增处罚，有 {hist_rec_sum} 条12个月以前的处罚记录。"
    else:
        comb_verdict = "各候选已查询的公开记录中未见行政处罚或严重违法失信。"
    combined_dual = {
        "cutoff_date": cutoff_dt,
        "months": 12,
        "verdict": comb_verdict,
        "current_count": len(combined_current_risks),
        "historical_count": len(combined_historical_risks),
        "current_items": combined_current_risks,
        "historical_items": combined_historical_risks,
    }

    # Sort bidders by composite score for executive highlights
    ranked = sorted(bidders, key=lambda x: (-x["composite_score"], -x["profile_total"]))
    leader = ranked[0] if ranked else {}
    runner = ranked[1] if len(ranked) > 1 else {}
    cleanest = max(bidders, key=lambda x: (x["clean_score"], -x["penalty_current_12m"], x["valid_total"])) if bidders else {}

    subject_display = " vs ".join(b["short_name"] for b in bidders)
    hygiene_combined = summarize_hygiene(all_hygiene_audits)

    exec_cards: List[Dict[str, str]] = []
    if leader and runner:
        exec_cards.append({
            "tone": "ok",
            "tag": "综合参考得分",
            "title": f"「{leader['short_name']}」综合参考得分约 {leader['composite_score']} 分",
            "body": (
                f"「{leader['short_name']}」公开证书总量 {leader['profile_total']:,} 项（近一年新获 {leader['recent_year']} 项，覆盖 {leader['cert_type_count']} 类），"
                f"企业资质 {leader['enterprise_count']} 项、有效排污许可 {leader['pollution_valid']} 张、高企状态「{leader['hitech_status']}」、招投标 {leader['bid_total']:,} 条；"
                f"对照「{runner['short_name']}」证书总量 {runner['profile_total']:,} 项（近一年新获 {runner['recent_year']} 项，覆盖 {runner['cert_type_count']} 类，招投标 {runner['bid_total']:,} 条）。"
            ),
        })
    exec_cards.append({
        "tone": "navy",
        "tag": "证照类别差异",
        "title": f"各候选共同持有 {len(shared_types)} 类证照",
        "body": (
            f"各方共同覆盖 {'、'.join(shared_types[:6])}{' 等' if len(shared_types) > 6 else ''}共 {len(shared_types)} 类基础资质；"
            + "；".join(
                f"「{ex['short_name']}」独有 {ex['exclusive_count']} 类（{'、'.join(ex['exclusive_types'][:5]) or '无'}）"
                for ex in exclusive_by_bidder
            )
            + "。建议按项目强制资质条款逐项核验。"
        ),
    })
    exec_cards.append({
        "tone": "warn" if any(b["penalty_current_12m"] > 0 or b["serious_current"] > 0 for b in bidders) else "ok",
        "tag": "处罚时效对比",
        "title": "各候选的近期与历史处罚记录：" + " vs ".join(
            f"{b['short_name']}(近12月{b['penalty_current_12m']}条/历史{b['penalty_historical']}条)" for b in bidders
        ),
        "body": (
            "；".join(
                f"「{b['short_name']}」近12个月新增处罚 {b['penalty_current_12m']} 条、12个月前历史 {b['penalty_historical']} 条、严重违法 {b['serious_current']} 条（处罚与证照参考分约 {b['clean_score']} 分）"
                for b in bidders
            )
            + f"。处罚与证照参考分最高为「{cleanest.get('short_name', '-')}」。近12个月收到处罚的企业，需按处罚决定和招标文件核查是否扣分或限制投标。"
        ),
    })
    exec_cards.append({
        "tone": "accent",
        "tag": "效期与续证对比",
        "title": "有效证照与过期风险结构对照",
        "body": (
            "；".join(
                f"「{b['short_name']}」有效在期/长期有效共 {b['valid_total']} 项（其中长期有效 {b['long_term_count']} 项），已过期未见续证 {b['expired_active']} 项、90天临期 {b['expiring_90d']} 项"
                for b in bidders
            )
            + "。资格预审时，按招标文件核验证照种类、有效期及持证主体。"
        ),
    })

    caliber_formal = _build_formal_caliber(
        target=subject_display,
        data_scope=(
            f"对 {len(bidders)} 家投标候选主体（{'、'.join(b['name'] for b in bidders)}）按统一查询条件比较资质和处罚记录："
            "覆盖证书概况、全量企业资质、行政许可、高新技术企业认证、排污许可证、荣誉资质、招投标记录及行政处罚与严重违法失信记录。"
        ),
        attention_points=[
            "主体级独立口径：各候选主体均按自身法定全称独立拉取公开证照，母公司与下属子公司/工程局持证不互相替代，评标须以实际投标法人主体为准。",
            "前四项得分以候选中的最高值为基准换算，处罚与证照参考分按统一规则扣分。得分供本次候选比较。",
            "证书类别对照：共同资质与独有资质基于公开证书概况 `certTypeList` 对比生成，涉及强制准入资质（如施工总承包特级/一级、安许证）须现场查验原件等级与有效期。",
            "分别列出近12个月新增处罚、12个月以前的记录及当前在列的严重违法失信情况。",
        ],
        products=["资质证书概况", "企业资质", "行政许可", "高新技术企业认证", "排污许可证", "荣誉资质", "招投标信息", "行政处罚", "严重违法失信"],
    )

    kpis = [
        {"label": "对标投标主体", "value": f"{len(bidders)} 家", "hint": subject_display, "tone": "navy"},
        {"label": "综合资质领先", "value": str(leader.get("short_name") or "-"), "hint": f"证书总量 {leader.get('profile_total', 0):,} 项 · 相对分约 {leader.get('composite_score', 0)}", "tone": "green"},
        {"label": "共同持有资质类别", "value": f"{len(shared_types)} 类", "hint": "各方均具备的基础资质交集", "tone": "sky"},
        {"label": "证照记录数合计", "value": f"{len(all_certs)} 项", "hint": "覆盖五档效期倒计时台账", "tone": "navy"},
        {"label": "近12月新增处罚合计", "value": f"{sum(b['penalty_current_12m'] for b in bidders)} 条", "hint": f"12个月前历史 {sum(b['penalty_historical'] for b in bidders)} 条", "tone": "red" if sum(b["penalty_current_12m"] for b in bidders) > 0 else "green"},
        {"label": "处罚与证照参考分最高", "value": str(cleanest.get("short_name") or "-"), "hint": f"参考分约 {cleanest.get('clean_score', 0)} 分（近12月处罚 {cleanest.get('penalty_current_12m', 0)} 条）", "tone": "green"},
    ]

    return {
        "scenario_mode": "compare",
        "subject_name": subject_display,
        "enterprise_names": [b["name"] for b in bidders],
        "as_of": as_of,
        "dry_run": dry_run,
        "kpis": kpis,
        "executive_highlights": exec_cards,
        "bidders": bidders,
        "radar_indicators": [
            {"name": "资质体量与广度", "max": 100},
            {"name": "行业与环保许可", "max": 100},
            {"name": "科创高新荣誉", "max": 100},
            {"name": "招采市场活跃度", "max": 100},
            {"name": "处罚与证照参考分", "max": 100},
        ],
        "radar_series": radar_series,
        "shared_cert_types": shared_types,
        "exclusive_by_bidder": exclusive_by_bidder,
        "unified_certs": all_certs,
        "penalty_comparison": all_penalties_tagged,
        "risk_dual_track": combined_dual,
        "caliber_formal": caliber_formal,
        "data_hygiene": hygiene_combined,
    }
