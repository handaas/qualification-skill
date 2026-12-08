#!/usr/bin/env python3
"""Enterprise Qualification Expiry & Compliance Alert model for qualification-skill."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Optional


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    t = " ".join(str(v).split())
    return t or default


def _parse_date(v: Any) -> Optional[dt.date]:
    s = _s(v, "")
    if not s or s == "-":
        return None
    m = re.search(r"(20\d{2}|19\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if not m:
        return None
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _expiry_classify(exp_raw: Any, status_raw: Any, as_of: dt.date) -> tuple[Optional[dt.date], Optional[int], str]:
    exp_dt = _parse_date(exp_raw)
    if exp_dt is not None:
        days = (exp_dt - as_of).days
        if days < 0:
            return exp_dt, days, "已过期"
        if days <= 90:
            return exp_dt, days, "90天内临期"
        return exp_dt, days, "有效"
    st = _s(status_raw, "")
    if any(k in st for k in ("失效", "过期", "注销", "撤销", "作废")):
        return None, None, f"状态提示异常({st})"
    # Never classify missing/unknown date as expired or invalid.
    return None, None, "未披露到期日（待原件核验）"


def build_qual_expiry_model(payload: Mapping[str, Any], *, dry_run: bool = False) -> Dict[str, Any]:
    """Build unified qualification certificate ledger with transparent expiry buckets."""
    subj = payload.get("subject") or {}
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    canon = _s(subj.get("enterprise") or subj.get("match_raw"), "目标企业")
    requires_confirm = bool(subj.get("requires_confirmation"))

    gen_raw = ds.get("generated_at")
    try:
        as_of = dt.datetime.fromisoformat(str(gen_raw)).date() if gen_raw else dt.date.today()
    except (TypeError, ValueError):
        as_of = dt.date.today()

    cert_profile = dict(core.get("cert_profile") or {})
    category_dist = [dict(r) for r in (core.get("category_dist") or []) if isinstance(r, Mapping)]
    class_cluster = [dict(r) for r in (core.get("class_cluster") or []) if isinstance(r, Mapping)]
    hitech_industry = [dict(r) for r in (core.get("hitech_industry") or []) if isinstance(r, Mapping)]
    cert_year_trend = [dict(r) for r in (core.get("cert_year_trend") or []) if isinstance(r, Mapping)]

    honor = [dict(r) for r in (core.get("honor_records") or []) if isinstance(r, Mapping)]
    ent = [dict(r) for r in (core.get("enterprise_records") or []) if isinstance(r, Mapping)]
    lic = [dict(r) for r in (core.get("license_records") or []) if isinstance(r, Mapping)]
    hitech = [dict(r) for r in (core.get("hitech_records") or []) if isinstance(r, Mapping)]
    pollution = [dict(r) for r in (core.get("pollution_records") or []) if isinstance(r, Mapping)]

    unified_certs: List[Dict[str, Any]] = []

    def _add_cert(kind: str, name: Any, level_or_cls: Any, authority: Any, issue: Any, expire: Any, status: Any, entity_group: Any = "母公司本级") -> None:
        exp_dt, days, alert = _expiry_classify(expire, status, as_of)
        unified_certs.append({
            "entity_group": _s(entity_group, "母公司本级"),
            "kind": kind,
            "name": _s(name),
            "level": _s(level_or_cls),
            "authority": _s(authority),
            "issue_date": _s(issue),
            "expire_date": exp_dt.isoformat() if exp_dt else _s(expire),
            "expire_date_obj": exp_dt.isoformat() if exp_dt else None,
            "days_left": days,
            "raw_status": _s(status),
            "alert_status": alert,
        })

    for r in ent:
        _add_cert("企业资质", r.get("资质类型"), f"{_s(r.get('资质类别聚类'))} / {_s(r.get('资质级别'))}", r.get("发布单位"), r.get("发布日期"), r.get("截止日期") or r.get("有效期至"), "-", r.get("所属主体") or "母公司本级")
    for r in lic:
        _add_cert("行政许可", r.get("许可事项"), r.get("决定文书号"), r.get("许可机关"), r.get("有效期自"), r.get("有效期至"), r.get("当前状态"), r.get("所属主体") or "母公司本级")
    for r in hitech:
        _add_cert("高新技术认证", f"{_s(r.get('资质类别'))} ({_s(r.get('证书编号'))})", r.get("资质类别"), r.get("发证机构"), r.get("颁证日期"), r.get("截止日期"), r.get("证书状态"), r.get("所属主体") or "母公司本级")
    for r in honor:
        _add_cert("荣誉资质", r.get("资质类型") or r.get("荣誉名称") or next((v for k, v in r.items() if k != "所属主体"), "-"), r.get("资质级别") or r.get("级别") or "-", r.get("认定机关") or r.get("发布单位") or "-", r.get("获证年份") or r.get("发布日期"), "-", "-", r.get("所属主体") or "母公司本级")
    for r in pollution:
        _add_cert("排污许可证", r.get("certName") or r.get("qualificationType") or r.get("证照名称") or "排污许可证", r.get("certNo") or r.get("证书编号"), r.get("authority") or r.get("agency") or r.get("发证机关"), r.get("beginDate") or r.get("publishDate"), r.get("endDate") or r.get("截止日期"), r.get("status") or "-", r.get("所属主体") or "母公司本级")

    sub_agg = dict(core.get("subsidiary_aggregation") or {}) if isinstance(core.get("subsidiary_aggregation"), Mapping) else {}
    parent_cert_cnt = sum(1 for c in unified_certs if c.get("entity_group") == "母公司本级")
    sub_cert_cnt = len(unified_certs) - parent_cert_cnt

    counts = {
        "expired": sum(1 for c in unified_certs if c["alert_status"] == "已过期"),
        "expiring_90d": sum(1 for c in unified_certs if c["alert_status"] == "90天内临期"),
        "valid": sum(1 for c in unified_certs if c["alert_status"] == "有效"),
        "unknown_date": sum(1 for c in unified_certs if "未披露" in c["alert_status"]),
    }

    return {
        "subject_name": canon,
        "dry_run": dry_run,
        "requires_confirmation": requires_confirm,
        "as_of": as_of.isoformat(),
        "compliance_note": (
            "本表及资质墙按公开数据库实际返回字段整理；未返回截止日期的证书保持「未披露到期日」状态，不推定为过期/无效；"
            "公开资质记录不构成招投标资格、高新补贴资格或行政合规保证。"
            + (f"（已按「所属主体」分列母公司本级 {parent_cert_cnt} 项与核心运营主体 {sub_cert_cnt} 项，各主体持证独立核算。）" if sub_agg.get("triggered") else "")
        ),
        "cert_profile": cert_profile,
        "category_dist": category_dist,
        "class_cluster": class_cluster,
        "hitech_industry": hitech_industry,
        "cert_year_trend": cert_year_trend,
        "enterprise_records": ent,
        "license_records": lic,
        "hitech_records": hitech,
        "honor_records": honor,
        "pollution_records": pollution,
        "unified_certs": unified_certs,
        "parent_cert_count": parent_cert_cnt,
        "subsidiary_cert_count": sub_cert_cnt,
        "subsidiary_aggregation": sub_agg,
        "expiry_counts": counts,
    }
