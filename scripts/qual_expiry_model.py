#!/usr/bin/env python3
"""Enterprise Qualification Expiry Countdown Stratification & Renewal Cross-Check model."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Optional, Tuple

from qual_hygiene import is_long_term_date


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    t = " ".join(str(v).split())
    return t or default


def _parse_date(v: Any) -> Optional[dt.date]:
    s = _s(v, "")
    if not s or s == "-" or is_long_term_date(s):
        return None
    m = re.search(r"(20\d{2}|19\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if not m:
        return None
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _split_validity_range(val: Any) -> Tuple[str, str]:
    """Extract (begin, end) from combined validity strings like '2026-06-02、2029-06-02'."""
    s = _s(val, "")
    if not s or s == "-":
        return "-", "-"
    dates = re.findall(r"(?:19|20|29|99)\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}", s)
    if len(dates) >= 2:
        return dates[0], dates[-1]
    if len(dates) == 1:
        return "-", dates[0]
    return "-", "-"


def _expiry_classify(exp_raw: Any, status_raw: Any, as_of: dt.date) -> Tuple[Optional[dt.date], Optional[int], str]:
    """5-tier + unknown expiry stratification:
      已过期 / 90天内临期 / 180天内预警 / 有效在期 / 长期有效 / 未披露到期日（待原件核验）
    """
    st = _s(status_raw, "")
    st_expired = any(k in st for k in ("失效", "过期", "注销", "撤销", "作废"))
    st_valid = any(k in st for k in ("有效", "正常", "生效")) and not st_expired

    if is_long_term_date(exp_raw):
        if st_expired:
            return None, None, "已过期"
        return None, None, "长期有效"

    exp_dt = _parse_date(exp_raw)
    if exp_dt is not None:
        days = (exp_dt - as_of).days
        if days < 0 or (st_expired and days <= 0):
            return exp_dt, days, "已过期"
        if days <= 90:
            return exp_dt, days, "90天内临期"
        if days <= 180:
            return exp_dt, days, "180天内预警"
        return exp_dt, days, "有效在期"

    if st_expired:
        return None, None, "已过期"
    if st_valid:
        return None, None, "有效在期"
    # Never classify missing/unknown date as expired or invalid.
    return None, None, "未披露到期日（待原件核验）"


def _analyze_hitech_renewal(
    hitech_rows: List[Dict[str, Any]],
    honor_rows: List[Dict[str, Any]],
    ent_rows: List[Dict[str, Any]],
    as_of: dt.date,
) -> Dict[str, Any]:
    """Cross-check high-tech enterprise cert validity against honor_qualifications & enterprise_qualifications."""
    parent_ht = [r for r in hitech_rows if _s(r.get("所属主体"), "母公司本级") == "母公司本级"]
    parent_hon = [r for r in honor_rows if _s(r.get("所属主体"), "母公司本级") == "母公司本级"]
    parent_ent = [r for r in ent_rows if _s(r.get("所属主体"), "母公司本级") == "母公司本级"]

    # Find latest hitech cert by expire date or publish date
    def _ht_sort_key(r: Mapping[str, Any]) -> Tuple[dt.date, dt.date]:
        ed = _parse_date(r.get("截止日期")) or dt.date(1900, 1, 1)
        pd = _parse_date(r.get("颁证日期")) or dt.date(1900, 1, 1)
        return (ed, pd)

    sorted_ht = sorted(parent_ht, key=_ht_sort_key, reverse=True)
    ht_honors = [
        r for r in parent_hon
        if "高新技术企业" in _s(r.get("资质类型"), "") or "高新技术企业" in _s(r.get("标题"), "")
    ]
    recent_other_honors = [
        r for r in parent_hon
        if "高新技术企业" not in _s(r.get("资质类型"), "")
        and (_parse_date(r.get("截止日期") or _split_validity_range(r.get("有效期"))[1]) or dt.date(1900, 1, 1)) > as_of
    ]
    ht_ent_mentions = [
        r for r in parent_ent
        if "高新技术" in _s(r.get("资质类型"), "")
    ]

    if not sorted_ht:
        return {
            "has_hitech": False,
            "status": "未见高新技术企业认证记录",
            "severity": "提示参考",
            "latest_cert_id": "-",
            "latest_publish_date": "-",
            "latest_expire_date": "-",
            "latest_raw_status": "-",
            "days_left": None,
            "total_batches": 0,
            "honor_cross_checked": bool(ht_honors),
            "honor_latest_expire": "-",
            "renewed_in_honor": False,
            "summary": "当前母公司本级公开库未返回高新技术企业认定证书记录。",
            "action": "若业务或招投标要求高企资质，请核查是否由旗下运营子公司持有或尚未完成认定。",
        }

    latest = sorted_ht[0]
    latest_id = _s(latest.get("证书编号"))
    latest_pub = _s(latest.get("颁证日期"))
    latest_exp = _s(latest.get("截止日期"))
    latest_st = _s(latest.get("证书状态"))
    exp_dt, days_left, tier = _expiry_classify(latest_exp, latest_st, as_of)

    # Check if honor_qualifications contains any newer high-tech batch expiring AFTER as_of
    honor_latest_exp_dt: Optional[dt.date] = None
    honor_latest_label = "-"
    for hr in ht_honors:
        ed = _parse_date(hr.get("截止日期")) or _parse_date(_split_validity_range(hr.get("有效期"))[1])
        if ed and (honor_latest_exp_dt is None or ed > honor_latest_exp_dt):
            honor_latest_exp_dt = ed
            honor_latest_label = f"{_s(hr.get('生效日期') or hr.get('发布日期'))} 至 {ed.isoformat()}"
    renewed_in_honor = bool(honor_latest_exp_dt and honor_latest_exp_dt > as_of and (exp_dt is None or honor_latest_exp_dt > exp_dt))

    if tier in ("有效在期", "长期有效"):
        status = "高企认定有效在期"
        severity = "合规有效"
        summary = (
            f"最新高新技术企业证书（{latest_id}）颁证于 {latest_pub}、有效期至 {latest_exp}"
            f"{f'（剩余 {days_left} 天）' if days_left is not None else ''}，已查到 {len(sorted_ht)} 批次认定记录。"
        )
        action = "建议在证书到期前 6 个月启动下一轮高企复审材料准备。"
    elif tier in ("90天内临期", "180天内预警"):
        status = f"高企证书{tier}"
        severity = "高关注" if tier == "90天内临期" else "中关注"
        summary = (
            f"最新高新技术企业证书（{latest_id}）将于 {latest_exp} 到期（剩余 {days_left} 天），"
            f"历史累计认定 {len(sorted_ht)} 批次。"
        )
        action = "核查重新认定申报和公示进度，并按企业适用的税收政策和招标文件确认有效期要求。"
    elif renewed_in_honor:
        status = "高企证书库显示过期但荣誉公示已见续期"
        severity = "中关注"
        summary = (
            f"高企证书库最新记录（{latest_id}）截止日为 {latest_exp}（状态：{latest_st}），"
            f"荣誉资质公示显示有更新批次（{honor_latest_label}），须向企业核对新证编号和有效期。"
        )
        action = "向企业索取最新批次高新技术企业证书电子件确认正式编号。"
    else:
        expired_days = abs(days_left) if days_left is not None else None
        other_note = ""
        if recent_other_honors:
            other_names = "、".join(
                f"「{_s(r.get('资质级别'), '')}{_s(r.get('资质类型'))}」（有效至{_s(r.get('截止日期') or _split_validity_range(r.get('有效期'))[1])}）"
                for r in recent_other_honors[:2]
            )
            other_note = f"。同期公示另有 {other_names}"
        status = "最新高企证书已过期（公开库暂未见续期新证）"
        severity = "高关注"
        summary = (
            f"最新高新技术企业证书（{latest_id}，颁证 {latest_pub}）已于 {latest_exp} 到期"
            f"{f'（已过期 {expired_days} 天，上游状态：{latest_st}）' if expired_days is not None else f'（上游状态：{latest_st}）'}，"
            f"历史共 {len(sorted_ht)} 批次全部到期；交叉核对荣誉资质库（最新高企备案至 {honor_latest_label}）与企业资质库"
            f"（共 {len(ht_ent_mentions)} 条高企相关记录）截至 {as_of} 未见更新批次的发证公示{other_note}。"
        )
        action = "向企业查验重新认定受理回执、公示名单或新证，并按适用税收政策和招标文件核对认定有效期要求。"

    return {
        "has_hitech": True,
        "status": status,
        "severity": severity,
        "latest_cert_id": latest_id,
        "latest_publish_date": latest_pub,
        "latest_expire_date": latest_exp,
        "latest_raw_status": latest_st,
        "days_left": days_left,
        "total_batches": len(sorted_ht),
        "honor_cross_checked": bool(ht_honors),
        "honor_latest_expire": honor_latest_label,
        "renewed_in_honor": renewed_in_honor,
        "recent_other_honors": [
            f"{_s(r.get('资质级别'))}{_s(r.get('资质类型'))}（至{_s(r.get('截止日期') or _split_validity_range(r.get('有效期'))[1])}）"
            for r in recent_other_honors[:4]
        ],
        "summary": summary,
        "action": action,
    }


def build_qual_expiry_model(payload: Mapping[str, Any], *, dry_run: bool = False) -> Dict[str, Any]:
    """Build unified qualification certificate ledger with 5-tier expiry stratification & renewal cross-check."""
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

    hitech_renewal = _analyze_hitech_renewal(hitech, honor, ent, as_of)

    # Pre-compute newest expiry per (entity_group, kind, base_type) for hitech & honor to flag superseded historical batches
    newest_valid_by_key: Dict[Tuple[str, str, str], str] = {}
    for r in hitech:
        eg = _s(r.get("所属主体"), "母公司本级")
        tp = _s(r.get("资质类别"), "高新技术企业")
        _, _, al = _expiry_classify(r.get("截止日期"), r.get("证书状态"), as_of)
        if al in ("有效在期", "长期有效", "90天内临期", "180天内预警"):
            cid = _s(r.get("证书编号"))
            newest_valid_by_key[(eg, "高新技术认证", tp)] = f"{cid}（至{_s(r.get('截止日期'))}）"
    for r in honor:
        eg = _s(r.get("所属主体"), "母公司本级")
        tp = _s(r.get("资质类型") or r.get("荣誉名称"), "")
        _, ed_from_rng = _split_validity_range(r.get("有效期"))
        exp_v = r.get("截止日期") or ed_from_rng
        _, _, al = _expiry_classify(exp_v, "-", as_of)
        if tp and al in ("有效在期", "长期有效", "90天内临期", "180天内预警"):
            newest_valid_by_key[(eg, "荣誉资质", tp)] = f"已延续至 {_s(exp_v)}"

    # Also find the single newest expired hitech cert per entity so earlier historical batches are clearly distinguished
    newest_hitech_id_by_ent: Dict[str, str] = {}
    for eg_val in {_s(r.get("所属主体"), "母公司本级") for r in hitech}:
        group_rows = [r for r in hitech if _s(r.get("所属主体"), "母公司本级") == eg_val]
        group_rows.sort(
            key=lambda x: (_parse_date(x.get("截止日期")) or dt.date(1900, 1, 1), _parse_date(x.get("颁证日期")) or dt.date(1900, 1, 1)),
            reverse=True,
        )
        if group_rows:
            newest_hitech_id_by_ent[eg_val] = _s(group_rows[0].get("证书编号"))

    unified_certs: List[Dict[str, Any]] = []

    def _add_cert(
        kind: str,
        name: Any,
        level_or_cls: Any,
        authority: Any,
        issue: Any,
        expire: Any,
        status: Any,
        entity_group: Any = "母公司本级",
        *,
        cert_id: str = "",
        base_type: str = "",
    ) -> None:
        eg = _s(entity_group, "母公司本级")
        exp_dt, days, alert = _expiry_classify(expire, status, as_of)
        if is_long_term_date(expire):
            exp_display = "长期有效"
        elif exp_dt is not None:
            exp_display = exp_dt.isoformat()
        else:
            exp_display = _s(expire)

        superseded = False
        renewal_note = "-"
        if alert == "已过期":
            if kind == "高新技术认证":
                nv = newest_valid_by_key.get((eg, "高新技术认证", base_type or "高新技术企业"))
                if nv:
                    superseded = True
                    renewal_note = f"历史换证旧批（已由新证 {nv} 衔接）"
                elif cert_id and newest_hitech_id_by_ent.get(eg) and cert_id != newest_hitech_id_by_ent[eg]:
                    superseded = True
                    renewal_note = f"历史早期批次（更近批次为 {newest_hitech_id_by_ent[eg]}）"
                else:
                    renewal_note = "最新批次已过期，需优先核查续期进展"
            elif kind == "荣誉资质" and base_type:
                nv = newest_valid_by_key.get((eg, "荣誉资质", base_type))
                if nv:
                    superseded = True
                    renewal_note = f"历史旧批（同类荣誉{nv}）"
                else:
                    renewal_note = "该项荣誉周期已满，核查是否复核延续"
            else:
                renewal_note = "已过截止日期，核查是否已延续换证或业务终结"
        elif alert == "90天内临期":
            renewal_note = f"剩余 {days} 天，立即启动续期换证" if days is not None else "临期预警，立即启动续期"
        elif alert == "180天内预警":
            renewal_note = f"剩余 {days} 天，纳入季度续期计划" if days is not None else "180天内预警，纳入续期计划"
        elif alert == "长期有效":
            renewal_note = "长期许可（关注年报/变更备案）"
        elif alert == "有效在期":
            renewal_note = f"剩余 {days} 天，正常有效" if days is not None else "状态有效"
        else:
            renewal_note = "未披露截止日，投标/合规前核验原件"

        unified_certs.append({
            "entity_group": eg,
            "kind": kind,
            "name": _s(name),
            "level": _s(level_or_cls),
            "authority": _s(authority),
            "issue_date": _s(issue),
            "expire_date": exp_display,
            "expire_date_obj": exp_dt.isoformat() if exp_dt else None,
            "days_left": days,
            "raw_status": _s(status),
            "alert_status": alert,
            "superseded": superseded,
            "renewal_note": renewal_note,
        })

    for r in ent:
        _add_cert(
            "企业资质",
            r.get("资质类型"),
            f"{_s(r.get('资质类别聚类'))} / {_s(r.get('资质级别'))}",
            r.get("发布单位"),
            r.get("发布日期"),
            r.get("截止日期") or r.get("有效期至"),
            "-",
            r.get("所属主体") or "母公司本级",
        )
    for r in lic:
        _add_cert(
            "行政许可",
            r.get("许可事项"),
            r.get("决定文书号"),
            r.get("许可机关"),
            r.get("有效期自"),
            r.get("有效期至"),
            r.get("当前状态"),
            r.get("所属主体") or "母公司本级",
        )
    for r in hitech:
        cid = _s(r.get("证书编号"))
        tp = _s(r.get("资质类别"), "高新技术企业")
        _add_cert(
            "高新技术认证",
            f"{tp} ({cid})",
            tp,
            r.get("发证机构"),
            r.get("颁证日期"),
            r.get("截止日期"),
            r.get("证书状态"),
            r.get("所属主体") or "母公司本级",
            cert_id=cid,
            base_type=tp,
        )
    for r in honor:
        bg_rng, ed_rng = _split_validity_range(r.get("有效期"))
        tp = _s(r.get("资质类型") or r.get("荣誉名称") or next((v for k, v in r.items() if k != "所属主体"), "-"))
        _add_cert(
            "荣誉资质",
            tp,
            r.get("资质级别") or r.get("级别") or "-",
            r.get("认定机关") or r.get("发布单位") or "-",
            r.get("生效日期") or r.get("发布日期") or bg_rng or r.get("获证年份"),
            r.get("截止日期") or ed_rng,
            "-",
            r.get("所属主体") or "母公司本级",
            base_type=tp,
        )
    for r in pollution:
        cid = _s(r.get("证书编号") or r.get("certId") or r.get("certNo") or r.get("certificateNo"))
        cname = _s(r.get("证照名称") or r.get("certType") or r.get("certName") or r.get("qualificationType") or "排污许可证")
        auth = _s(r.get("发证机关") or r.get("certAuthority") or r.get("authority") or r.get("agency"))
        pub = _s(r.get("发证日期") or r.get("certPublishTime") or r.get("beginDate") or r.get("publishDate"))
        exp = _s(r.get("截止日期") or r.get("certExpireTime") or r.get("endDate"))
        st = _s(r.get("证书状态") or r.get("certStatus") or r.get("status"))
        _add_cert(
            "排污许可证",
            f"{cname} ({cid})" if cid != "-" else cname,
            cid,
            auth,
            pub,
            exp,
            st,
            r.get("所属主体") or "母公司本级",
        )

    # Sort by urgency so critical unrenewed expirations and 90d/180d countdowns surface first
    _SORT_RANK = {
        "已过期": 0,
        "90天内临期": 1,
        "180天内预警": 2,
        "有效在期": 4,
        "长期有效": 5,
        "未披露到期日（待原件核验）": 6,
    }

    def _cert_sort(c: Mapping[str, Any]) -> Tuple[int, int, str]:
        st = str(c.get("alert_status") or "")
        rank = 3 if (st == "已过期" and c.get("superseded")) else _SORT_RANK.get(st, 7)
        days = c.get("days_left")
        # For expired: most recently expired first (largest negative -> -days); for upcoming: smallest days first
        if st == "已过期" and isinstance(days, int):
            sub_k = -days
        elif isinstance(days, int):
            sub_k = days
        else:
            sub_k = 999999
        return (rank, sub_k, str(c.get("name") or ""))

    unified_certs.sort(key=_cert_sort)

    sub_agg = dict(core.get("subsidiary_aggregation") or {}) if isinstance(core.get("subsidiary_aggregation"), Mapping) else {}
    parent_cert_cnt = sum(1 for c in unified_certs if c.get("entity_group") == "母公司本级")
    sub_cert_cnt = len(unified_certs) - parent_cert_cnt

    expired_all = [c for c in unified_certs if c["alert_status"] == "已过期"]
    expired_active = [c for c in expired_all if not c.get("superseded")]
    expired_superseded = [c for c in expired_all if c.get("superseded")]
    exp_90 = [c for c in unified_certs if c["alert_status"] == "90天内临期"]
    exp_180 = [c for c in unified_certs if c["alert_status"] == "180天内预警"]
    valid_active = [c for c in unified_certs if c["alert_status"] == "有效在期"]
    long_term = [c for c in unified_certs if c["alert_status"] == "长期有效"]
    unknown_dt = [c for c in unified_certs if "未披露" in c["alert_status"]]

    counts = {
        "total": len(unified_certs),
        "expired": len(expired_all),
        "expired_active": len(expired_active),
        "expired_superseded": len(expired_superseded),
        "expiring_90d": len(exp_90),
        "expiring_180d": len(exp_180),
        "valid": len(valid_active),
        "long_term": len(long_term),
        "valid_total": len(valid_active) + len(long_term),
        "unknown_date": len(unknown_dt),
    }

    expiry_tier_dist = [
        {"状态分层": "已过期", "数量": counts["expired"], "颜色": "#dc2626"},
        {"状态分层": "90天内临期", "数量": counts["expiring_90d"], "颜色": "#d97706"},
        {"状态分层": "180天内预警", "数量": counts["expiring_180d"], "颜色": "#eab308"},
        {"状态分层": "有效在期", "数量": counts["valid"], "颜色": "#059669"},
        {"状态分层": "长期有效", "数量": counts["long_term"], "颜色": "#0284c7"},
        {"状态分层": "未披露到期日", "数量": counts["unknown_date"], "颜色": "#64748b"},
    ]

    return {
        "subject_name": canon,
        "dry_run": dry_run,
        "requires_confirmation": requires_confirm,
        "as_of": as_of.isoformat(),
        "compliance_note": (
            "本台账按五档效期口径（已过期 / 90天内临期 / 180天内预警 / 有效在期 / 长期有效）与「未披露到期日（待原件核验）」分层整理；"
            "9999-12-31/2099-12-31 等行政许可远期占位符已自动归一为「长期有效」；已查到后续证书的历史记录单独列示。"
            "公开资质记录用于投标准入初筛与合规预警，正式投标或申报前请核对原件及发证部门最新公示。"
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
        "hitech_renewal_check": hitech_renewal,
        "parent_cert_count": parent_cert_cnt,
        "subsidiary_cert_count": sub_cert_cnt,
        "subsidiary_aggregation": sub_agg,
        "expiry_counts": counts,
        "expiry_tier_dist": expiry_tier_dist,
    }
