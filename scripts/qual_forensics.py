#!/usr/bin/env python3
"""Deep qualification expiry, environmental compliance, bidding correlation & dual-track penalty forensics."""
from __future__ import annotations

import datetime as dt
from typing import Any, Dict, List, Mapping, Optional


def analyze_qual_forensics(
    core: Mapping[str, Any],
    *,
    cross_probe: Optional[Mapping[str, Any]] = None,
    risk_dual_track: Optional[Mapping[str, Any]] = None,
    deep_probe_enabled: bool = False,
    extended_enabled: bool = True,
) -> Dict[str, Any]:
    findings: List[Dict[str, Any]] = []
    today = dt.date.today()

    ent = [r for r in (core.get("enterprise_records") or []) if isinstance(r, Mapping)]
    lic = [r for r in (core.get("license_records") or []) if isinstance(r, Mapping)]
    hitech = [r for r in (core.get("hitech_records") or []) if isinstance(r, Mapping)]
    honor = [r for r in (core.get("honor_records") or []) if isinstance(r, Mapping)]
    pollution = [r for r in (core.get("pollution_records") or []) if isinstance(r, Mapping)] if extended_enabled else []

    qm = core.get("qual_expiry") if isinstance(core.get("qual_expiry"), Mapping) else {}
    ec = qm.get("expiry_counts") if isinstance(qm.get("expiry_counts"), Mapping) else {}
    certs = [c for c in (qm.get("unified_certs") or []) if isinstance(c, Mapping)]
    ht_chk = qm.get("hitech_renewal_check") if isinstance(qm.get("hitech_renewal_check"), Mapping) else {}

    expired = int(ec.get("expired") or 0)
    expired_active = int(ec.get("expired_active") or 0)
    expired_sup = int(ec.get("expired_superseded") or 0)
    expiring_90 = int(ec.get("expiring_90d") or 0)
    expiring_180 = int(ec.get("expiring_180d") or 0)
    valid_cnt = int(ec.get("valid") or 0)
    long_term_cnt = int(ec.get("long_term") or 0)
    unknown_exp = int(ec.get("unknown_date") or 0)
    total_tracked = len(certs)

    sub_agg = core.get("subsidiary_aggregation") if isinstance(core.get("subsidiary_aggregation"), Mapping) else {}
    if sub_agg.get("triggered"):
        subs_list = [x for x in (sub_agg.get("subsidiaries") or []) if isinstance(x, Mapping)]
        sub_txt = "；".join(
            f"「{x.get('entity', '-')}」补采 {x.get('fetched_total', 0)} 项"
            + (f"（总证书概况 {x.get('profile_cert_count')} 项）" if str(x.get("profile_cert_count") or "-") not in ("-", "0") else "")
            for x in subs_list[:3]
        )
        findings.append({
            "layer": "集团主体资质补充",
            "title": f"母公司本级归集 {sub_agg.get('parent_cert_count', 0)} 项，补充归集 {len(subs_list)} 家核心运营主体 {sub_agg.get('subsidiary_cert_count', 0)} 项证照",
            "risk_level": "核心发现",
            "evidence": f"{sub_agg.get('trigger_reason') or '已分主体补采'}；核心运营主体：{sub_txt or '-'}。",
            "action": "台账已按「所属主体」独立分列母公司与核心运营主体证照；参与招投标或合规准入时须以实际签约/投标主体持证为准。",
        })

    # 1. High-tech renewal cross-check finding (explicit goldmine catch!)
    if ht_chk.get("has_hitech"):
        sev = str(ht_chk.get("severity") or "提示参考")
        if sev in ("高关注", "中关注"):
            findings.append({
                "layer": "高企续期预警",
                "title": str(ht_chk.get("status") or "高新技术企业证书续期核查"),
                "risk_level": sev,
                "evidence": str(ht_chk.get("summary") or "-"),
                "action": str(ht_chk.get("action") or "核查高新技术企业复审换证进度。"),
            })
        else:
            findings.append({
                "layer": "高企资质有效",
                "title": str(ht_chk.get("status") or "高企认定有效在期"),
                "risk_level": "核心发现",
                "evidence": str(ht_chk.get("summary") or "-"),
                "action": str(ht_chk.get("action") or "提前做好下一周期复审准备。"),
            })

    # 2. Five-tier Expiry Cliff & Renewal Priority
    if expired_active > 0 or expiring_90 > 0 or expiring_180 > 0:
        urgent_samples: List[str] = []
        for c in certs:
            st = str(c.get("alert_status") or "")
            if (st == "已过期" and not c.get("superseded")) or st in ("90天内临期", "180天内预警"):
                nm = str(c.get("name") or "证照")[:26]
                if st == "已过期":
                    urgent_samples.append(f"「{nm}」(已过期:{c.get('expire_date')})")
                else:
                    urgent_samples.append(f"「{nm}」(剩{c.get('days_left')}天/{c.get('expire_date')})")
            if len(urgent_samples) >= 4:
                break
        sup_note = f"（另有 {expired_sup} 项历史换证旧批已由新证覆盖）" if expired_sup > 0 else ""
        findings.append({
            "layer": "证照到期及续证",
            "title": f"检出未续期过期 {expired_active} 项、90天内临期 {expiring_90} 项、180天内预警 {expiring_180} 项",
            "risk_level": "高关注" if (expired_active > 0 or expiring_90 > 0) else "中关注",
            "evidence": (
                f"本次核查的 {total_tracked} 项证照中，已过期未见续证 {expired_active} 项{sup_note}，"
                f"90天内临期 {expiring_90} 项、180天内预警 {expiring_180} 项，有效在期 {valid_cnt} 项、长期有效 {long_term_cnt} 项。"
                + (f"优先核查的证照：{'、'.join(urgent_samples)}。" if urgent_samples else "")
            ),
            "action": "建议按「90天内临期 > 未续期过期 > 180天内预警」顺序逐项核对换证回执与审批进度，避免招投标预审失格或生产经营受限。",
        })

    # 3. Pollution permit & environmental compliance highlight
    if extended_enabled and pollution:
        pol_valid = [c for c in certs if c.get("kind") == "排污许可证" and c.get("alert_status") in ("有效在期", "长期有效")]
        pol_warn = [c for c in certs if c.get("kind") == "排污许可证" and c.get("alert_status") in ("已过期", "90天内临期", "180天内预警")]
        latest_exp = max((str(c.get("expire_date") or "") for c in certs if c.get("kind") == "排污许可证" and str(c.get("expire_date") or "")[:4].isdigit()), default="-")
        findings.append({
            "layer": "环保排污许可",
            "title": f"排污许可证归集 {len(pollution)} 张（有效在期 {len(pol_valid)} 张，最远有效至 {latest_exp}）",
            "risk_level": "高关注" if pol_warn else "核心发现",
            "evidence": (
                f"核查检出排污许可证 {len(pollution)} 张，其中有效在期 {len(pol_valid)} 张、临期/过期 {len(pol_warn)} 张。"
                + ("存在排污许可临期或过期记录，需立即核验换证。" if pol_warn else "本次查到的排污许可证均处于有效期内，最远有效期至 " + latest_exp + "。")
            ),
            "action": "持续核查排污许可执行报告按期填报及生产基地/项目部排污登记覆盖情况，防范环保限产与行政处罚风险。",
        })

    # 4. Undisclosed expiry ratio (only when >= 35% and >= 5 certs)
    if total_tracked >= 5 and unknown_exp / max(1, total_tracked) >= 0.35:
        findings.append({
            "layer": "原件核验提示",
            "title": f"{unknown_exp} 项资质记录未披露明确截止日期（约 {unknown_exp / total_tracked * 100:.0f}%）",
            "risk_level": "提示参考",
            "evidence": f"在 {total_tracked} 项证照中，企业专项资质等公开公示常仅列示发布日期而未标注截止日（共 {unknown_exp} 项）。",
            "action": "未披露截止日不等同失效，招投标或合作签约前应要求主体提供证照原件扫描件及主管部门官网查询截图进行原件核验。",
        })

    # 5. Recent certification momentum
    year_rows = [r for r in (core.get("cert_year_trend") or []) if isinstance(r, Mapping)]
    recent_years = [int(str(r.get("年份"))[:4]) for r in year_rows if str(r.get("年份") or "")[:4].isdigit()]
    if recent_years:
        latest_y = max(recent_years)
        gap = today.year - latest_y
        if gap >= 2:
            findings.append({
                "layer": "获证活跃度",
                "title": f"近 {gap} 年未见新增公开企业资质记录（最近获证 {latest_y} 年）",
                "risk_level": "提示参考",
                "evidence": f"企业资质明细中最近获证年度为 {latest_y} 年，距今已隔 {gap} 年。",
                "action": "核实企业近年是否处于资质维护期、认定体系切换或核心资质由旗下子公司承接持有。",
            })

    # 6. Dual-track Penalty / Serious Violations & Bidding Eligibility Correlation
    cross_rows: List[Dict[str, Any]] = []
    if deep_probe_enabled and isinstance(cross_probe, Mapping) and cross_probe.get("probed"):
        bid_total = int(cross_probe.get("bid_total") or 0)
        pen_cnt = int(cross_probe.get("penalty_count") or 0)
        serv_cnt = int(cross_probe.get("serious_count") or 0)

        dual = risk_dual_track if isinstance(risk_dual_track, Mapping) else {}
        pen_dim = (dual.get("dimensions") or {}).get("penalties") if isinstance(dual.get("dimensions"), Mapping) else {}
        sv_dim = (dual.get("dimensions") or {}).get("serious_violations") if isinstance(dual.get("dimensions"), Mapping) else {}
        pen_cur = int(pen_dim.get("current") or 0) if isinstance(pen_dim, Mapping) else 0
        pen_hist = int(pen_dim.get("historical") or 0) if isinstance(pen_dim, Mapping) else 0
        sv_cur = int(sv_dim.get("current") or 0) if isinstance(sv_dim, Mapping) else 0
        sv_hist = int(sv_dim.get("historical") or 0) if isinstance(sv_dim, Mapping) else 0

        cross_rows.append({
            "核验维度": "招投标准入与资质体系匹配",
            "数据来源": "招投标与资质合规公开数据",
            "核查结果": (
                f"主体关联招投标记录 {bid_total:,} 条；已查到有效或长期有效证照 {valid_cnt + long_term_cnt} 项，"
                f"未续期过期 {expired_active} 项、90天临期 {expiring_90} 项"
            ),
            "关注级别": "高关注" if (bid_total >= 10 and (expired_active > 0 or expiring_90 > 0)) else ("核心发现" if bid_total > 0 else "提示参考"),
        })

        if pen_cnt > 0 or serv_cnt > 0:
            pen_desc = (
                f"行政处罚累计 {pen_cnt} 条（近12个月新增 {pen_cur} 条 / 12个月前历史 {pen_hist} 条"
                + (f"，最新 {pen_dim.get('latest_current')}" if pen_dim and pen_dim.get("latest_current") else "")
                + f"）；严重违法失信 {serv_cnt} 条（当前在列 {sv_cur} 条 / 历史已移出 {sv_hist} 条）"
            )
            lvl = "高关注" if (sv_cur > 0 or pen_cur >= 2) else ("中关注" if (pen_cur > 0 or serv_cnt > 0) else "提示参考")
        else:
            pen_desc = "已查询的当前和历史公开记录中，行政处罚和严重违法失信均为0条。"
            lvl = "合规有效"

        cross_rows.append({
            "核验维度": "近期及历史处罚与严重违法失信记录",
            "数据来源": "行政处罚与严重违法失信公示数据",
            "核查结果": pen_desc,
            "关注级别": lvl,
        })

        if sv_cur > 0 or pen_cur > 0:
            pen_recs = [p for p in (cross_probe.get("penalty_records") or []) if isinstance(p, Mapping)]
            sample_types = "；".join(
                f"{str(p.get('punishDecisionDate') or '-')[:10]}「{str(p.get('punishType') or p.get('punishAuthority') or '行政处罚')[:24]}」"
                for p in pen_recs[:3]
            )
            findings.append({
                "layer": "近12个月处罚核查",
                "title": f"近12个月新增行政处罚 {pen_cur} 条（累计 {pen_cnt} 条）、在列严重违法 {sv_cur} 条",
                "risk_level": "高关注" if (sv_cur > 0 or pen_cur >= 2) else "中关注",
                "evidence": f"{pen_desc}。" + (f"近期处罚样本：{sample_types}。" if sample_types else ""),
                "action": "核对近12个月的处罚决定，确认是否影响高新技术企业复审、安全生产许可或政府采购资格，重点查看环保、施工安全和特种许可事项。",
            })
        elif pen_hist > 0 or sv_hist > 0:
            findings.append({
                "layer": "历史处罚记录",
                "title": f"近12个月无新增处罚，存在 {pen_hist} 条12个月前历史处罚记录",
                "risk_level": "提示参考",
                "evidence": pen_desc,
                "action": "确认历史处罚已整改缴罚完毕且未遗留失信约束。",
            })

    if not findings:
        findings.append({
            "layer": "基线核查",
            "title": "合规资质与许可基线复核",
            "risk_level": "合规有效",
            "evidence": f"当前口径核验企业资质 {len(ent)} 项、行政许可 {len(lic)} 项、高新 {len(hitech)} 项、荣誉 {len(honor)} 项、排污许可 {len(pollution)} 项，未见未续期过期异常。",
            "action": "建议建立季度到期台账巡检并在招投标前查验原件。",
        })

    return {
        "deep_probe_enabled": bool(deep_probe_enabled),
        "extended_enabled": bool(extended_enabled),
        "expired_count": expired,
        "expired_active_count": expired_active,
        "expired_superseded_count": expired_sup,
        "expiring_90_count": expiring_90,
        "expiring_180_count": expiring_180,
        "valid_count": valid_cnt,
        "long_term_count": long_term_cnt,
        "unknown_expiry_count": unknown_exp,
        "findings": findings,
        "cross_verifications": cross_rows,
        "summary_kpis": [
            {"label": "实质过期/90天临期", "value": f"{expired_active}/{expiring_90} 项", "hint": "未续期已过期与90天内需紧急续办证照计数"},
            {"label": "180天预警/长期有效", "value": f"{expiring_180}/{long_term_cnt} 项", "hint": "中期续期提醒与长期有效行政许可计数"},
            {"label": "合规研判信号", "value": f"{len(findings)} 项", "hint": "证照有效期、高新技术企业认定续期与近期及历史处罚记录"},
        ],
    }
