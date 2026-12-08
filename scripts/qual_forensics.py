#!/usr/bin/env python3
"""L3 domain-internal + L4 cross-MCP deep forensic analysis for qualification-skill."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Optional


def _parse_date(val: Any) -> Optional[dt.date]:
    s = str(val or "").strip()
    if not s or s == "-":
        return None
    m = re.search(r"(19\d{2}|20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if not m:
        return None
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def analyze_qual_forensics(
    core: Mapping[str, Any],
    *,
    cross_probe: Optional[Mapping[str, Any]] = None,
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

    expired = 0
    expiring_90 = 0
    unknown_exp = 0
    total_tracked = 0
    urgent_items: List[str] = []

    def _scan(rows: List[Mapping[str, Any]], name_k: str, exp_k: str) -> None:
        nonlocal expired, expiring_90, unknown_exp, total_tracked
        for r in rows:
            total_tracked += 1
            nm = str(r.get(name_k) or "证照")[:24]
            d = _parse_date(r.get(exp_k))
            if d is None:
                unknown_exp += 1
            else:
                diff = (d - today).days
                if diff < 0:
                    expired += 1
                    urgent_items.append(f"{nm}(已过期:{d.isoformat()})")
                elif diff <= 90:
                    expiring_90 += 1
                    urgent_items.append(f"{nm}(剩余{diff}天)")

    _scan(lic, "许可事项", "有效期至")
    _scan(hitech, "资质类别", "截止日期")
    _scan(ent, "资质类型", "截止日期")
    if extended_enabled and pollution:
        _scan(pollution, "certName", "endDate")

    sub_agg = core.get("subsidiary_aggregation") if isinstance(core.get("subsidiary_aggregation"), Mapping) else {}
    if sub_agg.get("triggered"):
        subs_list = [x for x in (sub_agg.get("subsidiaries") or []) if isinstance(x, Mapping)]
        sub_txt = "；".join(
            f"「{x.get('entity', '-')}」{x.get('fetched_total', 0)} 项"
            for x in subs_list[:3]
        )
        findings.append({
            "layer": "集团主体资质补充",
            "title": f"母公司本级持证 {sub_agg.get('parent_cert_count', 0)} 项，已补充归集 {len(subs_list)} 家核心运营主体共 {sub_agg.get('subsidiary_cert_count', 0)} 项证照",
            "risk_level": "核心发现",
            "evidence": f"{sub_agg.get('trigger_reason') or '已分主体补采'}；核心运营主体持证：{sub_txt or '-'}。",
            "action": "台账已按「所属主体」独立分列母公司与运营主体资质；参与招投标或合规准入时须以实际签约/投标主体持证为准。",
        })

    # Expiry cliff & renewal priority
    if expired > 0 or expiring_90 > 0:
        findings.append({
            "layer": "到期悬崖预警",
            "title": "证照过期与 90 天内临期续办预警",
            "risk_level": "高关注" if expired > 0 else "中关注",
            "evidence": f"在纳管 {total_tracked} 项证照中，已过期 {expired} 项、90天内临期 {expiring_90} 项（样本：{'、'.join(urgent_items[:3])}）。",
            "action": "立即核查已过期与临期证照的续期/换证进度，避免在招投标资格预审或监管抽检中失格。",
        })

    # Undisclosed expiry ratio
    if total_tracked >= 3 and unknown_exp / total_tracked >= 0.5:
        findings.append({
            "layer": "原件核验提示",
            "title": "到期日未披露比例偏高",
            "risk_level": "提示参考",
            "evidence": f"{total_tracked} 项资质许可中有 {unknown_exp} 项未披露明确截止日期（约 {unknown_exp / total_tracked * 100:.0f}%）。",
            "action": "缺失到期日不等同失效，应在投标或尽调前要求企业提供证照原件扫描件及发证机关官网查询截图。",
        })

    # Recent certification momentum
    year_rows = [r for r in (core.get("cert_year_trend") or []) if isinstance(r, Mapping)]
    recent_years = [int(str(r.get("年份"))[:4]) for r in year_rows if str(r.get("年份") or "")[:4].isdigit()]
    if recent_years:
        latest_y = max(recent_years)
        gap = today.year - latest_y
        if gap >= 2:
            findings.append({
                "layer": "获证活跃度",
                "title": "近两年未见新增公开资质记录",
                "risk_level": "提示参考",
                "evidence": f"最近一次公开获证年份为 {latest_y} 年，距今已隔 {gap} 年。",
                "action": "核实企业近年是否处于资质换证空窗期、研发认定停滞或资质转移至子公司持有。",
            })

    # Pollution permit highlight (only when extended_enabled and records exist)
    if extended_enabled and pollution:
        findings.append({
            "layer": "环保许可纳管",
            "title": "排污许可证合规纳管线索",
            "risk_level": "提示参考",
            "evidence": f"扩展核查检出排污许可证记录 {len(pollution)} 条，企业涉及生产排放监管。",
            "action": "核查排污许可有效期限与自行监测年报披露，防范环保停产整顿风险。",
        })

    # Deep verification (ONLY when deep_probe_enabled)
    cross_rows: List[Dict[str, Any]] = []
    if deep_probe_enabled and isinstance(cross_probe, Mapping) and cross_probe.get("probed"):
        bid_total = int(cross_probe.get("bid_total") or 0)
        pen_cnt = int(cross_probe.get("penalty_count") or 0)
        serv_cnt = int(cross_probe.get("serious_count") or 0)
        cross_rows.append({
            "核验维度": "招投标门槛与资质体系匹配",
            "来源MCP": "招采与监管处罚专项数据",
            "核查结果": f"主体关联招投标记录总量 {bid_total} 条，当前归集企业资质/许可/高新共 {len(ent)+len(lic)+len(hitech)} 项",
            "关注级别": "中关注" if (bid_total >= 10 and (expired > 0 or expiring_90 > 0)) else "提示参考",
        })
        cross_rows.append({
            "核验维度": "行政处罚与严重违法吊销风险穿透",
            "来源MCP": "招采与监管处罚专项数据",
            "核查结果": f"行政处罚样本 {pen_cnt} 条、严重违法失信 {serv_cnt} 条",
            "关注级别": "高关注" if serv_cnt > 0 else ("中关注" if pen_cnt >= 2 else "提示参考"),
        })
        if serv_cnt > 0 or pen_cnt > 0:
            findings.append({
                "layer": "监管处罚核验",
                "title": "行政处罚/违法记录对资质效力交叉核验",
                "risk_level": "高关注" if serv_cnt > 0 else "中关注",
                "evidence": f"监管风险核查检出行政处罚 {pen_cnt} 条、严重违法 {serv_cnt} 条。",
                "action": "逐条核验处罚事由是否触及高新资格取消、环保/安监许可暂扣或政府采购禁入条款。",
            })

    if not findings:
        findings.append({
            "layer": "基线核查",
            "title": "合规资质与许可基线复核",
            "risk_level": "提示参考",
            "evidence": f"当前口径核验企业资质 {len(ent)} 项、许可 {len(lic)} 项、高新 {len(hitech)} 项、荣誉 {len(honor)} 项，未见已过期异常。",
            "action": "建议建立季度到期台账巡检并在招投标前查验原件。",
        })

    return {
        "deep_probe_enabled": bool(deep_probe_enabled),
        "extended_enabled": bool(extended_enabled),
        "expired_count": expired,
        "expiring_90_count": expiring_90,
        "unknown_expiry_count": unknown_exp,
        "findings": findings,
        "cross_verifications": cross_rows,
        "summary_kpis": [
            {"label": "过期/90天临期", "value": f"{expired}/{expiring_90} 项", "hint": "已过期与90天内需续办证照计数"},
            {"label": "深度研判信号", "value": f"{len(findings)} 项", "hint": "到期悬崖与续办核查" + ("及招投标处罚核验" if deep_probe_enabled else "")},
        ],
    }
