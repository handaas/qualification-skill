#!/usr/bin/env python3
"""Executive Conclusion Synthesis Engine for qualification-skill (Severity x Confidence ranked, sample-gated)."""
from __future__ import annotations

import re
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

_SEV_WEIGHT = {
    "P0红线": 100.0,
    "P0阻断": 100.0,
    "高关注": 86.0,
    "合规核查(控股/管理)": 82.0,
    "合规核查(集团关联)": 74.0,
    "合规核查": 74.0,
    "中关注": 66.0,
    "核心发现": 58.0,
    "样本观察": 48.0,
    "提示参考": 42.0,
}

_PROTECTED_PHRASES = (
    "未提供当事人角色",
    "未按事件去重",
    "跨产品数量不可相加",
    "不代表独立案件数",
    "负面舆情提示",
    "主体未确认",
    "未返回下游行业",
    "不作违法定性",
    "采购侧统计为空，不能据此宣称该企业存在采购需求",
)

_PROTECTED_FEATURES = (
    "司法记录核验",
    "关联投资与司法暴露",
    "扩张活动与司法暴露",
    "扩张活动交叉线索",
    "采购与中标角色区分",
    "负面舆情提示",
)

_GAP_PREFIXES = ("主体解析受阻", "数据缺口", "数据状态", "输入未唯一")

_HEDGE_ONLY_RE = re.compile(
    r"(仅描述|仅表示|仅为|仅说明|仅按|不能据此|不代表|不等同|不直接|不作|不推断|不足以)"
)
_ACTION_RE = re.compile(r"(建议|优先|应当|核查|核验|跟进|重点|立即|纳入|锁定|预警|排查|切入|拓展)")


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _num(v: Any) -> Optional[float]:
    if v in (None, "", "-", "—") or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"-?\d+(?:\.\d+)?", str(v).replace(",", ""))
    return float(m.group(0)) if m else None


def _is_blocked_or_empty(report: Mapping[str, Any]) -> bool:
    subj = report.get("subject") or {}
    ds = report.get("data_source") or {}
    qr = ds.get("quality_report") or {}
    if subj.get("blocked_reason") or subj.get("requires_confirmation") or ds.get("blocked_reason"):
        return True
    if subj.get("resolved") is False:
        return True
    if "populated_sections" in qr and int(qr.get("populated_sections") or 0) == 0:
        return True
    return False


def _pagination_gate(report: Mapping[str, Any]) -> Dict[str, Any]:
    """Compute sample-size gate and truncation status from pagination + data_hygiene."""
    ds = report.get("data_source") or {}
    pag = ds.get("pagination") or {}
    hyg = ds.get("data_hygiene") or {}
    truncated: List[Tuple[str, int, int]] = []
    max_total = 0
    total_fetched = 0
    items = pag.items() if isinstance(pag, Mapping) else []
    for lbl, info in items:
        if not isinstance(info, Mapping):
            continue
        f = int(info.get("fetched") or info.get("count") or 0)
        t = int(info.get("total") or 0)
        total_fetched += f
        max_total = max(max_total, t)
        if t > f and f > 0:
            truncated.append((str(lbl), f, t))
    clean_n = int(hyg.get("clean_records") or hyg.get("clean_rows") or hyg.get("raw_records") or hyg.get("raw_total") or total_fetched or 0)
    small_truncated = any(f < 30 and t > f for _, f, t in truncated)
    return {
        "clean_n": clean_n,
        "max_total": max_total,
        "truncated": truncated,
        "small_truncated": small_truncated,
    }


def _detail_conf(sample_n: int, gate: Mapping[str, Any], *, is_stats: bool = False, is_l4: bool = False) -> Tuple[str, float]:
    if is_l4:
        return "高置信(多维核验)", 1.0
    if is_stats:
        return "高置信(全量统计)", 0.95
    trunc = gate.get("truncated") or []
    if sample_n >= 30:
        return f"中置信(样本{sample_n}条)", 0.85
    if trunc and sample_n > 0:
        lbl, f, t = trunc[0]
        return f"样本观察({f}/{t}条，可扩样复核)", 0.68
    if sample_n > 0:
        return f"样本观察(样本{sample_n}条)", 0.72
    return "线索观察(待补采)", 0.60


def _mk(
    severity: str,
    confidence: str,
    conf_score: float,
    layer: str,
    headline: str,
    evidence: str,
    action: str,
) -> Dict[str, Any]:
    sev = severity.strip() or "核心发现"
    w = _SEV_WEIGHT.get(sev, 52.0) * max(0.5, min(1.0, conf_score))
    act = action.strip().rstrip("。")
    if not act.startswith("建议"):
        act = "建议" + act
    hl = headline.strip().rstrip("。")
    ev = evidence.strip().rstrip("。")
    return {
        "severity": sev,
        "confidence": confidence,
        "score": round(w, 1),
        "layer": layer,
        "headline": hl,
        "evidence": ev,
        "action": act + "。",
        "summary_line": f"【{sev}｜{confidence}】{hl}；{act}。",
    }


def _apply_conclusions(
    report: Dict[str, Any],
    forensics_key: str,
    findings: List[Dict[str, Any]],
    *,
    consolidated_limit_note: str = "",
) -> Dict[str, Any]:
    if not findings:
        return report

    # Deduplicate by headline prefix and rank by severity * confidence
    seen: set[str] = set()
    uniq: List[Dict[str, Any]] = []
    for item in sorted(findings, key=lambda x: (-float(x.get("score") or 0), x.get("headline", ""))):
        key = re.sub(r"\s+", "", item.get("headline", ""))[:26]
        if not key or key in seen:
            continue
        seen.add(key)
        uniq.append(item)

    top = uniq[:6]
    for idx, item in enumerate(top, 1):
        item["rank"] = idx

    # Store structured conclusions under forensics (never affects quality_report section count)
    core = report.setdefault("core_analysis", {})
    fobj = core.get(forensics_key)
    if isinstance(fobj, dict):
        fobj["synthesized_conclusions"] = top
    else:
        report["synthesized_conclusions"] = top

    # 1. Wire executive_summary: preserve leading gap lines, then Top 5 ranked conclusions
    existing_exec = list(report.get("executive_summary") or [])
    gap_lines = [str(x) for x in existing_exec if any(str(x).startswith(p) for p in _GAP_PREFIXES)]
    new_exec = gap_lines + [c["summary_line"] for c in top[:5]]
    report["executive_summary"] = list(dict.fromkeys(new_exec))

    # 2. Wire insights: prepend actionable forensic insights + retain protected compliance insights
    old_insights = [x for x in (report.get("insights") or []) if isinstance(x, Mapping)]
    protected: List[Dict[str, Any]] = []
    other_informative: List[Dict[str, Any]] = []
    for ins in old_insights:
        feat = str(ins.get("feature") or "")
        blob = f"{feat} {ins.get('evidence', '')} {ins.get('interpretation', '')}"
        if feat in _PROTECTED_FEATURES or any(p in blob for p in _PROTECTED_PHRASES):
            protected.append(dict(ins))
        elif _ACTION_RE.search(str(ins.get("interpretation") or "")) and not _HEDGE_ONLY_RE.search(str(ins.get("interpretation") or "")):
            other_informative.append(dict(ins))

    synth_insights: List[Dict[str, Any]] = [
        {
            "feature": f"[{c['severity']}] {c['layer']}",
            "evidence": f"{c['evidence']}（{c['confidence']}）。",
            "interpretation": f"{c['headline']}；{c['action']}",
        }
        for c in top[:5]
    ]
    report["insights"] = synth_insights + protected + other_informative[:2]

    # 3. Consolidate boundary disclaimer once in caliber.limit
    caliber = report.get("caliber")
    if isinstance(caliber, dict):
        gate = _pagination_gate(report)
        extra_bits: List[str] = []
        if consolidated_limit_note and consolidated_limit_note not in str(caliber.get("limit") or ""):
            extra_bits.append(consolidated_limit_note)
        if gate["small_truncated"]:
            lbl, f, t = gate["truncated"][0]
            gate_txt = f"采样边界提示：{lbl}当前仅采集 {f}/{t} 条，明细级规律标注为「样本观察」，如需全量统计可扩大分页采样范围复核。"
            if "采样边界提示" not in str(caliber.get("limit") or ""):
                extra_bits.append(gate_txt)
        if extra_bits:
            caliber["limit"] = (str(caliber.get("limit") or "").rstrip("；。") + "；" + "；".join(extra_bits)).lstrip("；")

    return report


def _extract_findings(report: Mapping[str, Any]) -> List[Dict[str, Any]]:
    core = report.get("core_analysis") or {}
    f = core.get("qual_forensics") or {}
    qm = core.get("qual_expiry") or {}
    ht_chk = qm.get("hitech_renewal_check") or {}
    dual = report.get("risk_dual_track") or {}
    gate = _pagination_gate(report)
    out: List[Dict[str, Any]] = []

    mmap = {str(m.get("label") or ""): str(m.get("value") or "-") for m in (report.get("metrics") or []) if isinstance(m, Mapping)}
    tot_cert = mmap.get("证书总数") or mmap.get("资质总数") or "-"
    recent_cert = mmap.get("近一年获证") or mmap.get("近一年新获证书") or "-"
    ht_cnt = mmap.get("高新技术企业认证") or f"{len(core.get('hitech_records') or [])} 条"
    ent_q = mmap.get("企业资质") or f"{len(core.get('enterprise_records') or [])} 条"
    lic_q = mmap.get("行政许可") or f"{len(core.get('license_records') or [])} 条"
    pol_q = len(core.get("pollution_records") or [])
    if tot_cert != "-" or recent_cert != "-":
        conf, cs = _detail_conf(0, gate, is_stats=True)
        out.append(_mk(
            "核心发现", conf, cs, "企业资质资产全貌与获证节奏",
            f"公开证书总量 {tot_cert} 项（近一年新获 {recent_cert} 项），归集企业资质 {ent_q}、行政许可 {lic_q}、高新认证 {ht_cnt}、排污许可 {pol_q} 条",
            "汇总认监委体系认证、行业准入许可、高企认定、排污许可与荣誉资质记录",
            "按招投标与业务合作准入门槛逐项核对核心资质等级、发证机关及有效截止日",
        ))

    if ht_chk.get("has_hitech") and str(ht_chk.get("severity") or "") in ("高关注", "中关注"):
        conf, cs = _detail_conf(int(ht_chk.get("total_batches") or 1), gate, is_stats=True)
        out.append(_mk(
            str(ht_chk.get("severity") or "高关注"), conf, cs, "高新技术企业续期核查",
            str(ht_chk.get("status") or "高企证书续期预警"),
            str(ht_chk.get("summary") or "-"),
            str(ht_chk.get("action") or "立即核实高企重新认定受理回执与公示进度"),
        ))

    exp_act = int(f.get("expired_active_count") if f.get("expired_active_count") is not None else (f.get("expired_count") or 0))
    exp_sup = int(f.get("expired_superseded_count") or 0)
    exp90 = int(f.get("expiring_90_count") or 0)
    exp180 = int(f.get("expiring_180_count") or 0)
    val_cnt = int(f.get("valid_count") or 0)
    lt_cnt = int(f.get("long_term_count") or 0)
    unk = int(f.get("unknown_expiry_count") or 0)
    if exp_act > 0 or exp90 > 0 or exp180 > 0:
        conf, cs = _detail_conf(exp_act + exp90 + exp180, gate, is_stats=True)
        sup_txt = f"（另有 {exp_sup} 张历史旧证已换证覆盖）" if exp_sup > 0 else ""
        out.append(_mk(
            "高关注" if (exp_act > 0 or exp90 > 0) else "中关注", conf, cs, "五档证照效期与续证预警",
            f"检出未续期已过期 {exp_act} 项{sup_txt}、90天内临期 {exp90} 项、180天内预警 {exp180} 项，有效在期 {val_cnt} 项、长期有效 {lt_cnt} 项",
            "基于行政许可、高企认定、排污许可与荣誉资质五档效期倒计时扫描",
            "按 90 天内临期与未续期过期清单立即核查换证回执，提前规划 180 天内预警证照续期",
        ))
    elif unk > 0:
        conf, cs = _detail_conf(unk, gate)
        out.append(_mk(
            "中关注", conf, cs, "证书有效期缺失待核验",
            f"当前样本中有 {unk} 张证书/许可未返回明确截止日期，有效在期/长期有效共 {val_cnt + lt_cnt} 项",
            "公开登记未标注有效期时不可默认长期有效",
            "向企业索要核心行业准入许可证与体系证书扫描件核验真实有效期",
        ))

    if isinstance(dual, Mapping) and (dual.get("current_items") or dual.get("historical_items")):
        cur_items = dual.get("current_items") or []
        hist_items = dual.get("historical_items") or []
        conf, cs = _detail_conf(0, gate, is_l4=True)
        cur_txt = "；".join(str(x.get("label") or "") for x in cur_items[:2]) or "近12个月无新增处罚/严重违法"
        hist_txt = "；".join(str(x.get("label") or "") for x in hist_items[:2]) or "无12个月前历史处罚"
        out.append(_mk(
            "高关注" if cur_items else "提示参考", conf, cs, "行政处罚与严重违法失信记录",
            f"当前存续/近12个月：{cur_txt}；历史已结/12个月前：{hist_txt}",
            f"以 {dual.get('cutoff_date', '-')} 为日期分界，分别列出近12个月新增处罚和历史记录",
            "逐项对照近12个月的处罚决定及适用条款，核查是否影响高新技术企业复审、施工或环保许可及政府采购资格",
        ))

    for fd in (f.get("findings") or [])[:3]:
        conf, cs = _detail_conf(0, gate, is_stats=True)
        layer_clean = str(fd.get("layer") or "资质结构分析").replace("L3", "").replace("L4", "").strip()
        out.append(_mk(
            str(fd.get("risk_level") or "核心发现"), conf, cs, layer_clean,
            str(fd.get("title") or "-"),
            str(fd.get("evidence") or "-"),
            str(fd.get("action") or "对照招标准入与政策申报门槛逐项核验原件"),
        ))

    for cv in (f.get("cross_verifications") or [])[:2]:
        conf, cs = _detail_conf(0, gate, is_l4=True)
        out.append(_mk(
            str(cv.get("关注级别") or "提示参考"), conf, cs, f"{cv.get('核验维度', '合规关联核对')}",
            str(cv.get("核查结果") or "-"),
            "结合公开招投标、行政处罚与严重违法记录交叉核对",
            "核查环保及行业处罚决定是否导致资质吊销或影响高新技术企业复审",
        ))
    return out


def synthesize_qual_conclusions(report: Dict[str, Any]) -> Dict[str, Any]:
    """Synthesize top ranked, numbered, confidence-tagged, actionable conclusions from L3+L4 forensics."""
    if not isinstance(report, dict) or _is_blocked_or_empty(report):
        return report
    findings = _extract_findings(report)
    if not findings:
        return report
    return _apply_conclusions(
        report,
        "qual_forensics",
        findings,
        consolidated_limit_note="所有口径局限与样本边界已统一收口至本附录，结论严格基于已返回客观数据与标注置信度。",
    )
