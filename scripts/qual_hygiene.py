#!/usr/bin/env python3
"""First-step data hygiene (dedup, date normalization, long-term sentinel normalization) for qualification-skill."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Sequence, Tuple

_SENTINELS = {"", "-", "—", "--", "null", "none", "n/a", "暂无", "无", "未知"}
_LONG_TERM_WORDS = ("长期", "永久", "无固定期限", "长期有效")


def is_long_term_date(val: Any) -> bool:
    """Detect official long-term expiry sentinels such as 9999-12-31, 2099-12-31, or '长期有效'."""
    if val in (None, ""):
        return False
    s = str(val).strip()
    if not s:
        return False
    if any(w in s for w in _LONG_TERM_WORDS):
        return True
    m = re.search(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if m:
        yr = int(m.group(1))
        if yr >= 2099:
            return True
    return False


def norm_key(val: Any) -> str:
    if val in (None, ""):
        return ""
    s = str(val).strip().replace("（", "(").replace("）", ")").replace("　", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return "" if s.casefold() in _SENTINELS else s.casefold()


def clean_qual_payload(
    payload: Any,
    *,
    dataset: str,
    key_fields: Sequence[str],
    date_fields: Sequence[str] = (),
) -> Tuple[Any, Dict[str, Any]]:
    empty_audit = {
        "dataset": dataset,
        "raw_count": 0,
        "dedup_removed": 0,
        "clean_count": 0,
        "long_term_normalized": 0,
        "anomaly_count": 0,
        "anomalies": [],
    }
    if not isinstance(payload, Mapping) and not isinstance(payload, list):
        return payload, empty_audit
    list_key: str | None = None
    if isinstance(payload, list):
        rows = payload
    else:
        rows = []
        for k in ("resultList", "list", "items", "records", "data"):
            if isinstance(payload.get(k), list):
                list_key = k
                rows = payload[k]
                break
        if list_key is None:
            return payload, empty_audit

    raw_count = 0
    dedup_removed = 0
    long_term_normalized = 0
    seen: set[Tuple[str, ...]] = set()
    cleaned: List[Any] = []
    anomalies: List[Dict[str, str]] = []
    now_year = dt.datetime.now().year

    for raw in rows:
        if not isinstance(raw, Mapping):
            continue
        raw_count += 1
        row = dict(raw)
        for df in date_fields:
            dv = row.get(df)
            if isinstance(dv, str) and dv.strip():
                if is_long_term_date(dv):
                    if dv.strip() != "长期有效":
                        long_term_normalized += 1
                    row[df] = "长期有效"
                    continue
                m = re.search(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", dv)
                if m:
                    y, mo, da = int(m.group(1)), int(m.group(2)), int(m.group(3))
                    row[df] = f"{y:04d}-{mo:02d}-{da:02d}"
                    if y < 1950 or y > now_year + 50:
                        item_label = next((str(row.get(k)) for k in key_fields if row.get(k)), "-")
                        anomalies.append({"dataset": dataset, "item": item_label[:30], "issue": f"证照日期越界({dv})"})
        sig = tuple(norm_key(row.get(k)) for k in key_fields)
        # Only deduplicate when at least 2 key fields or a unique primary identifier match
        non_empty_parts = sum(1 for x in sig if x)
        if non_empty_parts >= 2 or (len(key_fields) == 1 and non_empty_parts == 1):
            if sig in seen:
                dedup_removed += 1
                continue
            seen.add(sig)
        cleaned.append(row)

    audit = {
        "dataset": dataset,
        "raw_count": raw_count,
        "dedup_removed": dedup_removed,
        "clean_count": len(cleaned),
        "long_term_normalized": long_term_normalized,
        "anomaly_count": len(anomalies),
        "anomalies": anomalies[:8],
    }
    if isinstance(payload, list):
        return cleaned, audit
    out = dict(payload)
    out[list_key] = cleaned
    return out, audit


def summarize_hygiene(audits: Sequence[Mapping[str, Any]]) -> Dict[str, Any]:
    raw_total = sum(int(a.get("raw_count") or 0) for a in audits)
    dedup_total = sum(int(a.get("dedup_removed") or 0) for a in audits)
    clean_total = sum(int(a.get("clean_count") or 0) for a in audits)
    lt_total = sum(int(a.get("long_term_normalized") or 0) for a in audits)
    anoms: List[Dict[str, str]] = []
    for a in audits:
        anoms.extend(a.get("anomalies") or [])
    parts = [f"核查资质与许可原始明细 {raw_total} 条，清洗后有效 {clean_total} 条"]
    if dedup_total:
        parts.append(f"去重剔除 {dedup_total} 条")
    if lt_total:
        parts.append(f"归一长期有效占位日（9999-12-31/2099-12-31 等）{lt_total} 处")
    if anoms:
        parts.append(f"标注日期异常 {len(anoms)} 处")

    findings_and_actions: List[Dict[str, str]] = []
    if dedup_total > 0:
        findings_and_actions.append({
            "问题类型": "重复证照记录归并",
            "发现情况": f"在原始 {raw_total} 条资质与许可明细中检出 {dedup_total} 条文号、事项及有效期完全一致的重复登记记录。",
            "处理方式": f"已按主体/证号/事项/有效期联合主键去重归并，保留 {clean_total} 条唯一有效记录参与效期分层统计。",
        })
    if lt_total > 0:
        findings_and_actions.append({
            "问题类型": "长期有效占位日期归一",
            "发现情况": f"行政许可公示记录中检出 {lt_total} 条使用 9999-12-31 或 2099-12-31 等远期占位符标注的长期许可。",
            "处理方式": "已自动归一标注为「长期有效」并归入长期有效分层，避免误报日期越界或扭曲到期倒计时统计。",
        })
    if anoms:
        sample = "；".join(f"{a.get('item', '-')}({a.get('issue', '-')})" for a in anoms[:3])
        findings_and_actions.append({
            "问题类型": "异常证照日期标定",
            "发现情况": f"共检出 {len(anoms)} 处超出常规有效区间的证照日期（{sample}）。",
            "处理方式": "已保留原值并在台账中标注提示，供招投标预审与合规核验时对照原件确认。",
        })
    if not findings_and_actions:
        findings_and_actions.append({
            "问题类型": "证照全量核查通过",
            "发现情况": f"已对本次采集的 {clean_total or raw_total} 条资质、许可、高企与排污记录执行去重与日期校验，未发现重复污染或越界日期。",
            "处理方式": "全部有效记录已按五档有效期状态完成规范分层并进入后续合规预警建模。",
        })

    return {
        "raw_records": raw_total,
        "raw_count": raw_total,
        "dedup_removed": dedup_total,
        "clean_records": clean_total,
        "clean_count": clean_total,
        "long_term_normalized": lt_total,
        "anomaly_count": len(anoms),
        "anomalies": anoms[:10],
        "findings_and_actions": findings_and_actions,
        "datasets": [dict(a) for a in audits],
        "summary_text": "；".join(parts) + "。",
    }
