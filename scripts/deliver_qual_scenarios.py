#!/usr/bin/env python3
"""Bespoke V2 multi-format deliverables for `compliance` and `compare` qualification scenarios.

Produces synchronized V2 delivery bundles (100% self-contained, offline ECharts SVG + 2x Retina DOCX charts):
  1. Flagship Dual-Mode HTML (Interactive Board + native @media print A4/PDF)
  2. Multi-sheet Excel Workbook (.xlsx) with live 5-tier date formulas in 「证照有效期预警台账」
  3. Editable Word Report (.docx) with institutional cover & 2x Retina embedded figures
  4. Executive IM Markdown Brief (.md)
"""
from __future__ import annotations

import datetime as dt
import html
import io
import json
import pathlib
import re
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
import openpyxl

from deliver_qual_workbook import _SEC_FONT, _banner, _table
from qual_scenarios import get_scenario_meta, resolve_scenario_mode
from risk_time_split import render_risk_dual_track_html
from static_charts import embed_static_charts
from v2_visual_kit import (
    DOMAIN_GLOSSARY,
    V2_ENHANCE_CSS,
    _extract_caliber,
    highlight_conclusion_html,
    highlight_conclusion_markdown,
    sanitize_scope_copy,
)

# --------------------------------------------------------------------------- #
# Scenario Glossaries
# --------------------------------------------------------------------------- #

_SCENARIO_GLOSSARY: Dict[str, List[Tuple[str, str]]] = {
    "standard": [
        ("证照有效期分类", "按公开记录中的有效期，将证照分为「已过期」「90天内临期」「91至180天内到期」「有效在期」「长期有效」五档，未披露截止日期单列为「未披露到期日（待原件核验）」，不推定失效。"),
        ("过期未见续证与历史换证记录", "对同一主体同类型证照（尤其高新技术企业认定与荣誉资质）进行多批次交叉比对，已由新批次覆盖的过期记录标注为「历史旧批」，仅将最新批次到期未见续证列为实质待续期风险。"),
        ("母子公司独立持证分列", "集团型企业查询支持补充采集核心运营子公司证照，并严格按「所属主体」独立分列；招投标资格预审与合同签约以实际投标/履约法人主体持证为准，不跨主体混同。"),
        ("长期有效日期", "行政许可公示库中常见 9999-12-31、2099-12-31 等远期占位日期，系统自动归一标注为「长期有效」，防止倒计时与效期统计失真。"),
        ("环保排污与高企/荣誉专项", "排污许可证核验许可编号、环保部门与有效期限；高企认定结合荣誉公示库交叉验证最新续期衔接；荣誉/专精特新/研发中心体现技术创新与政策准入背书。"),
        ("近期与历史处罚记录", "分别列出当前存续或近12个月新增的处罚，以及12个月以前的处罚记录。投标及履约限制以处罚决定和项目条款为依据。"),
    ],
    "compliance": [
        ("证照有效期分类", "将每项证照统一划分为「已过期」「90天内临期」「91至180天内到期」「有效在期」「长期有效」五档，未披露截止日单列为「未披露到期日（待原件核验）」。"),
        ("长期有效日期", "公开行政许可库中常见 9999-12-31、2099-12-31 等远期占位符，系统自动归一为「长期有效」，避免误报日期越界或扭曲倒计时。"),
        ("高企续期交叉核查", "结合高新技术企业认证库与荣誉资质公示库交叉比对最新批次状态，辨别已有新证覆盖的旧记录和最新批次已过期未见续证的记录。"),
        ("排污许可核查", "核验排污许可证编号、发证生态环保部门、有效期限与在期状态，并与排水许可、辐射/安全许可一并纳入环保行政合规审计。"),
        ("近期与历史处罚记录", "分别列出当前存续或近12个月新增的处罚，以及12个月以前的处罚记录。对照处罚决定及招标文件核查投标限制。"),
        ("换证公示时滞", "高企复审、医疗器械延续注册等审批流程在公开数据库可能存在更新延迟，已过期或临期记录请向主体索取受理回执或最新证照原件确认。"),
    ],
    "compare": [
        ("多主体同口径对标", "对参与对标的各候选企业按法定全称独立拉取公开资质、行政许可、排污许可、高企认定、招投标与行政处罚数据，严格遵循独立法人持证口径。"),
        ("资质与处罚参考分（推算）", "从资质体量与广度、行业与环保许可、科创高新荣誉、招采市场活跃度（相对归一化）及处罚与证照参考分五项列示。综合得分供比较公开资料，具体投标资格以招标文件为准。"),
        ("共同资质与独有门槛", "对比各候选主体的公开证书类别集合，识别各方均具备的基础合规交集，以及个别候选独有的证照（如特级施工、安许证、排污许可、高企）。"),
        ("处罚与证照参考分（推算）", "从100分起算。每条在列严重违法失信扣60分，近12个月新增处罚每条扣18分，较早的处罚每条扣6分。过期未见续证的证照每项扣2分，合计最多扣20分。最低得0分。"),
        ("五档效期横向对照", "将各候选方全量证照映射至统一五档效期台账，横向对比有效在期规模、长期许可沉淀与实质未续期过期缺口。"),
        ("按实际投标人核验证照", "资格预审与招投标评标以实际投标/签约法人主体持证为准，集团内兄弟单位或母公司资质不可直接替代投标人自身资质。"),
    ],
}


def _days_left_label(c: Mapping[str, Any], *, short: bool = False) -> str:
    dl = c.get("days_left")
    if isinstance(dl, int):
        if dl >= 0:
            return f"{dl} 天" if short else f"剩余 {dl} 天"
        return f"过期 {abs(dl)} 天" if short else f"已过期 {abs(dl)} 天"
    if short and c.get("alert_status") == "长期有效":
        return "长期"
    return "-"


def _opt_html(items: Sequence[str]) -> str:
    return "".join(f'<option value="{_esc(x)}">{_esc(x)}</option>' for x in items)


def _esc(val: Any) -> str:
    return html.escape("" if val is None else str(val), quote=True)


def _clean(val: Any, default: str = "-") -> str:
    if val in (None, "", [], {}):
        return default
    txt = sanitize_scope_copy(val)
    txt = re.sub(r"\*\*([^*\n]{1,120})\*\*", r"\1", txt)
    txt = re.sub(r"\s+", " ", txt).strip()
    return txt or default


def _chart_card(title: str, subtitle: str, spec: Mapping[str, Any]) -> str:
    spec_json = html.escape(json.dumps(spec, ensure_ascii=False), quote=True)
    sub_html = f'<div class="chart-sub">{_esc(subtitle)}</div>' if subtitle else ""
    return (
        '<div class="chart-card">'
        f'<div class="panel-title"><span>{_esc(title)}</span><span class="badge">离线矢量图</span></div>'
        f'{sub_html}'
        f'<div class="chart-canvas" data-chart="{_esc(spec.get("type", "bar"))}" data-spec="{spec_json}"></div>'
        '</div>'
    )


def _exec_strip_html(cards: Sequence[Mapping[str, Any]], gen_date: str, pill_text: str) -> str:
    parts: List[str] = []
    for c in cards[:4]:
        tone = str(c.get("tone") or "navy")
        cls = f"exec-card tone-{tone}" if tone in ("accent", "warn", "ok") else "exec-card"
        parts.append(
            f'<article class="{cls}">'
            f'<div class="exec-head"><span class="exec-tag">{_esc(c.get("tag", "核心研判"))}</span>'
            f'<strong class="exec-title">{_esc(c.get("title", ""))}</strong></div>'
            f'<div class="exec-body">{highlight_conclusion_html(c.get("body", ""))}</div>'
            '</article>'
        )
    return (
        '<section class="exec-strip" id="v2-exec">'
        '<div class="exec-strip-head">'
        f'<span class="exec-strip-pill">{_esc(pill_text)}</span>'
        f'<span class="exec-strip-meta">数据生成日期：{_esc(gen_date)} ｜ 多因子合规审计模型</span>'
        '</div>'
        f'<div class="exec-grid">{"".join(parts)}</div>'
        '</section>'
    )


def _bento_caliber_html(cf: Mapping[str, Any], sec_num: str = "01") -> str:
    pts = [str(p).strip() for p in (cf.get("attention_points") or []) if str(p or "").strip()]
    attn_cards = "".join(
        f'<div class="bv-attn-item"><span class="bv-attn-num">{i:02d}</span><span>{highlight_conclusion_html(pt)}</span></div>'
        for i, pt in enumerate(pts, start=1)
    )
    attn_block = (
        f'<div class="bv-cal-attn"><div class="bv-cal-k">需要注意的点</div><div class="bv-attn-grid">{attn_cards}</div></div>'
        if attn_cards else ""
    )
    return (
        '<section class="v2-sec" id="v2-caliber">'
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">{_esc(sec_num)}</span><h2 class="bv-sec-h2">口径与边界</h2></div>'
        '<p class="bv-sec-sub">明确本次核查的数据范围、公开参考依据以及阅读与使用边界。</p>'
        '</div><span class="v2-badge">数据范围 · 参考依据 · 注意事项</span></div>'
        '<div class="bv-bento-caliber">'
        '<div class="bv-cal-top">'
        f'<div class="bv-cal-box"><div class="bv-cal-k">数据范围</div><div class="bv-cal-v">{highlight_conclusion_html(cf.get("data_scope") or "-")}</div></div>'
        f'<div class="bv-cal-box ref"><div class="bv-cal-k">参考依据</div><div class="bv-cal-v">{highlight_conclusion_html(cf.get("reference_basis") or "-")}</div></div>'
        '</div>'
        f'{attn_block}'
        '</div></section>'
    )


def _hygiene_section_html(hyg: Mapping[str, Any], sec_num: str = "02") -> str:
    raw_c = int(hyg.get("raw_count") or hyg.get("raw_records") or 0)
    cln_c = int(hyg.get("clean_count") or hyg.get("clean_records") or 0)
    ded_c = int(hyg.get("dedup_removed") or 0)
    lt_c = int(hyg.get("long_term_normalized") or 0)
    ano_c = int(hyg.get("anomaly_count") or 0)
    findings = [dict(x) for x in (hyg.get("findings_and_actions") or []) if isinstance(x, Mapping)]
    if not findings:
        findings = [{
            "问题类型": "证照全量核查通过",
            "发现情况": f"已对本次采集的 {cln_c or raw_c} 条记录执行去重与效期校验。",
            "处理方式": "全部有效记录已按五档有效期完成规范分层并进入后续分析。",
        }]
    funnel_html = (
        '<div class="bv-funnel">'
        f'<div class="bv-fcard"><div class="bv-flbl">原始采集记录</div><div class="bv-fval">{raw_c} 条</div></div>'
        f'<div class="bv-fcard ok"><div class="bv-flbl">清洗有效可用</div><div class="bv-fval">{cln_c} 条</div></div>'
        f'<div class="bv-fcard info"><div class="bv-flbl">去重归并 / 长期归一</div><div class="bv-fval">{ded_c} / {lt_c}</div></div>'
        f'<div class="bv-fcard warn"><div class="bv-flbl">日期异常标定</div><div class="bv-fval">{ano_c} 处</div></div>'
        '</div>'
    )
    issue_cards = "".join(
        '<article class="bv-issue-card">'
        f'<div class="bv-issue-head"><span class="bv-issue-title">{_esc(it.get("问题类型") or "数据核查")}</span><span class="bv-issue-badge">已核查处理</span></div>'
        f'<div class="bv-issue-find"><strong>发现情况：</strong>{highlight_conclusion_html(it.get("发现情况") or "-")}</div>'
        f'<div class="bv-issue-fix"><strong>处理方式：</strong>{highlight_conclusion_html(it.get("处理方式") or "-")}</div>'
        '</article>'
        for it in findings
    )
    return (
        '<section class="v2-sec" id="v2-issues">'
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">{_esc(sec_num)}</span><h2 class="bv-sec-h2">数据问题发现以及处理方式</h2></div>'
        f'<p class="bv-sec-sub">{_esc(_clean(hyg.get("summary_text") or "已完成证照去重与有效期归一化。"))}</p>'
        '</div><span class="v2-badge">透明披露 · 自动净化</span></div>'
        f'{funnel_html}<div class="bv-issue-grid">{issue_cards}</div>'
        '</section>'
    )


def _risk_dual_section_html(dual: Mapping[str, Any], sec_num: str = "03") -> str:
    inner = render_risk_dual_track_html(dual)
    if not inner:
        cut = _esc(str(dual.get("cutoff_date") or "-"))
        verdict = _esc(str(dual.get("verdict") or "当前及历史公开记录中未见行政处罚或严重违法失信"))
        inner = (
            '<div class="risk-dual-track" style="margin:6px 0;padding:14px 16px;border-radius:10px;border:1px solid #bbf7d0;background:#f0fdf4;">'
            '<div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;margin-bottom:8px;">'
            '<strong style="font-size:14px;color:#14532d;">近期与历史处罚记录核验：未检出风险记录</strong>'
            f'<span style="font-size:12px;padding:2px 10px;border-radius:999px;background:#dcfce7;color:#166534;font-weight:700;">日期分界：{cut} ｜ {verdict}</span>'
            '</div>'
            '<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:10px;font-size:12px;">'
            '<div style="background:#ffffff;border:1px solid #bbf7d0;border-left:4px solid #16a34a;border-radius:8px;padding:9px 12px;color:#14532d;">'
            '<strong>当前存续 / 近12个月新增（0 条）：</strong>行政处罚 0 条、在列严重违法失信 0 条。</div>'
            '<div style="background:#ffffff;border:1px solid #cbd5e1;border-left:4px solid #64748b;border-radius:8px;padding:9px 12px;color:#334155;">'
            '<strong>历史已结 / 12个月前（0 条）：</strong>历史行政处罚 0 条、历史移出严重违法 0 条。</div>'
            '</div></div>'
        )
    return (
        '<section class="v2-sec" id="v2-risk-dual">'
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">{_esc(sec_num)}</span><h2 class="bv-sec-h2">风险时效分层（当前存续 / 近12个月 vs 历史已结）</h2></div>'
        '<p class="bv-sec-sub">严格区分当前仍在列/近12个月新增行政处罚与12个月前历史记录，避免历史陈案混淆当前准入与续证合规状态。</p>'
        '</div><span class="v2-badge">近12个月与历史记录</span></div>'
        f'{inner}'
        '</section>'
    )


def _glossary_section_html(glossary: Sequence[Tuple[str, str]], target: str, label: str, gen_at: str) -> str:
    items = "".join(
        f'<div class="bv-gloss-item"><div class="bv-gloss-term">{_esc(t)}</div><div class="bv-gloss-def">{_esc(d)}</div></div>'
        for t, d in glossary
    )
    return (
        '<section class="v2-sec" id="v2-glossary">'
        '<div class="bv-sec-head"><div>'
        '<div class="bv-sec-title-row"><span class="bv-sec-num">注释</span><h2 class="bv-sec-h2">指标口径与专业术语注释</h2></div>'
        '<p class="bv-sec-sub">对本报告涉及的效期分层口径、交叉核查逻辑与风险时效切分规则做统一解释。</p>'
        '</div><span class="v2-badge">阅读说明与术语表</span></div>'
        f'<div class="bv-gloss-grid">{items}</div>'
        '</section>'
        f'<footer class="v2-print-footer">{_esc(target)} · {_esc(label)}（A4 规范打印视图） · 生成日期 {_esc(gen_at)}</footer>'
    )


def _badge_for_status(st: str, superseded: bool = False) -> str:
    if st == "已过期":
        if superseded:
            return '<span class="st-pill st-muted">已过期 · 历史旧批</span>'
        return '<span class="st-pill st-red">已过期</span>'
    if st == "90天内临期":
        return '<span class="st-pill st-amb">90天内临期</span>'
    if st == "180天内预警":
        return '<span class="st-pill st-yel">180天内预警</span>'
    if st == "有效在期":
        return '<span class="st-pill st-ok">有效在期</span>'
    if st == "长期有效":
        return '<span class="st-pill st-sky">长期有效</span>'
    return f'<span class="st-pill st-muted">{_esc(st)}</span>'


def _html_shell(
    *,
    title: str,
    hero_h1: str,
    hero_sub: str,
    hero_pill: str,
    nav_links: Sequence[Tuple[str, str]],
    body_html: str,
    csv_filename: str,
    certs_for_js: Sequence[Mapping[str, Any]],
) -> str:
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""
    certs_json = json.dumps(list(certs_for_js), ensure_ascii=False).replace("</", "<\\/")
    nav_html = (
        '<nav class="v2-quicknav" aria-label="板块直达"><div class="v2-quicknav-in">'
        '<span style="font-size:11.5px;font-weight:700;color:var(--muted,#64748b);">板块直达：</span>'
        + "".join(f'<a class="v2-qlink" href="{h}">{_esc(l)}</a>' for h, l in nav_links)
        + '</div></nav>'
    )
    doc = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(title)}</title>
<style>
:root{{--bg:#f4f7fb;--card:#ffffff;--ink:#0f172a;--muted:#64748b;--navy:#0b3768;--accent:#0284c7;--border:#dbe5f0;--badge:#e8f2fc;--badge-fg:#0b4f94;}}
body.theme-dark{{--bg:#09111f;--card:#101c30;--ink:#e2e8f0;--muted:#94a3b8;--navy:#1d4ed8;--accent:#38bdf8;--border:#1e304d;--badge:#172b4d;--badge-fg:#93c5fd;}}
*{{box-sizing:border-box;}}
html{{scroll-behavior:smooth;}}
body{{margin:0;font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;background:var(--bg);color:var(--ink);line-height:1.55;}}
.topbar{{background:linear-gradient(120deg,#082040,#0b3768 62%,#0284c7);color:#fff;padding:20px 26px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:14px;}}
.topbar-title-row{{display:flex;align-items:center;gap:10px;flex-wrap:wrap;}}
.topbar h1{{margin:0;font-size:20px;letter-spacing:.2px;}}
.hero-pill{{background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.32);color:#fff;padding:2px 10px;border-radius:999px;font-size:11px;font-weight:700;}}
.sub{{font-size:12px;opacity:.9;margin-top:5px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}
.btn{{border:1px solid rgba(255,255,255,.35);background:rgba(255,255,255,.12);color:#fff;padding:7px 12px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn:hover{{background:rgba(255,255,255,.24);}}
.btn-primary{{background:#ffffff;color:#0b2952;border-color:#ffffff;font-weight:700;}}
.wrap{{max-width:1380px;margin:0 auto;padding:18px 20px 44px;display:flex;flex-direction:column;gap:16px;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(195px,1fr));gap:12px;}}
.kpi{{background:var(--card);border:1px solid var(--border);border-top:3px solid var(--navy);border-radius:10px;padding:13px 15px;}}
.kpi.tone-red{{border-top-color:#dc2626;}} .kpi.tone-amber{{border-top-color:#d97706;}} .kpi.tone-green{{border-top-color:#16a34a;}} .kpi.tone-sky{{border-top-color:#0284c7;}}
.kpi .label{{font-size:11.5px;color:var(--muted);font-weight:600;}}
.kpi .val{{font-size:21px;font-weight:800;color:var(--navy);margin:4px 0;font-variant-numeric:tabular-nums;}}
body.theme-dark .kpi .val{{color:var(--accent);}}
.kpi .hint{{font-size:11px;color:var(--muted);line-height:1.4;}}
.chart-grid{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px;}}
@media (max-width:920px){{.chart-grid{{grid-template-columns:1fr;}}}}
.chart-card{{background:var(--card);border:1px solid var(--border);border-radius:11px;padding:15px 17px;}}
.chart-sub{{font-size:11.5px;color:var(--muted);margin-bottom:6px;}}
.chart-canvas{{width:100%;height:290px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:8px;border-bottom:2px solid var(--border);padding-bottom:6px;display:flex;justify-content:space-between;align-items:center;gap:8px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11px;font-weight:700;}}
.data-tbl{{width:100%;border-collapse:collapse;font-size:12.5px;margin-top:6px;}}
.data-tbl th{{background:var(--navy);color:#fff;padding:8px 9px;text-align:left;font-weight:700;white-space:nowrap;}}
.data-tbl td{{padding:7px 9px;border-bottom:1px solid var(--border);vertical-align:top;line-height:1.5;}}
.data-tbl tr:nth-child(even) td{{background:rgba(15,58,110,.025);}}
.tbl-scroll{{overflow-x:auto;}}
.st-pill{{display:inline-block;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;white-space:nowrap;}}
.st-red{{background:#fee2e2;color:#b91c1c;}}
.st-amb{{background:#fef3c7;color:#92400e;}}
.st-yel{{background:#fef9c3;color:#854d0e;}}
.st-ok{{background:#dcfce7;color:#166534;}}
.st-sky{{background:#e0f2fe;color:#0369a1;}}
.st-muted{{background:#f1f5f9;color:#475569;}}
.alert-box{{border-radius:9px;padding:12px 15px;font-size:12.5px;line-height:1.65;border-left:4px solid #0b3768;background:#f8fafc;border:1px solid var(--border);border-left-width:4px;}}
.alert-box.ab-red{{background:#fff5f5;border-color:#fecaca;border-left-color:#dc2626;color:#7f1d1d;}}
.alert-box.ab-ok{{background:#f0fdf4;border-color:#bbf7d0;border-left-color:#16a34a;color:#14532d;}}
.alert-box.ab-amb{{background:#fffbeb;border-color:#fde68a;border-left-color:#d97706;color:#78350f;}}
.diff-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:12px;margin-top:8px;}}
.diff-card{{background:var(--bg);border:1px solid var(--border);border-top:3px solid var(--navy);border-radius:9px;padding:12px 14px;}}
.tag-cloud{{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px;}}
.tag-chip{{display:inline-block;padding:2px 9px;border-radius:6px;background:var(--card);border:1px solid var(--border);font-size:11.5px;color:var(--ink);}}
.tag-chip.shared{{background:#dcfce7;border-color:#86efac;color:#166534;font-weight:600;}}
.filter-bar{{display:flex;gap:10px;flex-wrap:wrap;align-items:end;margin:8px 0 10px;}}
.fgroup{{display:flex;flex-direction:column;gap:4px;min-width:140px;}}
.fgroup label{{font-size:11px;color:var(--muted);font-weight:600;}}
.fgroup select,.fgroup input{{padding:6px 9px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:12px;}}
.empty-notice{{padding:12px 14px;border-radius:8px;background:var(--bg);color:var(--muted);font-size:12.5px;border:1px dashed var(--border);}}
{V2_ENHANCE_CSS}
</style>
</head>
<body>
<header class="topbar">
  <div>
    <div class="topbar-title-row">
      <h1>{_esc(hero_h1)}</h1>
      <span class="hero-pill">{_esc(hero_pill)}</span>
    </div>
    <div class="sub">{_esc(hero_sub)}</div>
  </div>
  <div class="actions">
    <button class="btn" id="btnTheme" type="button">切换暗夜/晴空</button>
    <button class="btn" id="btnCsv" type="button">导出证照台账 CSV</button>
    <button class="btn btn-primary" onclick="window.print()" type="button">打印 / 导出 A4 PDF</button>
  </div>
</header>
{nav_html}
<main class="wrap">
{body_html}
</main>
<script>
const SCEN_CERTS = {certs_json};
(function(){{
  const btnT = document.getElementById('btnTheme');
  if(btnT) btnT.onclick = () => document.body.classList.toggle('theme-dark');
  const btnC = document.getElementById('btnCsv');
  if(btnC) btnC.onclick = () => {{
    const head = ['所属主体','证书大类','证书名称','级别/文号','发证机关','发布日期','截止日期','剩余天数','原始状态','五档效期状态','续证核查提示'];
    const lines = [head.join(',')].concat(SCEN_CERTS.map(c => [c.entity_group||'母公司本级',c.kind,c.name,c.level,c.authority,c.issue_date,c.expire_date,c.days_left??'-',c.raw_status,c.alert_status,c.renewal_note||'-'].map(v => '"'+String(v??'').replace(/"/g,'""')+'"').join(',')));
    const blob = new Blob(['\\uFEFF'+lines.join('\\n')], {{type:'text/csv;charset=utf-8;'}});
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = {json.dumps(csv_filename, ensure_ascii=False)}; a.click();
  }};
  const fEnt=document.getElementById('fEnt'), fKind=document.getElementById('fKind'), fAlert=document.getElementById('fAlert'), fKw=document.getElementById('fKw');
  const tbody=document.getElementById('ledgerBody'), cntEl=document.getElementById('ledgerCnt');
  function esc(s){{return String(s??'').replace(/[&<>"]/g,c=>({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}}[c]));}}
  function pill(st, sup){{
    if(st==='已过期') return sup?'<span class="st-pill st-muted">已过期 · 历史旧批</span>':'<span class="st-pill st-red">已过期</span>';
    if(st==='90天内临期') return '<span class="st-pill st-amb">90天内临期</span>';
    if(st==='180天内预警') return '<span class="st-pill st-yel">180天内预警</span>';
    if(st==='有效在期') return '<span class="st-pill st-ok">有效在期</span>';
    if(st==='长期有效') return '<span class="st-pill st-sky">长期有效</span>';
    return '<span class="st-pill st-muted">'+esc(st)+'</span>';
  }}
  function renderLedger(){{
    if(!tbody) return;
    const ent=fEnt?fEnt.value:'', kd=fKind?fKind.value:'', al=fAlert?fAlert.value:'', kw=fKw?fKw.value.trim().toLowerCase():'';
    const rows = SCEN_CERTS.filter(c=>{{
      const eg = c.entity_group||'母公司本级';
      if(ent && eg!==ent) return false;
      if(kd && c.kind!==kd) return false;
      if(al && c.alert_status!==al) return false;
      if(kw && !(eg+' '+c.name+' '+c.authority+' '+c.level+' '+(c.renewal_note||'')).toLowerCase().includes(kw)) return false;
      return true;
    }});
    if(cntEl) cntEl.textContent = rows.length;
    const shown = rows.slice(0, 180);
    tbody.innerHTML = shown.length ? shown.map(c=>{{
      const dTxt = (typeof c.days_left==='number') ? (c.days_left>=0 ? c.days_left+' 天' : '过期 '+Math.abs(c.days_left)+' 天') : (c.alert_status==='长期有效'?'长期':'-');
      return '<tr><td>'+esc(c.entity_group||'母公司本级')+'</td><td><span class="badge">'+esc(c.kind)+'</span></td><td><strong>'+esc(c.name)+'</strong></td><td>'+esc(c.authority)+'</td><td>'+esc(c.issue_date)+'</td><td>'+esc(c.expire_date)+'</td><td>'+esc(dTxt)+'</td><td>'+pill(c.alert_status,!!c.superseded)+'</td><td>'+esc(c.renewal_note||'-')+'</td></tr>';
    }}).join('') : '<tr><td colspan="9" style="text-align:center;color:#64748b;">当前筛选条件下无匹配证照记录。</td></tr>';
  }}
  [fEnt,fKind,fAlert,fKw].forEach(el=>{{ if(el) el.addEventListener('input', renderLedger); }});
}})();
</script>
<script>{vendor_js}</script>
<script>
(function(){{
  if(typeof echarts==='undefined'||typeof handaasChartOption!=='function') return;
  document.querySelectorAll('.chart-frame').forEach(function(frame){{
    var el=frame.querySelector('.chart-canvas'); if(!el) return;
    try{{var spec=JSON.parse(el.getAttribute('data-spec')||'{{}}');var opt=handaasChartOption(spec);if(!opt)return;var ch=echarts.init(el,null,{{renderer:'svg'}});ch.setOption(opt);frame.setAttribute('data-chart-state','ready');var st=frame.querySelector('.chart-status');if(st)st.textContent='';}}catch(e){{}}
  }});
}})();
</script>
</body>
</html>"""
    return embed_static_charts(doc, vendor_path)


# --------------------------------------------------------------------------- #
# 1A. Compliance Audit HTML (`--mode compliance`)
# --------------------------------------------------------------------------- #

def render_compliance_cockpit_html(payload: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    m = core.get("compliance_audit") or {}
    sname = str(m.get("subject_name") or (payload.get("subject") or {}).get("enterprise") or "目标企业")
    gen_at = str(ds.get("generated_at") or "")[:10] or str(m.get("as_of") or "-")
    meta = get_scenario_meta("compliance")

    qm = m.get("qual_expiry") or {}
    certs = list(qm.get("unified_certs") or [])
    ec = qm.get("expiry_counts") or {}
    ht_chk = m.get("hitech_renewal_check") or {}
    urgent = list(m.get("urgent_certs") or [])
    env_permits = list(m.get("env_core_permits") or [])
    lic_cats = list(m.get("license_category_summary") or [])
    ht_rows = list(m.get("hitech_audit_rows") or [])
    bid_corr = m.get("bidding_correlation") or {}
    pen_recs = list(m.get("penalty_records") or [])
    dual = m.get("risk_dual_track") or payload.get("risk_dual_track") or {}

    # Top KPI strip
    kpi_html = '<section class="kpi-grid">' + "".join(
        f'<div class="kpi tone-{_esc(k.get("tone", "navy"))}"><div class="label">{_esc(k.get("label"))}</div>'
        f'<div class="val">{_esc(k.get("value"))}</div><div class="hint">{_esc(k.get("hint"))}</div></div>'
        for k in (m.get("kpis") or [])
    ) + '</section>'

    # Charts (4 charts)
    tier_dist = [t for t in (qm.get("expiry_tier_dist") or []) if int(t.get("数量") or 0) > 0]
    cat_dist = list(qm.get("category_dist") or [])
    ht_ind = list(qm.get("hitech_industry") or [])
    year_trend = list(qm.get("cert_year_trend") or [])
    charts: List[str] = []
    if tier_dist:
        charts.append(_chart_card(
            "五档证照有效期倒计时分层（项）",
            "区分已过期、90天临期、180天预警、有效在期、长期有效与待核验",
            {
                "type": "bar", "orient": "v",
                "names": [str(r["状态分层"]) for r in tier_dist],
                "values": [int(r["数量"]) for r in tier_dist],
                "colors": [str(r["颜色"]) for r in tier_dist],
            },
        ))
    if cat_dist:
        charts.append(_chart_card(
            "资质与许可大类结构分布（条）",
            "按上游公开总量聚合企业资质、行政许可、高企认证与荣誉资质",
            {
                "type": "pie", "donut": True,
                "data": [{"name": str(r["资质类别"]), "value": int(r["数量"])} for r in cat_dist],
            },
        ))
    if ht_ind:
        charts.append(_chart_card(
            "高新技术领域覆盖分布（次）",
            f"基于全量 {len(qm.get('enterprise_records') or [])} 项企业资质提取",
            {
                "type": "bar", "orient": "h",
                "names": [str(r["高新技术领域"]) for r in ht_ind[:10]][::-1],
                "values": [int(r["覆盖次数"]) for r in ht_ind[:10]][::-1],
            },
        ))
    if len(lic_cats) >= 2:
        charts.append(_chart_card(
            "行政许可高频事项分布（Top 8）",
            "按许可事项聚合本次样本内有效与临期/过期结构",
            {
                "type": "bar", "orient": "h",
                "names": [str(r["name"])[:16] for r in lic_cats[:8]][::-1],
                "values": [int(r["total"]) for r in lic_cats[:8]][::-1],
            },
        ))
    elif len(year_trend) >= 2:
        charts.append(_chart_card(
            "企业资质获证年度趋势（项）",
            "按公开获证年度统计新增资质节奏",
            {
                "type": "line", "area": True,
                "x": [str(r["年份"]) for r in year_trend],
                "series": [{"name": "新增企业资质", "data": [int(r["数量"]) for r in year_trend]}],
            },
        ))
    charts_sec = (
        '<section class="v2-sec" id="v2-charts">'
        '<div class="bv-sec-head"><div>'
        '<div class="bv-sec-title-row"><span class="bv-sec-num">04</span><h2 class="bv-sec-h2">效期分布与资质结构可视化分析</h2></div>'
        '<p class="bv-sec-sub">直观展示五档到期倒计时分层、核心资质大类、高新技术领域与高频行政许可结构。</p>'
        '</div><span class="v2-badge">离线 ECharts 矢量图表</span></div>'
        f'<div class="chart-grid">{"".join(charts)}</div>'
        '</section>'
    ) if charts else ""

    # Section 05: High-Tech Enterprise Renewal Cross-Check & Honor Continuity
    ab_cls = "ab-red" if ht_chk.get("severity") == "高关注" else ("ab-amb" if ht_chk.get("severity") == "中关注" else "ab-ok")
    ht_tbl_html = ""
    if ht_rows:
        tr_s = "".join(
            f'<tr><td><span class="badge">{_esc(r.get("来源维度"))}</span></td>'
            f'<td><strong>{_esc(r.get("资质名称"))}</strong></td>'
            f'<td>{_esc(r.get("编号/级别"))}</td>'
            f'<td>{_esc(r.get("认定机构"))}</td>'
            f'<td>{_esc(r.get("生效/颁证日"))}</td>'
            f'<td>{_esc(r.get("截止日期"))}</td>'
            f'<td>{_esc(r.get("状态判定"))}</td></tr>'
            for r in ht_rows[:18]
        )
        ht_tbl_html = (
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>核查来源</th><th>资质/荣誉名称</th><th>编号/级别</th><th>认定机关</th><th>生效/颁证日</th><th>截止日期</th><th>状态判定</th>'
            f'</tr></thead><tbody>{tr_s}</tbody></table></div>'
        )
    else:
        ht_tbl_html = '<div class="empty-notice">当前主体公开库未返回高新技术企业认定或荣誉资质记录。</div>'

    ht_sec = (
        '<section class="v2-sec" id="v2-hitech">'
        '<div class="bv-sec-head"><div>'
        '<div class="bv-sec-title-row"><span class="bv-sec-num">05</span><h2 class="bv-sec-h2">高新技术企业续期交叉核查与荣誉延续性审计</h2></div>'
        '<p class="bv-sec-sub">比对高新技术企业证书和认定公示，查验最新批次的有效期。另行取得的荣誉按公示记载列示。</p>'
        '</div><span class="v2-badge">高企续证专项核验</span></div>'
        f'<div class="alert-box {ab_cls}"><strong>【{_esc(ht_chk.get("status") or "核查结论")}】</strong>'
        f'{highlight_conclusion_html(ht_chk.get("summary") or "-")}<br>'
        f'<strong>行动建议：</strong>{highlight_conclusion_html(ht_chk.get("action") or "-")}</div>'
        f'{ht_tbl_html}'
        '</section>'
    )

    # Section 06: Urgent Expiry Countdown Queue (P0/P1/P2)
    if urgent:
        urg_tr = "".join(
            f'<tr><td><span class="st-pill {"st-red" if "P0" in str(c.get("priority")) else ("st-amb" if "P1" in str(c.get("priority")) else "st-yel")}">{_esc(c.get("priority"))}</span></td>'
            f'<td><span class="badge">{_esc(c.get("kind"))}</span></td>'
            f'<td><strong>{_esc(c.get("name"))}</strong></td>'
            f'<td>{_esc(c.get("authority"))}</td>'
            f'<td>{_esc(c.get("expire_date"))}</td>'
            f'<td>{_esc(_days_left_label(c))}</td>'
            f'<td>{_badge_for_status(str(c.get("alert_status") or ""), bool(c.get("superseded")))}</td>'
            f'<td>{_esc(c.get("renewal_note"))}</td></tr>'
            for c in urgent[:45]
        )
        urg_body = (
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>处置优先级</th><th>大类</th><th>证照/许可事项</th><th>发证机关</th><th>截止日期</th><th>倒计时</th><th>预警分层</th><th>核查与续办建议</th>'
            f'</tr></thead><tbody>{urg_tr}</tbody></table></div>'
        )
    else:
        urg_body = '<div class="alert-box ab-ok"><strong>近期无待核查的到期记录。</strong>已查询的证照中，未见已过期未续证或180天内到期的记录。</div>'

    urgent_sec = (
        '<section class="v2-sec" id="v2-urgent">'
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">06</span><h2 class="bv-sec-h2">需优先续办的证照（共 {len(urgent)} 项）</h2></div>'
        '<p class="bv-sec-sub">依次列出已过期未见续证、90天内到期和91至180天内到期的证照。已查到后续证书的旧批次另列。</p>'
        '</div><span class="v2-badge">P0 / P1 / P2 续办优先队列</span></div>'
        f'{urg_body}'
        '</section>'
    )

    # Section 07: Environmental & Core Industry Permits + Bidding Eligibility Correlation
    env_tbl = ""
    if env_permits:
        env_tr = "".join(
            f'<tr><td><span class="badge">{_esc(c.get("kind"))}</span></td>'
            f'<td><strong>{_esc(c.get("name"))}</strong></td>'
            f'<td>{_esc(c.get("level"))}</td>'
            f'<td>{_esc(c.get("authority"))}</td>'
            f'<td>{_esc(c.get("issue_date"))}</td>'
            f'<td>{_esc(c.get("expire_date"))}</td>'
            f'<td>{_badge_for_status(str(c.get("alert_status") or ""), bool(c.get("superseded")))}</td></tr>'
            for c in env_permits[:30]
        )
        env_tbl = (
            f'<div class="panel-title"><span>环保排污与核心行业准入许可清单（检出 {len(env_permits)} 项，展示前 {min(30, len(env_permits))} 项）</span></div>'
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>证照类别</th><th>许可/证照名称</th><th>证号/文书号</th><th>发证机关</th><th>发证日期</th><th>有效期至</th><th>效期状态</th>'
            f'</tr></thead><tbody>{env_tr}</tbody></table></div>'
        )
    else:
        env_tbl = '<div class="empty-notice">本次未检出专项环保排污或强监管行业许可记录。</div>'

    bid_tbl = ""
    recent_bids = list(bid_corr.get("recent_bids") or [])
    if recent_bids:
        b_tr = "".join(
            f'<tr><td>{_esc(b.get("日期"))}</td><td><span class="badge">{_esc(b.get("角色"))}</span></td>'
            f'<td>{_esc(b.get("地区"))}</td><td>{_esc(b.get("标的物"))}</td><td>{_esc(b.get("项目标题"))}</td></tr>'
            for b in recent_bids
        )
        bid_tbl = (
            f'<div class="panel-title" style="margin-top:14px;"><span>招投标资格适配关联样本（累计公开标讯 {int(bid_corr.get("bid_total") or 0):,} 条）</span>'
            f'<span class="badge">{_esc(bid_corr.get("eligibility_verdict"))}</span></div>'
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>发布日期</th><th>参与角色</th><th>项目地区</th><th>核心标的物</th><th>项目公告标题</th>'
            f'</tr></thead><tbody>{b_tr}</tbody></table></div>'
        )
    pen_tbl = ""
    if pen_recs:
        p_tr = "".join(
            f'<tr><td>{_esc(str(p.get("punishDecisionDate") or "-")[:10])}</td><td><strong>{_esc(p.get("punishType") or "-")}</strong></td>'
            f'<td>{_esc(p.get("punishAuthority") or "-")}</td><td>{_esc(p.get("punishId") or "-")}</td><td>{_esc(str(p.get("punishContent") or "-")[:120])}</td></tr>'
            for p in pen_recs[:15]
        )
        pen_tbl = (
            f'<div class="panel-title" style="margin-top:14px;"><span>行政处罚核查明细（共 {len(pen_recs)} 条）</span></div>'
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>决定日期</th><th>违法事由</th><th>执法机关</th><th>文书号</th><th>处罚结果摘要</th>'
            f'</tr></thead><tbody>{p_tr}</tbody></table></div>'
        )

    env_bid_sec = (
        '<section class="v2-sec" id="v2-env-bid">'
        '<div class="bv-sec-head"><div>'
        '<div class="bv-sec-title-row"><span class="bv-sec-num">07</span><h2 class="bv-sec-h2">环保排污许可、核心行业准入与招投标资格关联</h2></div>'
        '<p class="bv-sec-sub">联动排污许可、强监管行业行政许可、招投标活跃标的与监管处罚，评估持续履约与投标资格适配性。</p>'
        '</div><span class="v2-badge">环保 · 行业准入 · 招采联动</span></div>'
        f'{env_tbl}{bid_tbl}{pen_tbl}'
        '</section>'
    )

    # Section 08: Full Filterable Certificate Expiry Ledger
    kinds_opt = sorted({str(c.get("kind") or "") for c in certs if c.get("kind")})
    alerts_opt = [st for st in ("已过期", "90天内临期", "180天内预警", "有效在期", "长期有效", "未披露到期日（待原件核验）") if any(c.get("alert_status") == st for c in certs)]
    initial_rows = certs[:120]
    if initial_rows:
        l_tr = "".join(
            f'<tr><td>{_esc(c.get("entity_group") or "母公司本级")}</td><td><span class="badge">{_esc(c.get("kind"))}</span></td>'
            f'<td><strong>{_esc(c.get("name"))}</strong></td><td>{_esc(c.get("authority"))}</td>'
            f'<td>{_esc(c.get("issue_date"))}</td><td>{_esc(c.get("expire_date"))}</td>'
            f'<td>{_esc(_days_left_label(c, short=True))}</td>'
            f'<td>{_badge_for_status(str(c.get("alert_status") or ""), bool(c.get("superseded")))}</td>'
            f'<td>{_esc(c.get("renewal_note"))}</td></tr>'
            for c in initial_rows
        )
        ledger_tbl = (
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>所属主体</th><th>证照大类</th><th>证照/许可名称</th><th>发证机关</th><th>发布日期</th><th>截止日期</th><th>剩余天数</th><th>五档状态</th><th>续证核查提示</th>'
            f'</tr></thead><tbody id="ledgerBody">{l_tr}</tbody></table></div>'
        )
    else:
        ledger_tbl = '<div class="empty-notice">当前未归集到证照明细记录。</div>'

    ledger_sec = (
        '<section class="v2-sec" id="v2-domain">'
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">08</span><h2 class="bv-sec-h2">全量证照有效期预警台账（共 <span id="ledgerCnt">{len(certs)}</span> 项）</h2></div>'
        '<p class="bv-sec-sub">支持按证照大类、五档效期状态与关键词实时筛选，点击顶部按钮可一键导出全量 CSV 台账。</p>'
        '</div><span class="v2-badge">交互筛选台账</span></div>'
        '<div class="filter-bar">'
        f'<div class="fgroup"><label>证照大类</label><select id="fKind"><option value="">全部大类</option>{_opt_html(kinds_opt)}</select></div>'
        f'<div class="fgroup"><label>五档效期状态</label><select id="fAlert"><option value="">全部状态</option>{_opt_html(alerts_opt)}</select></div>'
        '<div class="fgroup" style="flex:1;"><label>证照/发证机关/核查提示检索</label><input id="fKw" type="text" placeholder="输入医疗器械、高新技术、排污、排水..."></div>'
        '</div>'
        f'{ledger_tbl}'
        '</section>'
    )

    body = "\n".join([
        _exec_strip_html(m.get("executive_highlights") or [], gen_at, "核心合规审计研判摘要"),
        kpi_html,
        _bento_caliber_html(m.get("caliber_formal") or {}, "01"),
        _hygiene_section_html(m.get("data_hygiene") or {}, "02"),
        _risk_dual_section_html(dual, "03"),
        charts_sec,
        ht_sec,
        urgent_sec,
        env_bid_sec,
        ledger_sec,
        _glossary_section_html(_SCENARIO_GLOSSARY["compliance"], sname, meta["label"], gen_at),
    ])

    return _html_shell(
        title=f"{sname} · {meta['html_prefix']}",
        hero_h1=f"{sname} · {meta['label']}",
        hero_sub=f"审计基准日：{m.get('as_of', gen_at)} ｜ 证照 {len(certs)} 项（实质过期 {ec.get('expired_active', 0)} · 90天临期 {ec.get('expiring_90d', 0)} · 180天预警 {ec.get('expiring_180d', 0)} · 有效/长期 {ec.get('valid_total', 0)}）",
        hero_pill="证照效期预警 · 环保行政合规",
        nav_links=[
            ("#v2-exec", "核心审计研判"),
            ("#v2-caliber", "口径与边界"),
            ("#v2-issues", "数据清洗"),
            ("#v2-risk-dual", "近期与历史处罚记录"),
            ("#v2-charts", "效期图表"),
            ("#v2-hitech", "高企续期核查"),
            ("#v2-urgent", "紧急续办队列"),
            ("#v2-env-bid", "环保与招采关联"),
            ("#v2-domain", "全量效期台账"),
            ("#v2-glossary", "术语注释"),
        ],
        body_html=body,
        csv_filename=f"{sname}_证照有效期预警台账.csv",
        certs_for_js=certs,
    )


# --------------------------------------------------------------------------- #
# 1B. Multi-Bidder Qualification Admission Benchmark HTML (`--compare`)
# --------------------------------------------------------------------------- #

def render_compare_cockpit_html(payload: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    m = core.get("bidder_compare") or {}
    sname = str(m.get("subject_name") or (payload.get("subject") or {}).get("enterprise") or "多主体资质对标")
    gen_at = str(ds.get("generated_at") or "")[:10] or str(m.get("as_of") or "-")
    meta = get_scenario_meta("compare")

    bidders = list(m.get("bidders") or [])
    certs = list(m.get("unified_certs") or [])
    shared_types = list(m.get("shared_cert_types") or [])
    excl_list = list(m.get("exclusive_by_bidder") or [])
    pen_rows = list(m.get("penalty_comparison") or [])
    dual = m.get("risk_dual_track") or payload.get("risk_dual_track") or {}

    kpi_html = '<section class="kpi-grid">' + "".join(
        f'<div class="kpi tone-{_esc(k.get("tone", "navy"))}"><div class="label">{_esc(k.get("label"))}</div>'
        f'<div class="val">{_esc(k.get("value"))}</div><div class="hint">{_esc(k.get("hint"))}</div></div>'
        for k in (m.get("kpis") or [])
    ) + '</section>'

    # Charts (4 charts: Radar + Category Grouped Bar + 5-Tier Expiry Comparison + Bidding & Cleanliness)
    palette = ["#0b5ca8", "#059669", "#d97706", "#7c3aed", "#dc2626"]
    charts: List[str] = [
        _chart_card(
            "各候选资质与处罚参考得分",
            "前四项以候选中的最高值为基准换算。处罚与证照参考分按统一规则扣分。",
            {
                "type": "radar",
                "indicators": m.get("radar_indicators") or [],
                "series": m.get("radar_series") or [],
            },
        ),
        _chart_card(
            "核心资质与许可分项规模横向对比（条）",
            "对比各候选主体企业资质、行政许可、排污许可、高企认证与荣誉资质实采规模",
            {
                "type": "bar",
                "orient": "v",
                "names": ["企业资质", "行政许可", "排污许可", "高企认证", "荣誉资质"],
                "series": [
                    {
                        "name": b["short_name"],
                        "color": palette[i % len(palette)],
                        "data": [b["enterprise_count"], b["license_count"], b["pollution_count"], b["hitech_count"], b["honor_count"]],
                    }
                    for i, b in enumerate(bidders)
                ],
            },
        ),
        _chart_card(
            "五档证照有效期结构横向对比（项）",
            "对比各主体在实质过期、临期预警、有效在期与长期有效上的结构差异",
            {
                "type": "bar",
                "orient": "v",
                "names": [b["short_name"] for b in bidders],
                "series": [
                    {"name": "实质已过期", "color": "#dc2626", "data": [b["expired_active"] for b in bidders]},
                    {"name": "90/180天临期预警", "color": "#d97706", "data": [b["expiring_90d"] + b["expiring_180d"] for b in bidders]},
                    {"name": "有效在期", "color": "#059669", "data": [b["valid_count"] for b in bidders]},
                    {"name": "长期有效", "color": "#0284c7", "data": [b["long_term_count"] for b in bidders]},
                ],
            },
        ),
        _chart_card(
            "招投标活跃度与证书总量对照（项/条）",
            "综合对照公开证书总量、涵盖证书类别数与关联招投标总量",
            {
                "type": "bar",
                "orient": "v",
                "names": [b["short_name"] for b in bidders],
                "series": [
                    {"name": "公开证书总量", "color": "#0b3768", "data": [b["profile_total"] for b in bidders]},
                    {"name": "涵盖证书类别数", "color": "#0284c7", "data": [b["cert_type_count"] for b in bidders]},
                    {"name": "招投标关联记录", "color": "#059669", "data": [b["bid_total"] for b in bidders]},
                ],
            },
        ),
    ]
    charts_sec = (
        '<section class="v2-sec" id="v2-charts">'
        '<div class="bv-sec-head"><div>'
        '<div class="bv-sec-title-row"><span class="bv-sec-num">04</span><h2 class="bv-sec-h2">多主体资质实力与效期结构可视化对照</h2></div>'
        '<p class="bv-sec-sub">通过五维能力雷达、分项资质柱图、五档效期对比与招采规模直观识别候选方准入差距。</p>'
        '</div><span class="v2-badge">横向可视化对标</span></div>'
        f'<div class="chart-grid">{"".join(charts)}</div>'
        '</section>'
    )

    # Section 05: Side-by-Side Full Matrix
    if bidders:
        m_tr = "".join(
            f'<tr><td><strong>{_esc(b["short_name"])}</strong><div style="font-size:11px;color:var(--muted);">{_esc(b["name"])}</div></td>'
            f'<td><strong>{b["profile_total"]:,}</strong><div style="font-size:11px;color:var(--muted);">近1年 +{b["recent_year"]} / {b["cert_type_count"]}类</div></td>'
            f'<td>{b["enterprise_count"]} / {b["honor_count"]}</td>'
            f'<td>{b["license_count"]} / {b["pollution_valid"]}({b["pollution_count"]})</td>'
            f'<td>{_esc(b["hitech_status"])}</td>'
            f'<td>有效 {b["valid_total"]} / 临期 {b["expiring_90d"] + b["expiring_180d"]} / 实质过期 {b["expired_active"]}</td>'
            f'<td>{b["bid_total"]:,} 条</td>'
            f'<td><span class="st-pill {"st-red" if b["penalty_current_12m"] > 0 else "st-ok"}">近12月 {b["penalty_current_12m"]} / 历史 {b["penalty_historical"]}</span></td>'
            f'<td><strong>约 {b["composite_score"]}</strong><div style="font-size:11px;color:var(--muted);">处罚与证照参考分 {b["clean_score"]}</div></td></tr>'
            for b in bidders
        )
        matrix_html = (
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>投标候选主体</th><th>证书总量/近1年</th><th>企业资质/荣誉</th><th>行政许可/有效排污</th><th>高企状态</th><th>五档效期概览</th><th>招投标总量</th><th>近12个月及历史处罚</th><th>相对综合分</th>'
            f'</tr></thead><tbody>{m_tr}</tbody></table></div>'
        )
    else:
        matrix_html = '<div class="empty-notice">未提供候选主体对比数据。</div>'

    matrix_sec = (
        '<section class="v2-sec" id="v2-matrix">'
        '<div class="bv-sec-head"><div>'
        '<div class="bv-sec-title-row"><span class="bv-sec-num">05</span><h2 class="bv-sec-h2">各候选企业公开资质对照</h2></div>'
        '<p class="bv-sec-sub">同口径横向展开各候选方的证书数量、企业资质、环保许可、高新技术企业认定、证照有效期、招投标与处罚记录。</p>'
        '</div><span class="v2-badge">核心准入对照表</span></div>'
        f'{matrix_html}'
        '</section>'
    )

    # Section 06: Certificate Type Diff (Shared vs Exclusive)
    shared_chips = "".join(f'<span class="tag-chip shared">{_esc(t)}</span>' for t in shared_types) or '<span class="tag-chip">各方无交集类别</span>'
    excl_cards = "".join(
        '<div class="diff-card">'
        f'<div style="display:flex;justify-content:space-between;align-items:center;"><strong>{_esc(ex["short_name"])} 独有证书类别</strong>'
        f'<span class="badge">独有 {ex["exclusive_count"]} / 总 {ex["total_types"]} 类</span></div>'
        '<div class="tag-cloud">'
        + ("".join(f'<span class="tag-chip">{_esc(t)}</span>' for t in ex["exclusive_types"][:24]) or '<span class="tag-chip">无独有证书类别</span>')
        + '</div></div>'
        for ex in excl_list
    )
    diff_sec = (
        '<section class="v2-sec" id="v2-diff">'
        '<div class="bv-sec-head"><div>'
        '<div class="bv-sec-title-row"><span class="bv-sec-num">06</span><h2 class="bv-sec-h2">证书类别交集与独有准入门槛对照</h2></div>'
        '<p class="bv-sec-sub">对比候选主体的全量证书类别集合，列出共同持有和部分候选独有的证照。</p>'
        '</div><span class="v2-badge">证照类别对照</span></div>'
        f'<div class="diff-card" style="border-top-color:#16a34a;"><strong>各方共同持有基础资质（共 {len(shared_types)} 类）</strong><div class="tag-cloud">{shared_chips}</div></div>'
        f'<div class="diff-grid">{excl_cards}</div>'
        '</section>'
    )

    # Section 07: Penalty Dual-Track Side-by-Side Detail
    if pen_rows:
        p_tr = "".join(
            f'<tr><td><strong>{_esc(r.get("主体简称"))}</strong></td>'
            f'<td><span class="st-pill {"st-red" if "当前" in str(r.get("时效轨道")) else "st-muted"}">{_esc(r.get("时效轨道"))}</span></td>'
            f'<td>{_esc(r.get("处罚决定日"))}</td><td>{_esc(r.get("违法类型"))}</td>'
            f'<td>{_esc(r.get("执法机关"))}</td><td>{_esc(r.get("文书号"))}</td><td>{_esc(r.get("处罚摘要"))}</td></tr>'
            for r in pen_rows[:25]
        )
        pen_body = (
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>所属主体</th><th>记录时段</th><th>决定日期</th><th>违法类型/事由</th><th>执法机关</th><th>文书号</th><th>处罚结果摘要</th>'
            f'</tr></thead><tbody>{p_tr}</tbody></table></div>'
        )
    else:
        pen_body = '<div class="alert-box ab-ok"><strong>已查询的处罚记录：</strong>参与对标的各候选主体在当前及历史公开记录中均未检出行政处罚或严重违法失信记录。</div>'

    pen_sec = (
        '<section class="v2-sec" id="v2-penalties">'
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">07</span><h2 class="bv-sec-h2">行政处罚与严重违法失信明细对照（共 {len(pen_rows)} 条）</h2></div>'
        '<p class="bv-sec-sub">逐条比对各候选主体近12个月新增处罚与12个月前历史处罚事由，辅助招投标信用分与禁入条款复核。</p>'
        '</div><span class="v2-badge">各候选处罚记录</span></div>'
        f'{pen_body}'
        '</section>'
    )

    # Section 08: Unified Cross-Bidder Filterable Expiry Ledger
    ents_opt = [b["short_name"] for b in bidders]
    kinds_opt = sorted({str(c.get("kind") or "") for c in certs if c.get("kind")})
    alerts_opt = [st for st in ("已过期", "90天内临期", "180天内预警", "有效在期", "长期有效", "未披露到期日（待原件核验）") if any(c.get("alert_status") == st for c in certs)]
    init_rows = certs[:120]
    if init_rows:
        l_tr = "".join(
            f'<tr><td><strong>{_esc(c.get("entity_group"))}</strong></td><td><span class="badge">{_esc(c.get("kind"))}</span></td>'
            f'<td>{_esc(c.get("name"))}</td><td>{_esc(c.get("authority"))}</td>'
            f'<td>{_esc(c.get("issue_date"))}</td><td>{_esc(c.get("expire_date"))}</td>'
            f'<td>{_esc(_days_left_label(c, short=True))}</td>'
            f'<td>{_badge_for_status(str(c.get("alert_status") or ""), bool(c.get("superseded")))}</td>'
            f'<td>{_esc(c.get("renewal_note"))}</td></tr>'
            for c in init_rows
        )
        ledger_tbl = (
            '<div class="tbl-scroll"><table class="data-tbl"><thead><tr>'
            '<th>候选主体</th><th>证照大类</th><th>证照/许可名称</th><th>发证机关</th><th>发布日期</th><th>截止日期</th><th>剩余天数</th><th>五档状态</th><th>续证核查提示</th>'
            f'</tr></thead><tbody id="ledgerBody">{l_tr}</tbody></table></div>'
        )
    else:
        ledger_tbl = '<div class="empty-notice">未归集到跨主体证照明细。</div>'

    ledger_sec = (
        '<section class="v2-sec" id="v2-domain">'
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">08</span><h2 class="bv-sec-h2">跨主体全量证照效期对照台账（共 <span id="ledgerCnt">{len(certs)}</span> 项）</h2></div>'
        '<p class="bv-sec-sub">支持按候选主体、证照大类与五档效期状态交叉筛选，一键导出 CSV 台账供评标组复核。</p>'
        '</div><span class="v2-badge">跨主体交互台账</span></div>'
        '<div class="filter-bar">'
        f'<div class="fgroup"><label>候选主体</label><select id="fEnt"><option value="">全部主体</option>{_opt_html(ents_opt)}</select></div>'
        f'<div class="fgroup"><label>证照大类</label><select id="fKind"><option value="">全部大类</option>{_opt_html(kinds_opt)}</select></div>'
        f'<div class="fgroup"><label>五档效期状态</label><select id="fAlert"><option value="">全部状态</option>{_opt_html(alerts_opt)}</select></div>'
        '<div class="fgroup" style="flex:1;"><label>关键词检索</label><input id="fKw" type="text" placeholder="输入排污、高新、施工、许可、机关..."></div>'
        '</div>'
        f'{ledger_tbl}'
        '</section>'
    )

    body = "\n".join([
        _exec_strip_html(m.get("executive_highlights") or [], gen_at, "多投标主体资质准入核心研判"),
        kpi_html,
        _bento_caliber_html(m.get("caliber_formal") or {}, "01"),
        _hygiene_section_html(m.get("data_hygiene") or {}, "02"),
        _risk_dual_section_html(dual, "03"),
        charts_sec,
        matrix_sec,
        diff_sec,
        pen_sec,
        ledger_sec,
        _glossary_section_html(_SCENARIO_GLOSSARY["compare"], sname, meta["label"], gen_at),
    ])

    return _html_shell(
        title=f"{sname} · {meta['html_prefix']}",
        hero_h1=f"{sname} · {meta['label']}",
        hero_sub=f"对标基准日：{m.get('as_of', gen_at)} ｜ 对标主体：{len(bidders)} 家 ｜ 合计查到证照 {len(certs)} 项",
        hero_pill="多投标主体准入对标 · 同口径评审",
        nav_links=[
            ("#v2-exec", "核心对标研判"),
            ("#v2-caliber", "口径与边界"),
            ("#v2-issues", "数据清洗"),
            ("#v2-risk-dual", "近期与历史处罚记录"),
            ("#v2-charts", "能力对比图"),
            ("#v2-matrix", "资质对照表"),
            ("#v2-diff", "证照类别差异"),
            ("#v2-penalties", "处罚明细对照"),
            ("#v2-domain", "跨主体效期台账"),
            ("#v2-glossary", "术语注释"),
        ],
        body_html=body,
        csv_filename=f"{sname}_多主体证照有效期对标台账.csv",
        certs_for_js=certs,
    )


# --------------------------------------------------------------------------- #
# 2. Multi-Sheet Excel Workbooks (`compliance` & `compare`)
# --------------------------------------------------------------------------- #

def _write_expiry_ledger_sheet(wb: openpyxl.Workbook, title: str, subject_name: str, certs: Sequence[Mapping[str, Any]]) -> Tuple[str, int, int]:
    ws = wb.create_sheet(title)
    r = _banner(ws, 11, f"{subject_name} · 证照有效期预警台账（五档动态公式追踪）", "G 列为截止日期（9999-12-31/2099-12-31 已归一为「长期有效」）；H/J 列使用 Excel 公式动态计算剩余天数与五档预警状态。")
    c_start = r + 1
    rows: List[List[Any]] = []
    for idx, c in enumerate(certs):
        rr = c_start + idx
        exp_val: Any = "-"
        if c.get("expire_date") == "长期有效":
            exp_val = "长期有效"
        elif c.get("expire_date_obj"):
            exp_val = dt.date.fromisoformat(str(c["expire_date_obj"]))
        elif c.get("expire_date") not in (None, "", "-"):
            exp_val = str(c["expire_date"])
        rows.append([
            c.get("entity_group") or "母公司本级",
            c.get("kind"),
            c.get("name"),
            c.get("level"),
            c.get("authority"),
            c.get("issue_date"),
            exp_val,
            f'=IF(G{rr}="长期有效","长期",IF(ISNUMBER(G{rr}),G{rr}-TODAY(),"未披露"))',
            c.get("raw_status"),
            f'=IF(G{rr}="长期有效","长期有效",IF(ISNUMBER(H{rr}),IF(H{rr}<0,"已过期",IF(H{rr}<=90,"90天内临期",IF(H{rr}<=180,"180天内预警","有效在期"))),IF(OR(ISNUMBER(SEARCH("过期",I{rr})),ISNUMBER(SEARCH("失效",I{rr}))),"已过期","未披露到期日")))',
            c.get("renewal_note") or "-",
        ])
    _table(
        ws, r,
        ["所属主体", "证书大类", "资质/许可名称", "级别/文号", "发证/发布机关", "颁证/发布日期", "有效期至", "剩余天数", "原始状态", "五档动态预警", "续证与核查提示"],
        rows,
        [20, 14, 30, 22, 24, 14, 14, 12, 14, 16, 30],
        wrap_cols={1, 3, 4, 5, 11}, center_cols={2, 6, 7, 8, 10}, status_col=10,
    )
    ws.freeze_panes = "A5"
    return title, c_start, max(c_start, c_start + len(rows) - 1)


def _write_caliber_hygiene_sheet(
    wb: openpyxl.Workbook,
    subject_name: str,
    cf: Mapping[str, Any],
    hyg: Mapping[str, Any],
    glossary: Sequence[Tuple[str, str]],
) -> None:
    _ = hyg
    ws = wb.create_sheet("口径与术语注释")
    r = _banner(ws, 3, f"{subject_name} · 口径与边界及专业术语注释", "统一列明数据范围、公开参考依据、注意事项与指标定义。")
    ws.cell(r, 1, "一、口径与边界").font = _SEC_FONT
    r = _table(
        ws, r + 1,
        ["口径项", "详细说明"],
        [
            ["数据范围", sanitize_scope_copy(_clean(cf.get("data_scope"))).replace("接口原始精度", "原始披露精度")],
            ["参考依据", sanitize_scope_copy(_clean(cf.get("reference_basis"))).replace("接口原始精度", "原始披露精度")],
            ["需要注意的点", sanitize_scope_copy(_clean(cf.get("attention_text"))).replace("接口原始精度", "原始披露精度")],
        ],
        [22, 86], wrap_cols={2},
    )
    ws.cell(r, 1, "二、指标口径与专业术语注释").font = _SEC_FONT
    _table(
        ws, r + 1,
        ["专业术语 / 指标", "口径定义与解读提示"],
        [[t, d] for t, d in glossary],
        [28, 82], wrap_cols={2},
    )
    ws.freeze_panes = "A5"


def build_compliance_workbook(payload: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    core = payload.get("core_analysis") or {}
    m = core.get("compliance_audit") or {}
    sname = str(m.get("subject_name") or (payload.get("subject") or {}).get("enterprise") or "目标企业")
    qm = m.get("qual_expiry") or {}
    certs = list(qm.get("unified_certs") or [])
    ht_chk = m.get("hitech_renewal_check") or {}
    urgent = list(m.get("urgent_certs") or [])
    env_permits = list(m.get("env_core_permits") or [])
    lic_cats = list(m.get("license_category_summary") or [])
    ht_rows = list(m.get("hitech_audit_rows") or [])
    bid_corr = m.get("bidding_correlation") or {}
    pen_recs = list(m.get("penalty_records") or [])
    dual = m.get("risk_dual_track") or payload.get("risk_dual_track") or {}

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "合规审计总览"

    # Write Sheet 2 first? Let's write Sheet 1 with formulas referencing '证照有效期预警台账'
    s2_name = "证照有效期预警台账"
    c_start = 5
    c_end = max(c_start, c_start + len(certs) - 1)

    r = _banner(ws1, 4, f"{sname} · 证照效期预警与环保行政合规审计总览", f"审计基准日：{m.get('as_of', '-')} ｜ 关联「{s2_name}」实时日期公式。")
    ws1.cell(r, 1, f"一、五档证照有效期实时统计（动态关联「{s2_name}」）").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["预警指标", "动态计数/公式", "预警指标", "动态计数/公式"],
        [
            ["已查到的证照总数", f"=COUNTA('{s2_name}'!C{c_start}:C{c_end})" if certs else 0, "有效在期（>180天）", f"=COUNTIF('{s2_name}'!J{c_start}:J{c_end},\"有效在期\")" if certs else 0],
            ["90天内临期预警", f"=COUNTIF('{s2_name}'!J{c_start}:J{c_end},\"90天内临期\")" if certs else 0, "180天内预警", f"=COUNTIF('{s2_name}'!J{c_start}:J{c_end},\"180天内预警\")" if certs else 0],
            ["已过期证照总计", f"=COUNTIF('{s2_name}'!J{c_start}:J{c_end},\"已过期\")" if certs else 0, "长期有效许可", f"=COUNTIF('{s2_name}'!J{c_start}:J{c_end},\"长期有效\")" if certs else 0],
            ["未披露到期日(待核验)", f"=COUNTIF('{s2_name}'!J{c_start}:J{c_end},\"未披露到期日\")" if certs else 0, "招标准入结论", _clean(bid_corr.get("eligibility_verdict"))],
        ],
        [24, 30, 24, 36], wrap_cols={4}, center_cols={2},
    )
    ws1.cell(r, 1, "二、核心审计研判结论").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["研判维度", "结论标题", "核心证据与行动建议"],
        [[c.get("tag"), c.get("title"), _clean(c.get("body"))] for c in (m.get("executive_highlights") or [])],
        [18, 32, 64], wrap_cols={2, 3},
    )
    ws1.cell(r, 1, "三、高新技术企业续期交叉核查").font = _SEC_FONT
    _table(
        ws1, r + 1,
        ["核查项", "核查结果"],
        [
            ["高企续期判定", _clean(ht_chk.get("status"))],
            ["最新证书编号与有效期", f"{_clean(ht_chk.get('latest_cert_id'))}（{_clean(ht_chk.get('latest_publish_date'))} 至 {_clean(ht_chk.get('latest_expire_date'))}，原始状态：{_clean(ht_chk.get('latest_raw_status'))}）"],
            ["荣誉资质库交叉核对", _clean(ht_chk.get("honor_latest_expire"))],
            ["综合证据摘要", _clean(ht_chk.get("summary"))],
            ["合规处置建议", _clean(ht_chk.get("action"))],
        ],
        [24, 86], wrap_cols={2},
    )
    ws1.freeze_panes = "A5"

    # Sheet 2: 证照有效期预警台账 (explicitly required sheet name!)
    _write_expiry_ledger_sheet(wb, s2_name, sname, certs)

    # Sheet 3: 紧急续办与高企核查
    ws3 = wb.create_sheet("紧急续办与高企核查")
    r3 = _banner(ws3, 7, f"{sname} · 紧急续办优先队列与高企/荣誉延续性审计", "按 P0/P1/P2 优先队列梳理未续期过期与 90/180 天临期证照，并交叉对照高企与荣誉库。")
    ws3.cell(r3, 1, f"一、紧急续办与过期处置队列（共 {len(urgent)} 项）").font = _SEC_FONT
    r3 = _table(
        ws3, r3 + 1,
        ["优先级", "证照大类", "证照名称", "发证机关", "截止日期", "预警状态", "核查与续办建议"],
        [[c.get("priority"), c.get("kind"), c.get("name"), c.get("authority"), c.get("expire_date"), c.get("alert_status"), c.get("renewal_note")] for c in urgent],
        [16, 14, 30, 24, 14, 15, 32], wrap_cols={3, 4, 7}, center_cols={1, 2, 5, 6}, status_col=6,
    )
    ws3.cell(r3, 1, "二、高新技术企业认证与荣誉资质交叉核对时间轴").font = _SEC_FONT
    _table(
        ws3, r3 + 1,
        ["核查来源", "资质名称", "编号/级别", "认定机关", "生效/颁证日", "截止日期", "状态判定"],
        [[x.get("来源维度"), x.get("资质名称"), x.get("编号/级别"), x.get("认定机构"), x.get("生效/颁证日"), x.get("截止日期"), x.get("状态判定")] for x in ht_rows],
        [20, 22, 22, 26, 14, 18, 26], wrap_cols={2, 4, 7}, center_cols={5, 6},
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: 环保排污与行政许可审计
    ws4 = wb.create_sheet("环保排污与行政许可审计")
    r4 = _banner(ws4, 7, f"{sname} · 环保排污许可与核心行业准入许可审计", "重点覆盖排污许可证、医疗器械/生产经营/排水环保等核心强监管许可。")
    ws4.cell(r4, 1, "一、环保排污与核心行业准入许可明细").font = _SEC_FONT
    r4 = _table(
        ws4, r4 + 1,
        ["证照类别", "证照/许可名称", "证号/文书号", "发证机关", "发证日期", "有效期至", "五档状态"],
        [[c.get("kind"), c.get("name"), c.get("level"), c.get("authority"), c.get("issue_date"), c.get("expire_date"), c.get("alert_status")] for c in env_permits],
        [14, 32, 22, 26, 14, 14, 16], wrap_cols={2, 3, 4}, center_cols={1, 5, 6, 7}, status_col=7,
    )
    ws4.cell(r4, 1, "二、行政许可高频事项统计").font = _SEC_FONT
    _table(
        ws4, r4 + 1,
        ["许可事项", "样本条数", "有效/长期", "90/180天临期", "已过期"],
        [[x["name"], x["total"], x["valid_or_lt"], x["expiring"], x["expired"]] for x in lic_cats],
        [36, 14, 14, 16, 14], center_cols={2, 3, 4, 5},
    )
    ws4.freeze_panes = "A5"

    # Sheet 5: 企业资质与招采处罚核对
    ws5 = wb.create_sheet("企业资质与招采处罚核对")
    r5 = _banner(ws5, 7, f"{sname} · 全量企业资质、招投标关联与近期与历史处罚记录", f"企业资质全量归集 {len(qm.get('enterprise_records') or [])} 项；记录日期分界：{dual.get('cutoff_date', '-')}。")
    ws5.cell(r5, 1, "一、全量企业资质明细").font = _SEC_FONT
    r5 = _table(
        ws5, r5 + 1,
        ["所属主体", "资质类型", "资质类别聚类", "资质级别", "发布单位", "发布日期", "获证年度"],
        [[x.get("所属主体") or "母公司本级", x.get("资质类型"), x.get("资质类别聚类"), x.get("资质级别"), x.get("发布单位"), x.get("发布日期"), x.get("获证年度")] for x in (qm.get("enterprise_records") or [])],
        [20, 28, 22, 12, 28, 14, 12], wrap_cols={2, 5}, center_cols={4, 6, 7},
    )
    ws5.cell(r5, 1, f"二、行政处罚与严重违法失信明细（综合研判：{_clean(dual.get('verdict'))}）").font = _SEC_FONT
    cutoff = str(dual.get("cutoff_date") or "")
    p_rows = [
        [
            "当前/近12个月新增" if (cutoff and str(p.get("punishDecisionDate") or "")[:10] >= cutoff) else "历史/12个月前",
            str(p.get("punishDecisionDate") or "-")[:10],
            p.get("punishType") or "-",
            p.get("punishAuthority") or "-",
            f"{p.get('punishId') or '-'}：{str(p.get('punishContent') or '-')[:140]}",
        ]
        for p in pen_recs
    ] or [["当前及历史均无记录", "-", "行政处罚 0 条、严重违法失信 0 条", "公开监管公示库", "已查询的处罚记录"]]
    r5 = _table(ws5, r5 + 1, ["记录时段", "处罚决定日", "违法事由", "执法机关", "文书号与摘要"], p_rows, [20, 14, 28, 26, 48], wrap_cols={3, 4, 5}, center_cols={1, 2})
    if bid_corr.get("recent_bids"):
        ws5.cell(r5, 1, f"三、招投标关联样本（累计公开标讯 {int(bid_corr.get('bid_total') or 0):,} 条）").font = _SEC_FONT
        _table(
            ws5, r5 + 1,
            ["发布日期", "角色", "地区", "核心标的物", "项目公告标题"],
            [[b["日期"], b["角色"], b["地区"], b["标的物"], b["项目标题"]] for b in bid_corr["recent_bids"]],
            [14, 12, 14, 28, 52], wrap_cols={4, 5}, center_cols={1, 2, 3},
        )
    ws5.freeze_panes = "A5"

    # Sheet 6: 口径与数据清洗说明
    _write_caliber_hygiene_sheet(wb, sname, m.get("caliber_formal") or {}, m.get("data_hygiene") or {}, _SCENARIO_GLOSSARY["compliance"])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


def build_compare_workbook(payload: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    core = payload.get("core_analysis") or {}
    m = core.get("bidder_compare") or {}
    sname = str(m.get("subject_name") or "多主体资质对标")
    bidders = list(m.get("bidders") or [])
    certs = list(m.get("unified_certs") or [])
    shared_types = list(m.get("shared_cert_types") or [])
    excl_list = list(m.get("exclusive_by_bidder") or [])
    pen_rows = list(m.get("penalty_comparison") or [])

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "多主体准入对标总览"
    r = _banner(ws1, 9, f"{sname} · 多投标主体资质准入横向对标总览", f"对标基准日：{m.get('as_of', '-')} ｜ 严格按独立法人主体全称同口径拉取对比。")
    ws1.cell(r, 1, "一、多主体资质准入资质对照表").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["候选主体", "公开证书总量", "近一年获证", "证书类别数", "企业资质/荣誉", "行政许可/排污", "高企状态", "招投标总量", "近12月/历史处罚"],
        [
            [
                b["name"], b["profile_total"], b["recent_year"], b["cert_type_count"],
                f"{b['enterprise_count']} / {b['honor_count']}",
                f"{b['license_count']} / 有效{b['pollution_valid']}({b['pollution_count']})",
                b["hitech_status"], b["bid_total"],
                f"近12月 {b['penalty_current_12m']} / 历史 {b['penalty_historical']}",
            ]
            for b in bidders
        ],
        [30, 14, 12, 12, 15, 18, 18, 14, 20], wrap_cols={1, 7}, center_cols={2, 3, 4, 5, 6, 8, 9},
    )
    ws1.cell(r, 1, "二、五维准入能力相对得分（推算）与五档效期统计").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["候选主体", "资质体量分", "行业环保分", "科创高新分", "招采活跃分", "处罚与证照参考分", "综合相对分", "有效/长期", "实质过期/临期"],
        [
            [
                b["short_name"],
                b["radar_scores"]["资质体量与广度"],
                b["radar_scores"]["行业与环保许可"],
                b["radar_scores"]["科创高新荣誉"],
                b["radar_scores"]["招采市场活跃度"],
                b["radar_scores"]["监管处罚清洁度"],
                b["composite_score"],
                f"{b['valid_count']} / {b['long_term_count']}",
                f"{b['expired_active']} / {b['expiring_90d'] + b['expiring_180d']}",
            ]
            for b in bidders
        ],
        [18, 13, 13, 13, 13, 13, 13, 14, 16], center_cols={2, 3, 4, 5, 6, 7, 8, 9},
    )
    ws1.cell(r, 1, "三、核心横向对标研判").font = _SEC_FONT
    _table(
        ws1, r + 1,
        ["研判标签", "核心结论", "证据与准入建议"],
        [[c.get("tag"), c.get("title"), _clean(c.get("body"))] for c in (m.get("executive_highlights") or [])],
        [18, 34, 68], wrap_cols={2, 3},
    )
    ws1.freeze_panes = "A5"

    # Sheet 2: 证照类别对照
    ws2 = wb.create_sheet("证照类别对照")
    r2 = _banner(ws2, 2 + len(bidders), f"{sname} · 证书类别交集与独有准入门槛对照", "按公开证书概况 certTypeList 逐项比对各候选主体是否持有。")
    all_ctypes = sorted(set().union(*(set(b.get("cert_types") or []) for b in bidders)))
    mat_rows: List[List[Any]] = []
    for ct in all_ctypes:
        flags = ["✓ 持有" if ct in (b.get("cert_types") or []) else "-" for b in bidders]
        tag = "共同持有" if all(f != "-" for f in flags) else "差异/独有"
        mat_rows.append([ct, tag, *flags])
    _table(
        ws2, r2,
        ["证书类别", "对比归属", *[b["short_name"] for b in bidders]],
        mat_rows,
        [36, 14, *([16] * len(bidders))],
        wrap_cols={1}, center_cols=set(range(2, 3 + len(bidders))),
    )
    ws2.freeze_panes = "A5"

    # Sheet 3: 证照有效期预警台账
    _write_expiry_ledger_sheet(wb, "证照有效期预警台账", sname, certs)

    # Sheet 4: 各候选处罚记录
    ws4 = wb.create_sheet("各候选处罚记录")
    r4 = _banner(ws4, 7, f"{sname} · 各候选行政处罚与严重违法失信记录", "严格区分近12个月新增处罚与12个月前历史处罚记录。")
    p_data = [
        [r["主体简称"], r["时效轨道"], r["处罚决定日"], r["违法类型"], r["执法机关"], r["文书号"], r["处罚摘要"]]
        for r in pen_rows
    ] or [["全部对标主体", "当前及历史均无记录", "-", "行政处罚 0 条、严重违法 0 条", "公开监管库", "-", "已查询的处罚记录"]]
    _table(ws4, r4, ["候选主体", "记录时段", "处罚决定日", "违法事由", "执法机关", "文书号", "处罚结果摘要"], p_data, [16, 20, 14, 28, 26, 22, 46], wrap_cols={4, 5, 7}, center_cols={1, 2, 3})
    ws4.freeze_panes = "A5"

    # Sheet 5: 口径与数据清洗说明
    _write_caliber_hygiene_sheet(wb, sname, m.get("caliber_formal") or {}, m.get("data_hygiene") or {}, _SCENARIO_GLOSSARY["compare"])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


# --------------------------------------------------------------------------- #
# 3. Editable Word (.docx) Renderer with Institutional Cover & 2x Retina Charts
# --------------------------------------------------------------------------- #

_NAVY = "0B3768"
_ACCENT = "0369A1"
_INK = "0F172A"
_SLATE = "334155"
_MUTED = "64748B"
_LIGHT_BG = "E8F1FA"
_ZEBRA_BG = "F8FBFF"
_TONE_STYLE = {
    "navy": (_NAVY, _LIGHT_BG),
    "accent": (_ACCENT, _LIGHT_BG),
    "warn": ("B45309", "FEF3C7"),
    "ok": ("047857", "ECFDF5"),
}


def _dx_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(old)
    tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))


def _dx_margins(cell, *, top: int = 65, bottom: int = 65, left: int = 95, right: int = 95) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(old)
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        n = OxmlElement(f"w:{side}")
        n.set(qn("w:w"), str(val))
        n.set(qn("w:type"), "dxa")
        tc_mar.append(n)
    tc_pr.append(tc_mar)


def _dx_borders(table, inner_color: str = "CBD5E1") -> None:
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    tbl_pr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{_NAVY}"/>'
        '<w:left w:val="none"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{_NAVY}"/>'
        '<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{inner_color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{inner_color}"/>'
        '</w:tblBorders>'
    ))


def _dx_run(run, *, size: float = 9.0, bold: bool = False, color: str = _INK) -> None:
    run.font.name = "PingFang SC"
    r_pr = run._r.get_or_add_rPr()
    rf = r_pr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        r_pr.insert(0, rf)
    for k in ("ascii", "hAnsi", "eastAsia"):
        rf.set(qn(f"w:{k}"), "PingFang SC")
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def _dx_heading(doc: docx.Document, title: str, sub: str = "") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    _dx_run(p.add_run(title), size=11.5, bold=True, color=_NAVY)
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="3" w:color="{_NAVY}"/></w:pBdr>'
    ))
    if sub:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.keep_with_next = True
        _dx_run(sp.add_run(_clean(sub, "")), size=8.5, color=_MUTED)


def _dx_callout(doc: docx.Document, title: str, body: str, *, tone: str = "navy") -> None:
    bd, bg = _TONE_STYLE.get(tone, _TONE_STYLE["navy"])
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{bd}"/>'
        '<w:bottom w:val="none"/><w:right w:val="none"/></w:tblBorders>'
    ))
    row = tbl.rows[0]
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    cell = row.cells[0]
    cell.width = Cm(17.0)
    _dx_shading(cell, bg)
    _dx_margins(cell, top=80, bottom=80, left=130, right=120)
    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_after = Pt(3)
    _dx_run(p0.add_run(_clean(title, "")), size=9.5, bold=True, color=bd)
    p1 = cell.add_paragraph()
    p1.paragraph_format.space_after = Pt(0)
    _dx_run(p1.add_run(_clean(body, "")), size=8.6, color=_SLATE)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _fmt_cert_name(name: Any, cert_no: str = "", *, max_len: int = 28) -> str:
    txt = _clean(name)
    cn = _clean(cert_no)
    if cn and cn != "-":
        txt = re.sub(rf"\s*[（(]{re.escape(cn)}[）)]\s*$", "", txt).strip() or txt
    if len(txt) > max(max_len, 80):
        from docx_report_kit import _fit_complete_clauses

        txt = _fit_complete_clauses(txt, max_chars=max(max_len, 80), end_period=False)
    return txt


def _dedup_table_rows(
    rows: Sequence[Sequence[Any]],
    *,
    label_col: Optional[int] = None,
) -> List[List[str]]:
    """Collapse exact duplicate visible table rows cleanly, appending '（共 N 项）' to label_col."""
    ordered: List[List[str]] = []
    counts: List[int] = []
    seen_idx: Dict[Tuple[str, ...], int] = {}
    for rv in rows:
        cleaned = [_clean(v).replace("［", "【").replace("］", "】") for v in rv]
        key = tuple(" ".join(x.split()) for x in cleaned)
        if not any(key):
            continue
        if key in seen_idx:
            counts[seen_idx[key]] += 1
        else:
            seen_idx[key] = len(ordered)
            ordered.append(cleaned)
            counts.append(1)

    out: List[List[str]] = []
    final_seen: set[Tuple[str, ...]] = set()
    for row, cnt in zip(ordered, counts):
        r_copy = list(row)
        if cnt > 1:
            idx = label_col
            if idx is None or idx < 0 or idx >= len(r_copy):
                idx = next(
                    (i for i, v in enumerate(r_copy) if v not in ("-", "") and len(v) >= 2),
                    0,
                )
            base = re.sub(r"（共\s*\d+\s*项）$", "", r_copy[idx]).strip()
            r_copy[idx] = f"{base}（共 {cnt} 项）"
        fkey = tuple(" ".join(x.split()) for x in r_copy)
        if fkey not in final_seen:
            final_seen.add(fkey)
            out.append(r_copy)
    return out


def _dx_table(
    doc: docx.Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths_cm: Sequence[float],
    *,
    dedup_label_col: Optional[int] = None,
) -> None:
    clean_rows = _dedup_table_rows(rows, label_col=dedup_label_col)
    if not clean_rows:
        p = doc.add_paragraph()
        _dx_run(p.add_run("• 当前口径下未检出对应记录。"), size=8.6, color=_MUTED)
        return
    tbl = doc.add_table(rows=1 + len(clean_rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _dx_borders(tbl)
    hr = tbl.rows[0]
    hr._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    hr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for i, h in enumerate(headers):
        c = hr.cells[i]
        c.width = Cm(widths_cm[i])
        _dx_shading(c, _NAVY)
        _dx_margins(c)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        _dx_run(p.add_run(str(h)), size=8.6, bold=True, color="FFFFFF")
    for r_i, rv in enumerate(clean_rows):
        row = tbl.rows[r_i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        bg = _ZEBRA_BG if r_i % 2 == 1 else "FFFFFF"
        for c_i, val in enumerate(rv):
            c = row.cells[c_i]
            c.width = Cm(widths_cm[c_i])
            _dx_shading(c, bg)
            _dx_margins(c, top=55, bottom=55)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            txt = _clean(val)
            _dx_run(p.add_run(txt), size=8.2, bold=(c_i == 0), color=_INK if txt != "-" else _MUTED)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _extract_echarts_svgs(cockpit_html: str) -> List[Tuple[str, str, str]]:
    out: List[Tuple[str, str, str]] = []
    if not cockpit_html or "<svg" not in cockpit_html:
        return out
    for idx, m in enumerate(
        re.finditer(
            r'<div class="chart-card">[\s\S]*?<div class="panel-title">(?:<span>)?([^<]+)(?:</span>)?[\s\S]*?(<svg[\s\S]*?</svg>)',
            cockpit_html,
        ),
        start=1,
    ):
        out.append((f"chart_{idx}", html.unescape(m.group(1)).strip(), m.group(2)))
    return out


from chart_evidence import bind_chart_sources, launch_chart_browser


@bind_chart_sources
def _rasterize_svgs(items: Sequence[Tuple[str, str, int]]) -> Dict[str, bytes]:
    if not items:
        return {}
    blocks = [
        f'<div id="svg_{i}" style="display:inline-block;background:#ffffff;padding:8px 10px;width:{int(w)}px;box-sizing:border-box;">{svg}</div>'
        for i, (_k, svg, w) in enumerate(items)
    ]
    doc_html = (
        "<!doctype html><html><head><meta charset='utf-8'><style>"
        "body{margin:0;padding:12px;background:#fff;font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;}"
        "svg{display:block;width:100%;height:auto;}</style></head><body>" + "".join(blocks) + "</body></html>"
    )
    png_map: Dict[str, bytes] = {}
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = launch_chart_browser(p)
            try:
                ctx = browser.new_context(viewport={"width": 1080, "height": 1400}, device_scale_factor=2)
                page = ctx.new_page()
                page.set_content(doc_html, wait_until="load")
                for i, (k, _, _) in enumerate(items):
                    png_map[k] = page.locator(f"#svg_{i}").screenshot(type="png")
            finally:
                browser.close()
    except Exception:
        return {}
    return png_map


def _add_cover_banner(doc: docx.Document, *, tag: str, title: str, subtitle: str, meta_rows: Sequence[Tuple[str, str]]) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    c = tbl.rows[0].cells[0]
    c.width = Cm(17.0)
    _dx_shading(c, "0B2545")
    _dx_margins(c, top=220, bottom=220, left=220, right=200)
    p0 = c.paragraphs[0]
    p0.paragraph_format.space_after = Pt(6)
    _dx_run(p0.add_run(tag), size=9.5, bold=True, color="E2C17A")
    p1 = c.add_paragraph()
    p1.paragraph_format.space_after = Pt(6)
    _dx_run(p1.add_run(title), size=18.0, bold=True, color="FFFFFF")
    p2 = c.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    _dx_run(p2.add_run(subtitle), size=9.5, color="CBD5E1")
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(8)
    _dx_table(doc, ["报告要素", "详情"], [[k, v] for k, v in meta_rows], [4.0, 13.0])
    doc.add_page_break()


def _add_figure(doc: docx.Document, caption: str, png_bytes: bytes) -> None:
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(3)
    p_cap.paragraph_format.keep_with_next = True
    _dx_run(p_cap.add_run(caption), size=9.0, bold=True, color=_NAVY)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_after = Pt(6)
    p_img.add_run().add_picture(io.BytesIO(png_bytes), width=Cm(15.6))


def _dx_append_clean_appendix(
    doc: docx.Document,
    payload: Mapping[str, Any],
    mode: str,
    *,
    caliber_formal: Optional[Mapping[str, Any]] = None,
) -> None:
    """Append clean bottom appendix (ONLY 附录一：口径与边界 + 附录二：指标口径与专业术语注释)."""
    cf = caliber_formal if isinstance(caliber_formal, Mapping) and caliber_formal else {}
    cal = _extract_caliber(payload)
    cal_raw = payload.get("caliber") or {}
    scope_txt = _clean(cf.get("data_scope") or cal.get("data_scope"))
    ref_txt = _clean(cf.get("reference_basis") or cal.get("reference_basis"))
    attn_txt = _clean(cf.get("attention_text") or cal_raw.get("limit") or cal.get("attention_text"))
    if attn_txt in ("-", "—", "无", "暂无", ""):
        attn_txt = "公开证照、行政许可与荣誉公示可能存在换证更新时滞，未披露截止日期的记录均单列待原件核验；招投标及签约准入请以实际主体最新有效原件或受理回执为准。"

    _dx_heading(doc, "附录一：口径与边界", "明确本次核查的数据范围、公开参考依据及阅读与使用边界")
    _dx_table(
        doc,
        ["口径项", "详细说明"],
        [
            ["数据范围", scope_txt],
            ["参考依据", ref_txt],
            ["需要注意的点", attn_txt],
        ],
        [3.4, 13.6],
    )
    _dx_heading(doc, "附录二：指标口径与专业术语注释", "统一说明五档效期分层、母子公司分列与处罚记录查询范围")
    _dx_table(
        doc,
        ["专业术语 / 指标", "口径定义与解读提示"],
        [[t, d] for t, d in _SCENARIO_GLOSSARY.get(mode, _SCENARIO_GLOSSARY["standard"])],
        [4.2, 12.8],
    )


def build_standard_qual_docx(
    payload: Mapping[str, Any],
    output_path: pathlib.Path,
    *,
    cockpit_html: str = "",
) -> pathlib.Path:
    """Build bespoke institutional editable Word report (.docx) for `standard` qualification mode."""
    from qual_expiry_model import build_qual_expiry_model

    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    meta = get_scenario_meta("standard")
    gen_date = str(ds.get("generated_at") or "")[:10] or dt.date.today().isoformat()
    model = core.get("qual_expiry") or build_qual_expiry_model(payload, dry_run=bool(ds.get("dry_run")))
    forensics = core.get("qual_forensics") if isinstance(core.get("qual_forensics"), Mapping) else {}
    sname = str(model.get("subject_name") or (payload.get("subject") or {}).get("enterprise") or "目标企业")
    as_of = str(model.get("as_of") or gen_date)
    ec = model.get("expiry_counts") or {}
    ht_chk = model.get("hitech_renewal_check") if isinstance(model.get("hitech_renewal_check"), Mapping) else {}
    sub_agg = model.get("subsidiary_aggregation") if isinstance(model.get("subsidiary_aggregation"), Mapping) else {}
    certs = list(model.get("unified_certs") or [])
    dual = payload.get("risk_dual_track") if isinstance(payload.get("risk_dual_track"), Mapping) else {}
    raw_risk = core.get("raw_risk") if isinstance(core.get("raw_risk"), Mapping) else {}
    pen_records = [p for p in (raw_risk.get("penalty_records") or []) if isinstance(p, Mapping)]
    cert_profile = model.get("cert_profile") if isinstance(model.get("cert_profile"), Mapping) else {}

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(1.8)
    sec0.bottom_margin = Cm(1.8)
    sec0.left_margin = Cm(2.0)
    sec0.right_margin = Cm(2.0)
    sec0.different_first_page_header_footer = True

    svgs = _extract_echarts_svgs(cockpit_html)
    png_map = _rasterize_svgs([(cid, svg, 960) for cid, _t, svg in svgs])

    # Cover Banner + Metadata Table
    parent_cnt = int(model.get("parent_cert_count") or len(certs))
    sub_cnt = int(model.get("subsidiary_cert_count") or 0)
    sub_note = f"母公司本级 {parent_cnt} 项 + {len(sub_agg.get('subsidiaries') or [])} 家核心运营主体 {sub_cnt} 项（独立分列）" if sub_agg.get("triggered") else f"母公司本级 {parent_cnt} 项"
    prof_tot = cert_profile.get("证书总数") or cert_profile.get("certCount") or "-"
    prof_1y = cert_profile.get("近一年获证") or cert_profile.get("recentYearCount") or "-"

    _add_cover_banner(
        doc,
        tag=meta["cover_tag"],
        title=f"{sname}\n{meta['label']}",
        subtitle=f"核查基准日：{as_of} ｜ 母子公司持证情况、证照有效期、认定与许可、处罚记录",
        meta_rows=[
            ("核查主体", sname),
            ("报告日期", gen_date),
            ("公开证书概况", f"累计证书总量 {prof_tot} 项（近一年新获 {prof_1y} 项）"),
            ("证照记录数", f"共 {len(certs)} 项（{sub_note}）"),
            ("五档效期分布概览", f"有效在期 {ec.get('valid', 0)} · 长期有效 {ec.get('long_term', 0)} · 90天临期 {ec.get('expiring_90d', 0)} · 180天预警 {ec.get('expiring_180d', 0)} · 实质过期 {ec.get('expired_active', 0)}（旧批 {ec.get('expired_superseded', 0)}）"),
            ("高企认定续期状态", _clean(ht_chk.get("status"), "未检出高企认定记录")),
            ("处罚记录核查", _clean(dual.get("verdict"), "未取得处罚核查结果")),
        ],
    )
    p_h = sec0.header.paragraphs[0]
    _dx_run(p_h.add_run(f"{sname} · {meta['docx_prefix']}"), size=8.0, color=_MUTED)

    # Chapter 1: 母子公司持证情况
    _dx_heading(doc, "一、母子公司持证情况", "按母公司及各子公司分别列出证照数量与类别")
    kpi_rows = [
        [m.get("label"), m.get("value"), m.get("hint") or "-"]
        for m in (payload.get("metrics") or [])
        if isinstance(m, Mapping)
    ]
    _dx_table(doc, ["核心指标", "当前统计值", "统计口径与说明"], kpi_rows, [4.6, 3.6, 8.8])

    if sub_agg.get("triggered"):
        _dx_callout(
            doc,
            "集团母子公司独立持证分列提示",
            f"{_clean(sub_agg.get('trigger_reason'))}。{_clean(sub_agg.get('dedup_note'))}",
            tone="accent",
        )
        sub_rows: List[List[Any]] = [
            [
                "母公司本级",
                str(sub_agg.get("parent_entity") or sname),
                str(prof_tot),
                f"{sub_agg.get('parent_cert_count', parent_cnt)} 项",
                "查询主体本级归集证照",
                "法定查询主体",
            ]
        ]
        for x in (sub_agg.get("subsidiaries") or []):
            if not isinstance(x, Mapping):
                continue
            sub_rows.append([
                "核心运营主体",
                str(x.get("entity") or "-"),
                str(x.get("profile_cert_count") or "-"),
                f"{x.get('fetched_total', 0)} 项",
                f"企业 {x.get('enterprise_count', 0)} / 许可 {x.get('license_count', 0)} / 高新 {x.get('hitech_count', 0)} / 荣誉 {x.get('honor_count', 0)} / 排污 {x.get('pollution_count', 0)}",
                str(x.get("relation") or "独立法人主体"),
            ])
        _dx_table(
            doc,
            ["主体层级", "所属法人主体", "概况证书总数", "本次归集", "分项证照构成", "口径说明"],
            sub_rows,
            [2.0, 4.0, 2.0, 1.8, 4.6, 2.6],
        )

    findings = [f for f in (forensics.get("findings") or []) if isinstance(f, Mapping)]
    if findings:
        _dx_table(
            doc,
            ["核查维度", "研判主题", "关注级别", "客观事实依据", "核查与处置建议"],
            [[f.get("layer"), f.get("title"), f.get("risk_level"), f.get("evidence"), f.get("action")] for f in findings],
            [2.3, 3.3, 1.6, 5.2, 4.6],
        )

    # Chapter 2: 证照有效期分布
    _dx_heading(doc, "二、证照有效期分布", f"以 {as_of} 为基准，按有效期列示 {len(certs)} 项证照记录")
    tot_c = max(1, len(certs))
    tier_rows = [
        [
            "已过期（实质未续期）",
            f"{ec.get('expired_active', 0)} 项",
            f"{int(ec.get('expired_active') or 0) / tot_c * 100:.1f}%",
            "优先查验新证或主管部门受理回执，并按招标文件确认资格",
        ],
        [
            "已过期（历史换证旧批）",
            f"{ec.get('expired_superseded', 0)} 项",
            f"{int(ec.get('expired_superseded') or 0) / tot_c * 100:.1f}%",
            "有后续记录｜同一主体已查到同类证照的新批次",
        ],
        [
            "90天内临期",
            f"{ec.get('expiring_90d', 0)} 项",
            f"{int(ec.get('expiring_90d') or 0) / tot_c * 100:.1f}%",
            "P0 紧急续办：须立即启动延续注册/换证申报流程，预留审批公示窗口",
        ],
        [
            "180天内预警",
            f"{ec.get('expiring_180d', 0)} 项",
            f"{int(ec.get('expiring_180d') or 0) / tot_c * 100:.1f}%",
            "P1 提前排期：纳入近半年续证工作计划，提前准备审计与验收材料",
        ],
        [
            "有效在期（>180天）",
            f"{ec.get('valid', 0)} 项",
            f"{int(ec.get('valid') or 0) / tot_c * 100:.1f}%",
            "正常维持：有效期内合规存续，按常规年度复核跟踪",
        ],
        [
            "长期有效",
            f"{ec.get('long_term', 0)} 项",
            f"{int(ec.get('long_term') or 0) / tot_c * 100:.1f}%",
            "长期许可或无固定期限批文（含远期占位日期归一）",
        ],
        [
            "未披露到期日",
            f"{ec.get('unknown_date', 0)} 项",
            f"{int(ec.get('unknown_date') or 0) / tot_c * 100:.1f}%",
            "待原件核验：公开公示未披露截止日，不推定失效，签约前查验原件扫描件",
        ],
    ]
    _dx_table(doc, ["五档效期分层", "证照件数", "占比", "续办优先级与处置说明"], tier_rows, [3.6, 2.0, 1.8, 9.6])

    for idx, (cid, ctitle, _svg) in enumerate(svgs, start=1):
        if png_map.get(cid):
            _add_figure(doc, f"图 {idx}：{ctitle}", png_map[cid])

    # Chapter 3: 环保排污、高新技术企业认定与专精特新/荣誉资质专项核查
    _dx_heading(doc, "三、环保排污、高新技术企业与专精特新/荣誉资质核查", "专项拆解高企续期衔接、排污许可有效期限及国家级/省级创新荣誉背书")
    if ht_chk.get("has_hitech"):
        _dx_callout(
            doc,
            f"高新技术企业续期交叉核查：{ht_chk.get('status', '-')}",
            f"{ht_chk.get('summary', '-')} 核查建议：{ht_chk.get('action', '-')}",
            tone="warn" if ht_chk.get("severity") in ("高关注", "中关注") else "ok",
        )
    hitech_recs = [x for x in (core.get("hitech_records") or []) if isinstance(x, Mapping)]
    if hitech_recs:
        _dx_table(
            doc,
            ["所属主体", "证书编号", "发证机构", "颁证日期", "截止日期", "状态"],
            [
                [x.get("所属主体") or "母公司本级", x.get("证书编号"), x.get("发证机构"), x.get("颁证日期"), x.get("截止日期"), x.get("证书状态") or x.get("有效性")]
                for x in hitech_recs[:12]
            ],
            [3.2, 3.0, 3.8, 2.2, 2.2, 2.6],
        )

    poll_recs = [x for x in (core.get("pollution_records") or []) if isinstance(x, Mapping)]
    if poll_recs:
        _dx_table(
            doc,
            ["所属主体", "排污许可证编号", "发证环保机关", "发证日期", "有效期至", "状态"],
            [
                [
                    x.get("所属主体") or "母公司本级",
                    x.get("证书编号") or x.get("certId"),
                    x.get("发证机关") or x.get("certAuthority"),
                    x.get("发证日期") or x.get("certPublishTime"),
                    x.get("截止日期") or x.get("certExpireTime"),
                    x.get("证书状态") or x.get("certStatus"),
                ]
                for x in poll_recs[:15]
            ],
            [2.8, 3.8, 3.8, 2.2, 2.2, 2.2],
        )
    else:
        _dx_callout(doc, "环保排污许可核查", "当前查询口径下未检出排污许可证登记记录；若涉及生产制造或项目施工，建议核查固定污染源排污登记回执或下属工厂持证情况。", tone="navy")

    honor_recs = [x for x in (core.get("honor_records") or []) if isinstance(x, Mapping)]
    ent_recs = [x for x in (core.get("enterprise_records") or []) if isinstance(x, Mapping)]
    if honor_recs or ent_recs:
        spec_rows: List[List[Any]] = []
        for x in honor_recs:
            spec_rows.append([
                x.get("所属主体") or "母公司本级",
                "荣誉/创新认定",
                x.get("资质类型") or x.get("标题"),
                x.get("资质级别") or "-",
                x.get("认定机关") or "-",
                f"{x.get('生效日期') or x.get('发布日期') or '-'} 至 {x.get('截止日期') or '-'}",
            ])
        for x in ent_recs:
            spec_rows.append([
                x.get("所属主体") or "母公司本级",
                x.get("资质类别聚类") or "企业资质",
                x.get("资质类型") or "-",
                x.get("资质级别") or "-",
                x.get("发布单位") or "-",
                f"发布 {x.get('发布日期') or '-'}",
            ])
        spec_dedup = _dedup_table_rows(spec_rows, label_col=2)[:18]
        _dx_table(
            doc,
            ["所属主体", "归属类别", "资质 / 荣誉名称", "级别", "认定/发证机关", "效期 / 发布时间"],
            spec_dedup,
            [2.8, 2.2, 3.6, 1.5, 3.7, 3.2],
            dedup_label_col=2,
        )

    # Chapter 4: 重点续办与核心证照分级台账
    _dx_heading(doc, "四、重点续办与核心证照分级台账", "按续办紧迫度（90天临期 > 实质已过期 > 180天预警 > 核心有效证照）优先排序展示前 25 项（含证书编号/许可文号）")

    def _cert_sort_key(c: Mapping[str, Any]) -> Tuple[int, int, str]:
        al = str(c.get("alert_status") or "")
        sup = bool(c.get("superseded"))
        kd = str(c.get("kind") or "")
        dl = c.get("days_left")
        dl_num = int(dl) if isinstance(dl, int) else 99999
        if al == "90天内临期":
            return (0, dl_num, kd)
        if al == "已过期" and not sup:
            return (1, abs(dl_num), kd)
        if al == "180天内预警":
            return (2, dl_num, kd)
        if al == "有效在期":
            prio_k = 0 if kd in ("排污许可证", "高新技术企业认证", "企业资质") else 1
            return (3 + prio_k, dl_num, kd)
        if al == "长期有效":
            return (5, 0, kd)
        if al == "已过期" and sup:
            return (7, abs(dl_num), kd)
        return (6, 0, kd)

    ranked_certs = sorted(certs, key=_cert_sort_key)
    raw_ledger_rows = []
    for c in ranked_certs[:80]:
        dl_lbl = _days_left_label(c, short=True)
        exp_str = f"{_clean(c.get('expire_date'))}" + (f"（{dl_lbl}）" if dl_lbl != "-" else "")
        st_str = f"{_clean(c.get('alert_status'))}{'·旧批' if c.get('superseded') else ''}"
        cert_no = _clean(c.get("level"))
        raw_ledger_rows.append([
            c.get("entity_group") or "母公司本级",
            c.get("kind"),
            _fmt_cert_name(c.get("name"), cert_no),
            cert_no,
            str(c.get("authority") or "-"),
            f"{exp_str} · {st_str}",
            str(c.get("renewal_note") or "-"),
        ])
    ledger_rows = _dedup_table_rows(raw_ledger_rows, label_col=2)[:25]
    _dx_table(
        doc,
        ["所属主体", "证照大类", "证照/许可名称", "证书编号/许可文号", "发证机关", "截止日期与状态", "续办/核查建议"],
        ledger_rows,
        [2.1, 1.5, 2.8, 2.5, 2.3, 3.0, 2.8],
        dedup_label_col=2,
    )

    # Chapter 5: 招投标准入与近期与历史处罚记录核查
    _dx_heading(doc, "五、投标资格与处罚记录", f"记录日期分界：{dual.get('cutoff_date', '-')} ｜ 列出近12个月新增处罚与较早记录")
    cross_rows = [c for c in (forensics.get("cross_verifications") or []) if isinstance(c, Mapping)]
    if cross_rows:
        _dx_table(
            doc,
            ["交叉核验维度", "公开数据来源", "核查结果与量化事实", "关注级别"],
            [[c.get("核验维度"), c.get("数据来源") or c.get("来源MCP") or "公开合规数据", c.get("核查结果"), c.get("关注级别")] for c in cross_rows],
            [3.2, 3.0, 8.6, 2.2],
        )

    cur_txt = "；".join(str(x.get("label") or "") for x in (dual.get("current_items") or [])) or "近12个月新增行政处罚 0 条、在列严重违法 0 条"
    hist_txt = "；".join(str(x.get("label") or "") for x in (dual.get("historical_items") or [])) or "12个月前历史行政处罚 0 条、历史移出严重违法 0 条"
    _dx_table(
        doc,
        ["时效分层轨道", "监管处罚与失信核查结论"],
        [
            ["当前存续 / 近12个月新增风险", cur_txt],
            ["历史已结 / 12个月前风险", hist_txt],
            ["处罚记录核查结果", _clean(dual.get("verdict"), "未取得处罚核查结果")],
        ],
        [4.4, 12.6],
    )
    if pen_records:
        _dx_table(
            doc,
            ["处罚决定日", "处罚事由 / 违法类型", "执法机关", "决定文书号", "处罚结果摘要"],
            [
                [
                    str(p.get("punishDecisionDate") or "-")[:10],
                    str(p.get("punishType") or "-"),
                    str(p.get("punishAuthority") or "-"),
                    str(p.get("punishId") or "-"),
                    __import__("docx_report_kit")._fit_complete_clauses(str(p.get("punishContent") or "-"), max_chars=130, end_period=False),
                ]
                for p in pen_records[:12]
            ],
            [2.0, 3.0, 3.2, 2.4, 6.4],
        )

    # Clean bottom appendix (ONLY 附录一：口径与边界 + 附录二：指标口径与专业术语注释)
    _dx_append_clean_appendix(doc, payload, "standard")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def build_scenario_docx(
    payload: Mapping[str, Any],
    output_path: pathlib.Path,
    *,
    cockpit_html: str,
) -> pathlib.Path:
    mode = resolve_scenario_mode(payload)
    if mode == "standard":
        return build_standard_qual_docx(payload, output_path, cockpit_html=cockpit_html)
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    meta = get_scenario_meta(mode)
    gen_date = str(ds.get("generated_at") or "")[:10] or dt.date.today().isoformat()

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(1.8)
    sec0.bottom_margin = Cm(1.8)
    sec0.left_margin = Cm(2.0)
    sec0.right_margin = Cm(2.0)
    sec0.different_first_page_header_footer = True

    svgs = _extract_echarts_svgs(cockpit_html)
    png_map = _rasterize_svgs([(cid, svg, 960) for cid, _t, svg in svgs])

    if mode == "compliance":
        m = core.get("compliance_audit") or {}
        sname = str(m.get("subject_name") or "目标企业")
        qm = m.get("qual_expiry") or {}
        ec = qm.get("expiry_counts") or {}
        ht_chk = m.get("hitech_renewal_check") or {}
        urgent = list(m.get("urgent_certs") or [])
        env_permits = list(m.get("env_core_permits") or [])
        bid_corr = m.get("bidding_correlation") or {}
        dual = m.get("risk_dual_track") or {}
        cf = m.get("caliber_formal") or {}

        _add_cover_banner(
            doc,
            tag=meta["cover_tag"],
            title=f"{sname}\n{meta['label']}",
            subtitle=f"审计基准日：{m.get('as_of', gen_date)} ｜ 证照有效期、高新技术企业认定、排污许可及处罚记录",
            meta_rows=[
                ("审计主体", sname),
                ("报告日期", gen_date),
                ("证照记录数", f"共 {ec.get('total', 0)} 项（实质过期 {ec.get('expired_active', 0)} · 90天临期 {ec.get('expiring_90d', 0)} · 180天预警 {ec.get('expiring_180d', 0)} · 有效/长期 {ec.get('valid_total', 0)}）"),
                ("高企续期状态", _clean(ht_chk.get("status"))),
                ("处罚记录核查", _clean(dual.get("verdict"), "未取得处罚核查结果")),
                ("招投标资格适配", _clean(bid_corr.get("eligibility_verdict"))),
            ],
        )
        p_h = sec0.header.paragraphs[0]
        _dx_run(p_h.add_run(f"{sname} · {meta['docx_prefix']}"), size=8.0, color=_MUTED)

        _dx_heading(doc, "一、核心合规审计研判与处置建议", "覆盖高企续期、证照有效期、环保排污与招标准入适配")
        for c in (m.get("executive_highlights") or [])[:4]:
            _dx_callout(doc, f"【{c.get('tag', '研判')}】{c.get('title', '')}", str(c.get("body", "")), tone=str(c.get("tone") or "navy"))

        _dx_heading(doc, "二、效期分布与资质结构可视化图表", "高分辨率矢量图表栅格化嵌入")
        for idx, (cid, ctitle, _svg) in enumerate(svgs, start=1):
            if png_map.get(cid):
                _add_figure(doc, f"图 {idx}：{ctitle}", png_map[cid])

        _dx_heading(doc, "三、高新技术企业续期交叉核查与紧急续办队列", "区分实质待续期证照与历史换证旧批（附证书编号/许可文号）")
        _dx_callout(doc, f"高企续期专项核查：{ht_chk.get('status', '-')}", f"{ht_chk.get('summary', '-')} 建议：{ht_chk.get('action', '-')}", tone="warn" if ht_chk.get("severity") in ("高关注", "中关注") else "ok")
        urgent_rows = _dedup_table_rows(
            [
                [
                    c.get("priority"),
                    c.get("kind"),
                    _fmt_cert_name(c.get("name"), _clean(c.get("level"))),
                    _clean(c.get("level")),
                    str(c.get("authority") or "-"),
                    f"{_clean(c.get('expire_date'))} · {_clean(c.get('alert_status'))}",
                    str(c.get("renewal_note") or "-"),
                ]
                for c in urgent[:60]
            ],
            label_col=2,
        )[:25]
        _dx_table(
            doc,
            ["优先级", "大类", "证照/许可名称", "证书编号/许可文号", "发证机关", "截止日期与状态", "续办提示"],
            urgent_rows,
            [1.7, 1.4, 3.0, 2.8, 2.5, 2.6, 3.0],
            dedup_label_col=2,
        )

        _dx_heading(doc, "四、排污许可、处罚及招投标记录", f"记录日期分界：{dual.get('cutoff_date', '-')} ｜ 关联招投标 {int(bid_corr.get('bid_total') or 0):,} 条")
        env_rows = _dedup_table_rows(
            [
                [c.get("kind"), c.get("name"), c.get("level"), c.get("authority"), c.get("expire_date"), c.get("alert_status")]
                for c in env_permits[:40]
            ],
            label_col=1,
        )[:18]
        _dx_table(
            doc,
            ["类别", "证照/许可名称", "证号/文书号", "发证机关", "有效期至", "五档状态"],
            env_rows,
            [1.8, 4.0, 3.0, 3.2, 2.4, 2.6],
            dedup_label_col=1,
        )
        cur_txt = "；".join(str(x.get("label") or "") for x in (dual.get("current_items") or [])) or "近12个月新增行政处罚 0 条、在列严重违法 0 条"
        hist_txt = "；".join(str(x.get("label") or "") for x in (dual.get("historical_items") or [])) or "12个月前历史处罚 0 条、历史移出严重违法 0 条"
        _dx_table(
            doc,
            ["记录时段", "核查结果"],
            [
                ["当前存续 / 近12个月新增风险", cur_txt],
                ["历史已结 / 12个月前风险", hist_txt],
                ["综合风险研判", _clean(dual.get("verdict"), "未取得处罚核查结果")],
                ["招投标资格适配研判", _clean(bid_corr.get("eligibility_verdict"))],
            ],
            [4.5, 12.5],
        )

        _dx_append_clean_appendix(doc, payload, "compliance", caliber_formal=cf)

    else:  # compare
        m = core.get("bidder_compare") or {}
        per_ent = [x for x in (core.get("per_entity_summaries") or []) if isinstance(x, Mapping)]
        per_ent_map = {str(x.get("short_name") or x.get("enterprise") or ""): x for x in per_ent}
        sname = str(m.get("subject_name") or "多主体资质对标")
        bidders = list(m.get("bidders") or [])
        shared_types = list(m.get("shared_cert_types") or [])
        excl_list = list(m.get("exclusive_by_bidder") or [])
        unified_certs = [c for c in (m.get("unified_certs") or []) if isinstance(c, Mapping)]
        pen_rows = list(m.get("penalty_comparison") or [])
        radar_inds = [r for r in (m.get("radar_indicators") or []) if isinstance(r, Mapping)]
        dual = m.get("risk_dual_track") or {}
        cf = m.get("caliber_formal") or {}
        n_bid = max(1, len(bidders))

        _add_cover_banner(
            doc,
            tag=meta["cover_tag"],
            title=f"{sname}\n{meta['label']}",
            subtitle=f"对标基准日：{m.get('as_of', gen_date)} ｜ 证照数量、有效期、证照类别及处罚记录",
            meta_rows=[
                ("对标候选主体", "；".join(b["name"] for b in bidders)),
                ("报告日期", gen_date),
                ("共同持有资质类别", f"共 {len(shared_types)} 类（{'、'.join(shared_types[:6])}{' 等' if len(shared_types) > 6 else ''}）"),
                ("各候选证照记录总数", f"{len(unified_certs)} 项"),
                ("各候选处罚记录汇总", _clean(dual.get("verdict"), "未取得候选企业处罚核查汇总")),
            ],
        )
        p_h = sec0.header.paragraphs[0]
        _dx_run(p_h.add_run(f"{sname} · {meta['docx_prefix']}"), size=8.0, color=_MUTED)

        # Chapter 1: 多主体准入资质全景对照与五维能力评估
        _dx_heading(doc, "一、多主体准入资质全景对照与五维能力评估", "全量公开证书体量、分项资质构成、五维能力相对得分与可视化图表")
        _dx_table(
            doc,
            ["候选主体", "证书总量(近1年)", "类别数", "企业/高新/荣誉", "许可/有效排污", "有效/实质过期", "招投标", "处罚(12月/历史)", "综合相对分"],
            [
                [
                    b["short_name"],
                    f"{int(b.get('profile_total') or 0):,} (+{int(b.get('recent_year') or 0)})",
                    f"{int(b.get('cert_type_count') or 0)} 类",
                    f"{int(b.get('enterprise_count') or 0)}/{int(b.get('hitech_count') or 0)}/{int(b.get('honor_count') or 0)}",
                    f"{int(b.get('license_count') or 0)}/{int(b.get('pollution_valid') or 0)}",
                    f"{int(b.get('valid_total') or 0)}/{int(b.get('expired_active') or 0)}",
                    f"{int(b.get('bid_total') or 0):,}",
                    f"{int(b.get('penalty_current_12m') or 0)}/{int(b.get('penalty_historical') or 0)}",
                    f"约 {b.get('composite_score', '-')}",
                ]
                for b in bidders
            ],
            [1.9, 2.2, 1.3, 2.1, 1.9, 1.8, 1.5, 2.3, 2.0],
        )

        # Sub-table 1.2: 五维准入能力相对分项对比
        dim_names = [str(ind.get("name") or "") for ind in radar_inds if ind.get("name")] or [
            "资质体量与广度", "行业与环保许可", "科创高新荣誉", "招投标记录", "处罚与证照参考分"
        ]
        radar_rows: List[List[Any]] = []
        for dim in dim_names:
            scores_pair = [(b["short_name"], float((b.get("radar_scores") or {}).get(dim) or 0.0)) for b in bidders]
            leader_name, leader_val = max(scores_pair, key=lambda x: x[1])
            min_val = min(v for _, v in scores_pair)
            gap = round(leader_val - min_val, 1)
            verdict = f"「{leader_name}」领先 {gap:.1f} 分" if gap > 0.5 else "各方基本持平"
            radar_rows.append([dim, *[f"约 {v:.1f}" for _, v in scores_pair], verdict])
        comp_pair = [(b["short_name"], float(b.get("composite_score") or 0.0)) for b in bidders]
        c_leader, c_max = max(comp_pair, key=lambda x: x[1])
        c_gap = round(c_max - min(v for _, v in comp_pair), 1)
        radar_rows.append([
            "综合相对评分（加权推算）",
            *[f"约 {v:.1f}" for _, v in comp_pair],
            f"「{c_leader}」综合领先 {c_gap:.1f} 分" if c_gap > 0.5 else "综合实力相当",
        ])
        col_w_bid = round(min(3.2, 7.2 / n_bid), 2)
        rem_w = round(17.0 - 4.0 - col_w_bid * n_bid, 2)
        _dx_table(
            doc,
            ["五维准入能力维度", *[f"{b['short_name']}得分" for b in bidders], "横向强弱差距研判"],
            radar_rows,
            [4.0, *([col_w_bid] * n_bid), max(3.6, rem_w)],
        )

        for idx, (cid, ctitle, _svg) in enumerate(svgs, start=1):
            if png_map.get(cid):
                _add_figure(doc, f"图 {idx}：{ctitle}", png_map[cid])

        # Chapter 2: 五档效期健康度与高企/环保续期风险对照
        _dx_heading(doc, "二、五档效期健康度与高企/环保续期风险对照", "逐层比对各候选主体证照效期分布、历史旧批、高企延续与环保排污覆盖")
        expiry_matrix_specs = [
            ("各企业证照记录数", lambda b, pe: f"{int(b.get('tracked_total') or 0)} 项", "按持证企业分别统计"),
            ("有效在期（>180天）", lambda b, pe: f"{int(b.get('valid_count') or 0)} 项", "核对拟投标项目要求的证书剩余有效期"),
            ("长期有效许可", lambda b, pe: f"{int(b.get('long_term_count') or 0)} 项", "含长期批文与远期占位日期归一"),
            ("90天内临期预警", lambda b, pe: f"{int(b.get('expiring_90d') or 0)} 项", "优先核对续办受理回执"),
            ("180天内预警", lambda b, pe: f"{int(b.get('expiring_180d') or 0)} 项", "按发证机关要求安排续证"),
            ("已过期（实质未续期）", lambda b, pe: f"{int(b.get('expired_active') or 0)} 项", "评标前须索取换证回执或确认业务已结"),
            ("已过期（历史换证旧批）", lambda b, pe: f"{int(b.get('expired_superseded') or 0)} 项", "同主体已有新批次覆盖，仅作历史归档"),
            ("未披露到期日", lambda b, pe: f"{int(b.get('unknown_date') or 0)} 项", "公开公示未列截止日，签约前查验原件"),
            ("高新技术企业认定状态", lambda b, pe: _clean(b.get("hitech_status"), "未见记录"), "对照高企认定与荣誉库最新有效期"),
            ("环保排污许可有效情况", lambda b, pe: f"有效 {int(b.get('pollution_valid') or 0)} / 共 {int(b.get('pollution_count') or 0)} 张", "涉及施工/生产类标的须核查排污许可"),
            ("首次 / 最近获证时间", lambda b, pe: f"{_clean(b.get('first_cert_date'))} 至 {_clean(b.get('last_cert_date'))}", "反映资质持续沉淀周期与近期取证活跃度"),
        ]
        exp_mat_rows = [
            [
                label,
                *[fn(b, per_ent_map.get(b["short_name"]) or {}) for b in bidders],
                note,
            ]
            for label, fn, note in expiry_matrix_specs
        ]
        col_w_exp = round(min(3.4, 7.0 / n_bid), 2)
        rem_w_exp = round(17.0 - 4.0 - col_w_exp * n_bid, 2)
        _dx_table(
            doc,
            ["效期与合规核查维度", *[b["short_name"] for b in bidders], "评标与核验提示"],
            exp_mat_rows,
            [4.0, *([col_w_exp] * n_bid), max(3.6, rem_w_exp)],
        )

        # Chapter 3: 共同持有及各候选独有的证照
        _dx_heading(doc, "三、共同持有及各候选独有的证照", "对照各候选证照类别，按具体招标文件核验必需证照")
        _dx_table(
            doc,
            ["归属分类", "覆盖类别数", "代表性证书类别"],
            [["各方共同持有", f"{len(shared_types)} 类", "、".join(shared_types) or "-"]]
            + [[f"「{ex['short_name']}」独有", f"{ex['exclusive_count']} 类", ex["exclusive_preview"]] for ex in excl_list],
            [3.2, 2.2, 11.6],
        )

        # Detailed cert category comparison matrix
        shared_set = set(shared_types)
        ordered_ctypes: List[str] = list(shared_types)
        seen_ct = set(shared_types)
        for ex in excl_list:
            for ct in (ex.get("exclusive_types") or []):
                if ct not in seen_ct:
                    seen_ct.add(ct)
                    ordered_ctypes.append(ct)
        for b in bidders:
            for ct in (b.get("cert_types") or []):
                if ct not in seen_ct:
                    seen_ct.add(ct)
                    ordered_ctypes.append(ct)

        cat_mat_rows: List[List[Any]] = []
        for ct in ordered_ctypes[:35]:
            holders = [b["short_name"] for b in bidders if ct in (b.get("cert_types") or [])]
            if ct in shared_set or len(holders) == len(bidders):
                attr = "共同持有"
                hint = "基础共性门槛，各方均已覆盖"
            elif len(holders) == 1:
                attr = f"「{holders[0]}」独有"
                hint = "如招标文件要求此类证照，须核对投标人是否持有"
            else:
                attr = f"部分持有（{len(holders)}家）"
                hint = "局部优势项，建议对照标书刚性条款"
            flags = ["已覆盖" if ct in (b.get("cert_types") or []) else "未见记录" for b in bidders]
            cat_mat_rows.append([ct, attr, *flags, hint])
        if cat_mat_rows:
            col_w_cat = round(min(2.2, 4.6 / n_bid), 2)
            rem_w_cat = round(17.0 - 4.8 - 2.6 - col_w_cat * n_bid, 2)
            _dx_table(
                doc,
                ["细分资质/认证类别", "归属属性", *[b["short_name"] for b in bidders], "项目所需证照"],
                cat_mat_rows,
                [4.8, 2.6, *([col_w_cat] * n_bid), max(3.6, rem_w_cat)],
                dedup_label_col=0,
            )

        # Chapter 4: 关键资质证照横向明细台账
        _dx_heading(doc, "四、关键资质证照横向明细台账", "按主体均衡抽取核心资质、高企/排污许可与重点效期证照（含证书编号/许可文号）")

        def _cmp_cert_rank(c: Mapping[str, Any]) -> Tuple[int, int, str]:
            al = str(c.get("alert_status") or "")
            kd = str(c.get("kind") or "")
            sup = bool(c.get("superseded"))
            dl = c.get("days_left")
            dl_num = int(dl) if isinstance(dl, int) else 99999
            kind_prio = {"高新技术认证": 0, "高新技术企业认证": 0, "排污许可证": 1, "企业资质": 2, "荣誉资质": 3, "行政许可": 4}.get(kd, 5)
            if al == "90天内临期":
                return (0, dl_num, kd)
            if al == "已过期" and not sup:
                return (1, kind_prio * 10000 + abs(dl_num), kd)
            if al == "180天内预警":
                return (2, dl_num, kd)
            if al == "有效在期":
                return (3, kind_prio * 10000 + dl_num, kd)
            if al == "长期有效":
                return (4, kind_prio * 10000, kd)
            return (5, kind_prio * 10000, kd)

        per_bid_quota = max(10, 26 // n_bid)
        cmp_cert_rows: List[List[Any]] = []
        for b in bidders:
            b_short = str(b.get("short_name") or "")
            b_full = str(b.get("name") or "")
            b_certs = [
                c for c in unified_certs
                if str(c.get("entity_group") or "") == b_short or str(c.get("bidder_full") or "") == b_full
            ]
            b_certs.sort(key=_cmp_cert_rank)
            b_raw_rows = []
            for c in b_certs[:50]:
                dl_lbl = _days_left_label(c, short=True)
                exp_str = f"{_clean(c.get('expire_date'))}" + (f"（{dl_lbl}）" if dl_lbl != "-" else "")
                st_str = f"{_clean(c.get('alert_status'))}{'·旧批' if c.get('superseded') else ''}"
                b_raw_rows.append([
                    b_short,
                    _clean(c.get("kind")),
                    _fmt_cert_name(c.get("name"), _clean(c.get("level"))),
                    _clean(c.get("level")),
                    str(c.get("authority") or "-"),
                    f"{exp_str} · {st_str}",
                ])
            cmp_cert_rows.extend(_dedup_table_rows(b_raw_rows, label_col=2)[:per_bid_quota])

        _dx_table(
            doc,
            ["候选主体", "证照大类", "证照/许可名称", "证书编号/许可文号", "发证机关", "截止日期与状态"],
            cmp_cert_rows[:28],
            [1.9, 1.8, 3.5, 3.2, 3.3, 3.3],
            dedup_label_col=2,
        )

        # Chapter 5: 各候选行政处罚与严重违法失信记录
        _dx_heading(doc, "五、各候选行政处罚与严重违法失信记录", f"记录日期分界：{dual.get('cutoff_date', '-')} ｜ 列出近12个月新增处罚与较早记录")
        _dx_table(
            doc,
            ["候选主体", "记录时段", "决定日期", "违法类型/事由", "决定文书号", "执法机关与摘要"],
            [
                [
                    r.get("主体简称"),
                    r.get("时效轨道"),
                    r.get("处罚决定日"),
                    r.get("违法类型"),
                    _clean(r.get("文书号")),
                    f"{_clean(r.get('执法机关'))}：{__import__('docx_report_kit')._fit_complete_clauses(_clean(r.get('处罚摘要')), max_chars=110, end_period=False)}",
                ]
                for r in pen_rows[:18]
            ]
            or [["全部主体", "当前及历史均无记录", "-", "行政处罚 0 条、严重违法 0 条", "-", "已查询的处罚记录"]],
            [1.9, 2.3, 1.9, 3.1, 2.4, 5.4],
            dedup_label_col=3,
        )

        _dx_append_clean_appendix(doc, payload, "compare", caliber_formal=cf)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


# --------------------------------------------------------------------------- #
# 4. Executive IM Markdown Brief (`compliance` & `compare`)
# --------------------------------------------------------------------------- #

def render_scenario_brief_markdown(payload: Mapping[str, Any]) -> str:
    mode = resolve_scenario_mode(payload)
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or dt.date.today().isoformat()

    if mode == "compliance":
        m = core.get("compliance_audit") or {}
        sname = str(m.get("subject_name") or "目标企业")
        cf = m.get("caliber_formal") or {}
        hyg = m.get("data_hygiene") or {}
        ht_chk = m.get("hitech_renewal_check") or {}
        urgent = list(m.get("urgent_certs") or [])
        dual = m.get("risk_dual_track") or {}
        bid_corr = m.get("bidding_correlation") or {}
        metrics = [x for x in (payload.get("metrics") or []) if isinstance(x, Mapping) and x.get("value") not in (None, "", "-")]

        lines: List[str] = [
            f"# 证照效期与合规审计速报 · {sname}",
            "",
            "## 一、核心合规审计研判",
            "",
        ]
        for c in (m.get("executive_highlights") or [])[:4]:
            lines.append(f"- **【{c.get('tag', '-')}】{c.get('title', '-')}**：{highlight_conclusion_markdown(c.get('body', '-'))}")
        lines.extend([
            "",
            "## 二、口径与边界",
            "",
            f"- **数据范围**：{highlight_conclusion_markdown(cf.get('data_scope', '-'))}",
            f"- **参考依据**：{_clean(cf.get('reference_basis', '-'))}",
            f"- **需要注意的点**：{_clean(cf.get('attention_text', '-'))}",
            "",
            "## 三、风险时效分层（当前存续/近12个月 vs 历史已结）",
            "",
            f"- **综合研判**：{_clean(dual.get('verdict'), '未取得处罚核查结果')}（日期分界：{dual.get('cutoff_date', '-')}）",
            "- **当前存续 / 近12个月新增风险**：" + ("；".join(str(x.get("label") or "") for x in (dual.get("current_items") or [])) or "行政处罚 0 条、在列严重违法失信 0 条"),
            "- **历史已结 / 12个月前风险**：" + ("；".join(str(x.get("label") or "") for x in (dual.get("historical_items") or [])) or "历史行政处罚 0 条、历史移出严重违法 0 条"),
            "",
            "## 四、核心量化指标与高企续期核查",
            "",
            f"- **高企续期专项核查（{_clean(ht_chk.get('status'))}）**：{highlight_conclusion_markdown(ht_chk.get('summary', '-'))}",
            f"- **招投标资格适配**：累计关联标讯 `{int(bid_corr.get('bid_total') or 0):,} 条`｜{_clean(bid_corr.get('eligibility_verdict'))}",
            "",
            "| 指标 | 数值 | 口径说明 |",
            "| --- | --- | --- |",
        ])
        for k in (m.get("kpis") or []):
            lines.append(f"| **{k['label']}** | `{k['value']}` | {_clean(k['hint'])} |")
        for mt in metrics[:6]:
            if mt.get("label") not in {k["label"] for k in (m.get("kpis") or [])}:
                lines.append(f"| **{mt['label']}** | `{mt['value']}` | {_clean(mt.get('hint'))} |")
        lines.extend(["", f"## 五、紧急续办与过期重点清单（共 {len(urgent)} 项，展示前 {min(10, len(urgent))} 项）", ""])
        if urgent:
            for c in urgent[:10]:
                d_txt = f"剩余 {c['days_left']} 天" if isinstance(c.get("days_left"), int) and c["days_left"] >= 0 else (f"已过期 {abs(c['days_left'])} 天" if isinstance(c.get("days_left"), int) else "-")
                lines.append(f"- **[{c.get('priority')}]** `{c.get('kind')}`「{c.get('name')}」｜截止 `{c.get('expire_date')}`（{d_txt}）｜{c.get('renewal_note')}")
        else:
            lines.append("- 未检出未续期已过期或 180 天内临期证照。")
        lines.extend([
            "",
            "## 六、数据问题发现以及处理方式",
            "",
            f"- **核查总览**：{highlight_conclusion_markdown(hyg.get('summary_text', '-'))}",
        ])
        for fa in (hyg.get("findings_and_actions") or []):
            lines.append(f"- **{fa.get('问题类型', '-')}**：{fa.get('发现情况', '-')} → 处理方式：{fa.get('处理方式', '-')}")
        lines.extend(["", "## 七、指标口径与专业术语注释", ""])
        for t, d in _SCENARIO_GLOSSARY["compliance"]:
            lines.append(f"- **{t}**：{d}")
        lines.extend(["", "---", f"注：完整交互式审计看板、离线矢量图表、A4 PDF、Excel「证照有效期预警台账」与 Word 专报请查看同目录成品文件（生成日期：{gen_date}）。"])
        return "\n".join(lines).rstrip() + "\n"

    # compare
    m = core.get("bidder_compare") or {}
    sname = str(m.get("subject_name") or "多主体资质对标")
    cf = m.get("caliber_formal") or {}
    hyg = m.get("data_hygiene") or {}
    bidders = list(m.get("bidders") or [])
    shared_types = list(m.get("shared_cert_types") or [])
    excl_list = list(m.get("exclusive_by_bidder") or [])
    dual = m.get("risk_dual_track") or {}

    lines = [
        f"# 多主体资质准入对标速报 · {sname}",
        "",
        "## 一、多投标主体核心准入研判",
        "",
    ]
    for c in (m.get("executive_highlights") or [])[:4]:
        lines.append(f"- **【{c.get('tag', '-')}】{c.get('title', '-')}**：{highlight_conclusion_markdown(c.get('body', '-'))}")
    lines.extend([
        "",
        "## 二、口径与边界",
        "",
        f"- **数据范围**：{highlight_conclusion_markdown(cf.get('data_scope', '-'))}",
        f"- **参考依据**：{_clean(cf.get('reference_basis', '-'))}",
        f"- **需要注意的点**：{_clean(cf.get('attention_text', '-'))}",
        "",
        "## 三、风险时效分层（当前存续/近12个月 vs 历史已结）",
        "",
        f"- **综合研判**：{_clean(dual.get('verdict'), '未取得处罚核查结果')}（日期分界：{dual.get('cutoff_date', '-')}）",
        "- **当前存续 / 近12个月新增风险**：" + ("；".join(str(x.get("label") or "") for x in (dual.get("current_items") or [])) or "各主体近12个月均无新增行政处罚与在列严重违法"),
        "- **历史已结 / 12个月前风险**：" + ("；".join(str(x.get("label") or "") for x in (dual.get("historical_items") or [])) or "各主体均无12个月前历史处罚记录"),
        "",
        "## 四、候选主体资质准入横向对照",
        "",
        "| 候选主体 | 证书总量(近1年) | 企业资质/荣誉 | 行政许可/有效排污 | 高企状态 | 有效(含长期)/实质过期 | 招投标 | 处罚(12月/历史) | 相对综合分 |",
        "| --- | --- | --- | --- | --- | --- | ---: | --- | ---: |",
    ])
    for b in bidders:
        lines.append(
            f"| **{b['short_name']}** | `{b['profile_total']:,}` (+{b['recent_year']}) | `{b['enterprise_count']} / {b['honor_count']}` | `{b['license_count']} / {b['pollution_valid']}` | {b['hitech_status']} | `{b['valid_total']} / {b['expired_active']}` | `{b['bid_total']:,}` | `近12月{b['penalty_current_12m']} / 历史{b['penalty_historical']}` | `约 {b['composite_score']}` |"
        )
    lines.extend([
        "",
        f"## 五、证书类别交集（{len(shared_types)} 类）与独有门槛",
        "",
        f"- **各方共同持有（{len(shared_types)} 类）**：{'、'.join(shared_types) or '-'}",
    ])
    for ex in excl_list:
        lines.append(f"- **「{ex['short_name']}」独有（{ex['exclusive_count']} 类）**：{ex['exclusive_preview']}")
    lines.extend([
        "",
        "## 六、数据问题发现以及处理方式",
        "",
        f"- **核查总览**：{highlight_conclusion_markdown(hyg.get('summary_text', '-'))}",
    ])
    for fa in (hyg.get("findings_and_actions") or []):
        lines.append(f"- **{fa.get('问题类型', '-')}**：{fa.get('发现情况', '-')} → 处理方式：{fa.get('处理方式', '-')}")
    lines.extend(["", "## 七、指标口径与专业术语注释", ""])
    for t, d in _SCENARIO_GLOSSARY["compare"]:
        lines.append(f"- **{t}**：{d}")
    lines.extend(["", "---", f"注：完整交互式横向对标看板、离线矢量图表、A4 PDF、Excel 对标台账与 Word 专报请查看同目录成品文件（生成日期：{gen_date}）。"])
    return "\n".join(lines).rstrip() + "\n"
