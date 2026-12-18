#!/usr/bin/env python3
"""Offline interactive Compliance Qualification Wall & Expiry Board HTML generator."""
from __future__ import annotations

import html
import json
import pathlib
from typing import Any, Dict, List, Mapping

from qual_expiry_model import build_qual_expiry_model
from static_charts import embed_static_charts


def _esc(val: Any) -> str:
    return html.escape("" if val is None else str(val), quote=True)


def _chart_block(title: str, chart_type: str, spec: Dict[str, Any]) -> str:
    spec_json = html.escape(json.dumps(spec, ensure_ascii=False), quote=True)
    return (
        '<div class="chart-card">'
        f'<div class="panel-title"><span>{_esc(title)}</span><span class="badge">离线矢量图</span></div>'
        f'<div class="chart-canvas" data-chart="{_esc(chart_type)}" data-spec="{spec_json}"></div>'
        '</div>'
    )


def _card_class(alert: str, superseded: bool) -> str:
    if alert == "已过期":
        return "q-muted" if superseded else "q-red"
    if alert in ("90天内临期", "180天内预警"):
        return "q-amb"
    if alert in ("有效在期", "长期有效"):
        return "q-ok"
    return ""


def render_qual_wall_html(payload: Mapping[str, Any]) -> str:
    """Render standalone offline HTML Compliance Qualification Wall & Expiry Alert Board."""
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    enabled = ds.get("enabled_modules") if isinstance(ds.get("enabled_modules"), Mapping) else {}
    ext_on = bool(enabled.get("extended_enabled", True))
    deep_on = bool(enabled.get("deep_probe_enabled", False))
    hygiene = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}
    forensics = core.get("qual_forensics") if isinstance(core.get("qual_forensics"), Mapping) else {}
    model = core.get("qual_expiry") or build_qual_expiry_model(
        payload, dry_run=bool(ds.get("dry_run"))
    )
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""

    certs = [c for c in (model.get("unified_certs") or []) if ext_on or c.get("kind") != "排污许可证"]
    cat_dist = list(model.get("category_dist") or [])
    hitech_ind = list(model.get("hitech_industry") or [])
    year_trend = list(model.get("cert_year_trend") or [])
    ec = model.get("expiry_counts") or {}
    tier_dist = [t for t in (model.get("expiry_tier_dist") or []) if int(t.get("数量") or 0) > 0]
    ht_chk = model.get("hitech_renewal_check") if isinstance(model.get("hitech_renewal_check"), Mapping) else {}

    charts: List[str] = []
    if tier_dist:
        charts.append(
            _chart_block(
                "五档证照有效期倒计时分层分布（项）",
                "bar",
                {
                    "type": "bar",
                    "orient": "v",
                    "names": [str(r.get("状态分层")) for r in tier_dist],
                    "values": [int(r.get("数量") or 0) for r in tier_dist],
                    "colors": [str(r.get("颜色") or "#0b5ca8") for r in tier_dist],
                },
            )
        )
    if cat_dist:
        charts.append(
            _chart_block(
                "资质大类结构分布（条）",
                "pie",
                {"type": "pie", "donut": True, "data": [{"name": str(r.get("资质类别")), "value": int(r.get("数量") or 0)} for r in cat_dist]},
            )
        )
    if hitech_ind:
        charts.append(
            _chart_block(
                "高新技术领域覆盖分布（次）",
                "bar",
                {"type": "bar", "orient": "h", "names": [str(r.get("高新技术领域")) for r in hitech_ind][::-1], "values": [float(r.get("覆盖次数") or 0) for r in hitech_ind][::-1]},
            )
        )
    if len(year_trend) >= 2:
        charts.append(
            _chart_block(
                "企业资质获证年度走势（项）",
                "line",
                {
                    "type": "line",
                    "area": True,
                    "x": [str(r.get("年份")) for r in year_trend],
                    "series": [{"name": "新增企业资质", "data": [int(r.get("数量") or 0) for r in year_trend]}],
                },
            )
        )
    if not charts:
        qr = (payload.get("data_source") or {}).get("quality_report") or {}
        cov = int(qr.get("coverage_pct") or 0)
        pop, tot = qr.get("populated_sections", 0), qr.get("total_sections", 0)
        charts.append(
            _chart_block(
                "资质维度证据覆盖度（未披露到期日均标注待核验）",
                "gauge",
                {"type": "gauge", "value": cov, "max": 100, "level": f"覆盖 {cov}%（{pop}/{tot} 节）"},
            )
        )
    charts_html = f'<div class="chart-grid">{"".join(charts)}</div>'

    ht_banner_html = ""
    if ht_chk.get("has_hitech"):
        is_warn = str(ht_chk.get("severity") or "") in ("高关注", "中关注")
        b_bg = "var(--red-bg)" if ht_chk.get("severity") == "高关注" else ("var(--amber-bg)" if is_warn else "var(--good-bg)")
        b_fg = "var(--red-fg)" if ht_chk.get("severity") == "高关注" else ("var(--amber-fg)" if is_warn else "var(--good-fg)")
        b_bd = "#dc2626" if ht_chk.get("severity") == "高关注" else ("#d97706" if is_warn else "#16a34a")
        ht_banner_html = (
            f'<div class="notice" style="background:{b_bg};color:{b_fg};border-left-color:{b_bd};">'
            f'<strong>高新技术企业续期交叉核查（{_esc(ht_chk.get("status"))}）：</strong>'
            f'{_esc(ht_chk.get("summary"))} 建议：{_esc(ht_chk.get("action"))}'
            '</div>'
        )

    sub_agg = model.get("subsidiary_aggregation") if isinstance(model.get("subsidiary_aggregation"), Mapping) else {}
    sub_agg_html = ""
    if sub_agg.get("triggered"):
        sub_list = [x for x in (sub_agg.get("subsidiaries") or []) if isinstance(x, Mapping)]
        p_row = (
            f'<tr><td><span class="badge">母公司本级</span></td>'
            f'<td><strong>{_esc(sub_agg.get("parent_entity") or model.get("subject_name"))}</strong></td>'
            f'<td>{_esc(sub_agg.get("parent_cert_count", 0))} 项</td><td>查询主体本级持证</td></tr>'
        )
        s_rows = "".join(
            f'<tr><td><span class="badge" style="background:var(--amber-bg);color:var(--amber-fg);">核心运营主体</span></td>'
            f'<td><strong>{_esc(x.get("entity"))}</strong></td>'
            f'<td>{_esc(x.get("fetched_total", 0))} 项（企业资质 {_esc(x.get("enterprise_count", 0))} / 许可 {_esc(x.get("license_count", 0))} / 高新 {_esc(x.get("hitech_count", 0))} / 荣誉 {_esc(x.get("honor_count", 0))} / 排污 {_esc(x.get("pollution_count", 0))}）'
            + (f'；概况总量 {_esc(x.get("profile_cert_count"))} 项' if str(x.get("profile_cert_count") or "-") not in ("-", "0") else "")
            + '</td>'
            f'<td>{_esc(x.get("relation"))}</td></tr>'
            for x in sub_list
        )
        sub_agg_html = (
            '<section class="card"><div class="panel-title">集团母公司与核心运营主体资质分布对照（按所属主体分列）</div>'
            f'<div style="font-size:12px;color:var(--muted);margin-bottom:8px;">{_esc(sub_agg.get("trigger_reason"))}；{_esc(sub_agg.get("dedup_note"))}</div>'
            '<table class="data-tbl"><thead><tr><th>层级标注</th><th>所属主体</th><th>归集证照构成</th><th>口径说明</th></tr></thead>'
            f'<tbody>{p_row}{s_rows}</tbody></table></section>'
        )

    entities_opt = list(dict.fromkeys(str(c.get("entity_group") or "母公司本级") for c in certs))
    kinds_opt = sorted({str(c.get("kind") or "") for c in certs if c.get("kind")})
    alerts_opt = [
        st for st in ("已过期", "90天内临期", "180天内预警", "有效在期", "长期有效", "未披露到期日（待原件核验）")
        if any(c.get("alert_status") == st for c in certs)
    ]

    # Cap initial DOM cards to 160 for crisp PDF/HTML performance while JS filters full list
    initial_certs = certs[:160]
    cards_html = "".join(
        f'<div class="qcard {_card_class(str(c.get("alert_status") or ""), bool(c.get("superseded")))}">'
        f'<div class="qtop"><span class="badge">{_esc(c.get("kind"))}</span>'
        f'<span class="badge" style="{"background:var(--amber-bg);color:var(--amber-fg);" if str(c.get("entity_group") or "母公司本级") != "母公司本级" else ""}">{_esc(c.get("entity_group") or "母公司本级")}</span>'
        f'<span class="st">{_esc(c.get("alert_status"))}{" · 历史旧批" if c.get("superseded") else ""}</span></div>'
        f'<div class="qname">{_esc(c.get("name"))}</div>'
        f'<div class="qmeta">发证机关：{_esc(c.get("authority"))}</div>'
        f'<div class="qmeta">级别/文号：{_esc(c.get("level"))}</div>'
        f'<div class="qmeta">发布：{_esc(c.get("issue_date"))} ｜ 截止：{_esc(c.get("expire_date"))}'
        + (f'（剩余 {c["days_left"]} 天）' if isinstance(c.get("days_left"), int) and c["days_left"] >= 0 else (f'（已过期 {abs(c["days_left"])} 天）' if isinstance(c.get("days_left"), int) else ""))
        + '</div>'
        f'<div class="qmeta" style="font-weight:600;">核查提示：{_esc(c.get("renewal_note"))}</div>'
        '</div>'
        for c in initial_certs
    ) or '<div class="empty-tip">当前未返回资质证书记录。</div>'

    cert_json = json.dumps({"subject": model.get("subject_name"), "certs": certs}, ensure_ascii=False).replace("</", "<\\/")
    kw_placeholder = "输入高新、排污、医疗器械、许可、发证机关..." if ext_on else "输入高新、许可、发证机关..."
    hygiene_html = (
        f'<div class="notice" style="border-left-color:#0284c7;background:var(--badge);color:var(--badge-fg);">'
        f'<strong>数据问题发现以及处理方式：</strong>{_esc(hygiene.get("summary_text"))}</div>'
        if hygiene.get("summary_text") else ""
    )

    findings = [f for f in (forensics.get("findings") or []) if isinstance(f, Mapping)]
    cross_rows = [c for c in (forensics.get("cross_verifications") or []) if isinstance(c, Mapping)] if deep_on else []
    raw_risk = core.get("raw_risk") if isinstance(core.get("raw_risk"), Mapping) else {}
    pen_records = [p for p in (raw_risk.get("penalty_records") or []) if isinstance(p, Mapping)] if deep_on else []

    forensics_html = ""
    if findings or cross_rows or pen_records:
        f_tbl = ""
        if findings:
            f_tr = "".join(
                f'<tr><td><span class="badge">{_esc(f.get("layer"))}</span></td><td><strong>{_esc(f.get("title"))}</strong></td>'
                f'<td>{_esc(f.get("risk_level"))}</td><td>{_esc(f.get("evidence"))}</td><td>{_esc(f.get("action"))}</td></tr>'
                for f in findings
            )
            f_tbl = (
                '<table class="data-tbl"><thead><tr><th>核查维度</th><th>研判主题</th><th>关注级别</th><th>客观事实依据</th><th>核查建议</th></tr></thead>'
                f'<tbody>{f_tr}</tbody></table>'
            )
        c_tbl = ""
        if deep_on and cross_rows:
            c_tr = "".join(
                f'<tr><td><strong>{_esc(c.get("核验维度"))}</strong></td><td>{_esc(c.get("数据来源") or c.get("来源MCP") or "公开合规数据")}</td>'
                f'<td>{_esc(c.get("核查结果"))}</td><td><span class="badge">{_esc(c.get("关注级别"))}</span></td></tr>'
                for c in cross_rows
            )
            c_tbl = (
                '<div class="panel-title" style="margin-top:14px;">招投标准入与监管处罚交叉核验</div>'
                '<table class="data-tbl"><thead><tr><th>核验维度</th><th>数据来源</th><th>核查结果</th><th>关注级别</th></tr></thead>'
                f'<tbody>{c_tr}</tbody></table>'
            )
        p_tbl = ""
        if deep_on and pen_records:
            p_tr = "".join(
                f'<tr><td>{_esc(str(p.get("punishDecisionDate") or "-")[:10])}</td>'
                f'<td><strong>{_esc(p.get("punishType") or "-")}</strong></td>'
                f'<td>{_esc(p.get("punishAuthority") or "-")}</td>'
                f'<td>{_esc(p.get("punishId") or "-")}</td>'
                f'<td>{_esc(str(p.get("punishContent") or "-")[:120])}</td></tr>'
                for p in pen_records[:15]
            )
            p_tbl = (
                f'<div class="panel-title" style="margin-top:14px;">行政处罚明细核对（共 {len(pen_records)} 条）</div>'
                '<table class="data-tbl"><thead><tr><th>处罚决定日</th><th>处罚事由/类型</th><th>执法机关</th><th>文书号</th><th>处罚结果摘要</th></tr></thead>'
                f'<tbody>{p_tr}</tbody></table>'
            )
        forensics_html = (
            '<section class="card"><div class="panel-title">证照到期及处罚记录核查</div>'
            f'{f_tbl}{c_tbl}{p_tbl}</section>'
        )

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(model.get('subject_name'))} · 企业资质核查</title>
<style>
:root{{--bg:#f4f7fb;--card:#fff;--ink:#0f172a;--muted:#475569;--navy:#0b3768;--accent:#0284c7;--border:#dbe3ef;--amber-bg:#fef3c7;--amber-fg:#92400e;--red-bg:#fee2e2;--red-fg:#991b1b;--good-bg:#dcfce7;--good-fg:#166534;--badge:#e8f1fa;--badge-fg:#0b3768;}}
body.theme-dark{{--bg:#0b1220;--card:#111a2e;--ink:#e2e8f0;--muted:#94a3b8;--navy:#1e3a5f;--accent:#38bdf8;--border:#24324d;--amber-bg:#3b2d12;--amber-fg:#fcd34d;--red-bg:#3b1820;--red-fg:#fca5a5;--good-bg:#143326;--good-fg:#86efac;--badge:#1b2c48;--badge-fg:#93c5fd;}}
*{{box-sizing:border-box;}}body{{margin:0;background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;line-height:1.55;}}
.topbar{{background:linear-gradient(120deg,#082040,#0b3768 62%,#0284c7);color:#fff;padding:18px 28px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;}}
.topbar h1{{margin:0;font-size:20px;}} .topbar .sub{{font-size:12px;opacity:.88;margin-top:4px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}
.btn{{border:1px solid rgba(255,255,255,.3);background:rgba(255,255,255,.12);color:#fff;padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;}}
.wrap{{max-width:1320px;margin:0 auto;padding:20px;display:flex;flex-direction:column;gap:16px;}}
.notice{{background:var(--amber-bg);color:var(--amber-fg);border-left:4px solid #d97706;padding:10px 14px;border-radius:8px;font-size:12.5px;line-height:1.6;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(168px,1fr));gap:11px;}}
.kpi{{background:var(--card);border:1px solid var(--border);border-top:3px solid var(--navy);border-radius:10px;padding:12px 14px;}}
.kpi.k-red{{border-top-color:#dc2626;}} .kpi.k-amb{{border-top-color:#d97706;}} .kpi.k-ok{{border-top-color:#16a34a;}} .kpi.k-sky{{border-top-color:#0284c7;}}
.kpi .kl{{font-size:11.5px;color:var(--muted);}} .kpi .kv{{font-size:22px;font-weight:800;color:var(--navy);margin-top:4px;font-variant-numeric:tabular-nums;}}
.kpi .kh{{font-size:11px;color:var(--muted);margin-top:2px;}}
body.theme-dark .kpi .kv{{color:var(--accent);}}
.card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:16px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:10px;border-bottom:2px solid var(--border);padding-bottom:6px;display:flex;justify-content:space-between;align-items:center;gap:8px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(420px,1fr));gap:16px;}}
.chart-card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px;}}
.chart-canvas{{width:100%;height:290px;}}
.data-tbl{{width:100%;border-collapse:collapse;font-size:12.5px;}}
.data-tbl th{{background:var(--navy);color:#fff;padding:7px 9px;text-align:left;font-weight:700;}}
.data-tbl td{{padding:7px 9px;border-bottom:1px solid var(--border);vertical-align:top;}}
.data-tbl tr:nth-child(even) td{{background:rgba(15,58,110,.03);}}
.filter-bar{{display:flex;gap:12px;flex-wrap:wrap;align-items:end;margin-bottom:12px;}}
.fgroup{{display:flex;flex-direction:column;gap:4px;min-width:150px;}} .fgroup label{{font-size:11.5px;color:var(--muted);}}
select,input{{padding:6px 9px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:12px;}}
.wall{{display:grid;grid-template-columns:repeat(auto-fill,minmax(285px,1fr));gap:12px;}}
.qcard{{border:1px solid var(--border);border-radius:10px;padding:12px 14px;background:var(--card);}}
.q-red{{border-left:4px solid #dc2626;background:var(--red-bg);color:var(--red-fg);}}
.q-amb{{border-left:4px solid #d97706;background:var(--amber-bg);color:var(--amber-fg);}}
.q-ok{{border-left:4px solid #16a34a;}}
.q-muted{{border-left:4px solid #64748b;opacity:.88;}}
.qtop{{display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:6px;flex-wrap:wrap;}} .st{{font-size:11px;font-weight:700;}}
.qname{{font-weight:700;font-size:13.5px;margin-bottom:6px;}} .qmeta{{font-size:11.5px;opacity:.92;margin-top:2px;}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11px;font-weight:600;}}
@media print{{.actions,.filter-bar{{display:none !important;}}}}
</style>
</head>
<body>
<header class="topbar">
  <div>
    <h1>{_esc(model.get('subject_name'))} · 企业资质及证照有效期</h1>
    <div class="sub">基准日期：{_esc(model.get('as_of'))} ｜ 纳管证照：{len(certs)} 项（有效在期/长期有效 {ec.get('valid_total', 0)} 项 · 临期/预警 {ec.get('expiring_90d', 0) + ec.get('expiring_180d', 0)} 项 · 已过期 {ec.get('expired', 0)} 项）</div>
  </div>
  <div class="actions">
    <button class="btn" id="btnTheme" type="button">切换暗夜/晴空</button>
    <button class="btn" id="btnCsv" type="button">导出证照台账 CSV</button>
    <button class="btn" onclick="window.print()" type="button">打印 / 存PDF</button>
  </div>
</header>
<main class="wrap">
  {hygiene_html}
  {ht_banner_html}
  <div class="notice"><strong>合规与核验声明：</strong>{_esc(model.get('compliance_note'))}</div>
  <section class="kpi-grid">
    <div class="kpi"><div class="kl">纳管资质证照</div><div class="kv">{len(certs)}</div><div class="kh">母公司 {model.get('parent_cert_count', len(certs))} / 子公司 {model.get('subsidiary_cert_count', 0)}</div></div>
    <div class="kpi k-red"><div class="kl">已过期（实质/旧批）</div><div class="kv">{ec.get('expired_active', 0)} / {ec.get('expired_superseded', 0)}</div><div class="kh">总过期 {ec.get('expired', 0)} 项</div></div>
    <div class="kpi k-amb"><div class="kl">90天内临期 / 180天预警</div><div class="kv">{ec.get('expiring_90d', 0)} / {ec.get('expiring_180d', 0)}</div><div class="kh">近半年续期窗口</div></div>
    <div class="kpi k-ok"><div class="kl">有效在期</div><div class="kv">{ec.get('valid', 0)}</div><div class="kh">剩余效期超 180 天</div></div>
    <div class="kpi k-sky"><div class="kl">长期有效</div><div class="kv">{ec.get('long_term', 0)}</div><div class="kh">长期许可/无固定期限</div></div>
    <div class="kpi"><div class="kl">未披露到期日</div><div class="kv">{ec.get('unknown_date', 0)}</div><div class="kh">待核验原件扫描件</div></div>
  </section>
  {charts_html}
  {sub_agg_html}
  {forensics_html}
  <section class="card">
    <div class="panel-title"><span>企业资质证照（共 {len(certs)} 项，当前展示 <span id="wCnt">{len(initial_certs)}</span> 项）</span><span class="badge">按紧迫度排序</span></div>
    <div class="filter-bar">
      <div class="fgroup"><label>所属主体</label><select id="fEnt"><option value="">全部主体</option>{"".join(f"<option value='{_esc(e)}'>{_esc(e)}</option>" for e in entities_opt)}</select></div>
      <div class="fgroup"><label>证照大类</label><select id="fKind"><option value="">全部大类</option>{"".join(f"<option value='{_esc(k)}'>{_esc(k)}</option>" for k in kinds_opt)}</select></div>
      <div class="fgroup"><label>五档到期状态</label><select id="fAlert"><option value="">全部状态</option>{"".join(f"<option value='{_esc(a)}'>{_esc(a)}</option>" for a in alerts_opt)}</select></div>
      <div class="fgroup" style="flex:1;"><label>证照/主体/发证机关检索</label><input id="fKw" type="text" placeholder="{_esc(kw_placeholder)}"></div>
    </div>
    <div class="wall" id="qualWall">{cards_html}</div>
  </section>
</main>
<script>
const QUAL_DATA = {cert_json};
(function(){{
  const fEnt=document.getElementById('fEnt'), fKind=document.getElementById('fKind'), fAlert=document.getElementById('fAlert'), fKw=document.getElementById('fKw'), wall=document.getElementById('qualWall');
  function esc(s){{return String(s??'').replace(/[&<>"]/g,c=>({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}}[c]));}}
  function render(){{
    const ent=fEnt?fEnt.value:'', kd=fKind.value, al=fAlert.value, kw=fKw.value.trim().toLowerCase();
    const rows=QUAL_DATA.certs.filter(c=>{{
      const eg=c.entity_group||'母公司本级';
      if(ent && eg!==ent) return false;
      if(kd && c.kind!==kd) return false;
      if(al && c.alert_status!==al) return false;
      if(kw && !(eg+' '+c.name+' '+c.authority+' '+c.level+' '+(c.renewal_note||'')).toLowerCase().includes(kw)) return false;
      return true;
    }});
    const shown=rows.slice(0,200);
    document.getElementById('wCnt').textContent=rows.length;
    wall.innerHTML=shown.length ? shown.map(c=>{{
      const eg=c.entity_group||'母公司本级';
      const cls=c.alert_status==='已过期'?(c.superseded?'q-muted':'q-red'):(c.alert_status.includes('临期')||c.alert_status.includes('预警')?'q-amb':(c.alert_status.includes('有效')?'q-ok':''));
      const entStyle=eg!=='母公司本级'?' style="background:var(--amber-bg);color:var(--amber-fg);"':'';
      const dTxt=(typeof c.days_left==='number')?(c.days_left>=0?'（剩余 '+c.days_left+' 天）':'（已过期 '+Math.abs(c.days_left)+' 天）'):'';
      return '<div class="qcard '+cls+'"><div class="qtop"><span class="badge">'+esc(c.kind)+'</span><span class="badge"'+entStyle+'>'+esc(eg)+'</span><span class="st">'+esc(c.alert_status)+(c.superseded?' · 历史旧批':'')+'</span></div><div class="qname">'+esc(c.name)+'</div><div class="qmeta">发证机关：'+esc(c.authority)+'</div><div class="qmeta">级别/文号：'+esc(c.level)+'</div><div class="qmeta">发布：'+esc(c.issue_date)+' ｜ 截止：'+esc(c.expire_date)+dTxt+'</div><div class="qmeta" style="font-weight:600;">核查提示：'+esc(c.renewal_note||'-')+'</div></div>';
    }}).join('') : '<div style="color:#64748b;">当前筛选条件下无资质证书。</div>';
  }}
  if(fEnt) fEnt.addEventListener('input',render); fKind.addEventListener('input',render); fAlert.addEventListener('input',render); fKw.addEventListener('input',render);
  document.getElementById('btnTheme').onclick=()=>document.body.classList.toggle('theme-dark');
  document.getElementById('btnCsv').onclick=()=>{{
    const head=['所属主体','证书大类','证书名称','级别/文号','发证机关','发布日期','截止日期','剩余天数','原始状态','五档预警状态','续证核查提示'];
    const lines=[head.join(',')].concat(QUAL_DATA.certs.map(c=>[c.entity_group||'母公司本级',c.kind,c.name,c.level,c.authority,c.issue_date,c.expire_date,c.days_left??'-',c.raw_status,c.alert_status,c.renewal_note||'-'].map(v=>'"'+String(v??'').replace(/"/g,'""')+'"').join(',')));
    const blob=new Blob(['\\uFEFF'+lines.join('\\n')],{{type:'text/csv;charset=utf-8;'}});
    const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=(QUAL_DATA.subject||'企业')+'_证照有效期预警台账.csv'; a.click();
  }};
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
    return embed_static_charts(html_doc, vendor_path)
