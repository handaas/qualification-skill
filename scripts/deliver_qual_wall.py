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
        f'<div class="panel-title">{_esc(title)}</div>'
        f'<div class="chart-canvas" data-chart="{_esc(chart_type)}" data-spec="{spec_json}"></div>'
        '</div>'
    )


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
    ec = model.get("expiry_counts") or {}

    charts: List[str] = []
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
            f'<td>{_esc(x.get("fetched_total", 0))} 项（企业资质 {_esc(x.get("enterprise_count", 0))} / 许可 {_esc(x.get("license_count", 0))} / 高新 {_esc(x.get("hitech_count", 0))} / 荣誉 {_esc(x.get("honor_count", 0))}）</td>'
            f'<td>{_esc(x.get("relation"))}</td></tr>'
            for x in sub_list
        )
        sub_agg_html = (
            '<section class="card"><div class="panel-title">集团母公司与核心运营主体资质分布对照（按所属主体分列）</div>'
            f'<div style="font-size:12px;color:var(--muted);margin-bottom:8px;">{_esc(sub_agg.get("trigger_reason"))}；{_esc(sub_agg.get("dedup_note"))}</div>'
            '<table style="width:100%;border-collapse:collapse;font-size:12.5px;"><thead><tr style="background:var(--navy);color:#fff;"><th style="padding:7px;text-align:left;">层级标注</th><th style="padding:7px;text-align:left;">所属主体</th><th style="padding:7px;text-align:left;">归集证照构成</th><th style="padding:7px;text-align:left;">口径说明</th></tr></thead>'
            f'<tbody>{p_row}{s_rows}</tbody></table></section>'
        )

    entities_opt = list(dict.fromkeys(str(c.get("entity_group") or "母公司本级") for c in certs))
    kinds_opt = sorted({str(c.get("kind") or "") for c in certs if c.get("kind")})
    alerts_opt = sorted({str(c.get("alert_status") or "") for c in certs if c.get("alert_status")})
    cards_html = "".join(
        f'<div class="qcard {"q-red" if "过期" in str(c.get("alert_status")) else ("q-amb" if "临期" in str(c.get("alert_status")) else ("q-ok" if c.get("alert_status") == "有效" else ""))}">'
        f'<div class="qtop"><span class="badge">{_esc(c.get("kind"))}</span><span class="badge" style="{"background:var(--amber-bg);color:var(--amber-fg);" if str(c.get("entity_group") or "母公司本级") != "母公司本级" else ""}">{_esc(c.get("entity_group") or "母公司本级")}</span><span class="st">{_esc(c.get("alert_status"))}</span></div>'
        f'<div class="qname">{_esc(c.get("name"))}</div>'
        f'<div class="qmeta">所属主体：{_esc(c.get("entity_group") or "母公司本级")}</div>'
        f'<div class="qmeta">发证机关：{_esc(c.get("authority"))}</div>'
        f'<div class="qmeta">级别/文号：{_esc(c.get("level"))}</div>'
        f'<div class="qmeta">发布：{_esc(c.get("issue_date"))} ｜ 截止：{_esc(c.get("expire_date"))}</div>'
        '</div>'
        for c in certs
    ) or '<div class="empty-tip">当前未返回资质证书记录。</div>'

    cert_json = json.dumps({"subject": model.get("subject_name"), "certs": certs}, ensure_ascii=False).replace("</", "<\\/")
    kw_placeholder = "输入高新、排污、许可、发证机关..." if ext_on else "输入高新、许可、发证机关..."
    hygiene_html = (
        f'<div class="notice" style="border-left-color:#0284c7;background:var(--badge);color:var(--badge-fg);">'
        f'<strong>数据问题发现以及处理方式：</strong>{_esc(hygiene.get("summary_text"))}</div>'
        if hygiene.get("summary_text") else ""
    )
    findings = [f for f in (forensics.get("findings") or []) if isinstance(f, Mapping)]
    cross_rows = [c for c in (forensics.get("cross_verifications") or []) if isinstance(c, Mapping)] if deep_on else []
    forensics_html = ""
    if findings or cross_rows:
        f_tr = "".join(
            f'<tr><td><span class="badge">{_esc(f.get("layer"))}</span></td><td><strong>{_esc(f.get("title"))}</strong></td>'
            f'<td>{_esc(f.get("risk_level"))}</td><td>{_esc(f.get("evidence"))}</td><td>{_esc(f.get("action"))}</td></tr>'
            for f in findings
        )
        c_tbl = ""
        if deep_on and cross_rows:
            c_tr = "".join(
                f'<tr><td><strong>{_esc(c.get("核验维度"))}</strong></td><td><code>{_esc(c.get("来源MCP"))}</code></td><td>{_esc(c.get("核查结果"))}</td><td><span class="badge">{_esc(c.get("关注级别"))}</span></td></tr>'
                for c in cross_rows
            )
            c_tbl = f'<div class="panel-title" style="margin-top:14px;">招投标门槛与行政处罚吊销交叉核验</div><table style="width:100%;border-collapse:collapse;font-size:12.5px;"><thead><tr style="background:var(--navy);color:#fff;"><th style="padding:7px;text-align:left;">核验维度</th><th style="padding:7px;text-align:left;">数据来源</th><th style="padding:7px;text-align:left;">核查结果</th><th style="padding:7px;text-align:left;">关注级别</th></tr></thead><tbody>{c_tr}</tbody></table>'
        forensics_html = (
            '<section class="card"><div class="panel-title">资质到期悬崖与合规穿透研判</div>'
            f'<table style="width:100%;border-collapse:collapse;font-size:12.5px;"><thead><tr style="background:var(--navy);color:#fff;"><th style="padding:7px;text-align:left;">层级</th><th style="padding:7px;text-align:left;">研判主题</th><th style="padding:7px;text-align:left;">关注级别</th><th style="padding:7px;text-align:left;">客观事实依据</th><th style="padding:7px;text-align:left;">核查建议</th></tr></thead><tbody>{f_tr}</tbody></table>'
            f'{c_tbl}</section>'
        )

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(model.get('subject_name'))} · 企业合规资质认证墙</title>
<style>
:root{{--bg:#f4f7fb;--card:#fff;--ink:#0f172a;--muted:#475569;--navy:#0b3768;--accent:#0284c7;--border:#dbe3ef;--amber-bg:#fef3c7;--amber-fg:#92400e;--red-bg:#fee2e2;--red-fg:#991b1b;--good-bg:#dcfce7;--good-fg:#166534;--badge:#e8f1fa;--badge-fg:#0b3768;}}
body.theme-dark{{--bg:#0b1220;--card:#111a2e;--ink:#e2e8f0;--muted:#94a3b8;--navy:#1e3a5f;--accent:#38bdf8;--border:#24324d;--amber-bg:#3b2d12;--amber-fg:#fcd34d;--red-bg:#3b1820;--red-fg:#fca5a5;--good-bg:#143326;--good-fg:#86efac;--badge:#1b2c48;--badge-fg:#93c5fd;}}
*{{box-sizing:border-box;}}body{{margin:0;background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;line-height:1.55;}}
.topbar{{background:var(--navy);color:#fff;padding:18px 28px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;}}
.topbar h1{{margin:0;font-size:20px;}} .topbar .sub{{font-size:12px;opacity:.85;margin-top:4px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}
.btn{{border:1px solid rgba(255,255,255,.3);background:rgba(255,255,255,.12);color:#fff;padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;}}
.wrap{{max-width:1280px;margin:0 auto;padding:20px;display:flex;flex-direction:column;gap:16px;}}
.notice{{background:var(--amber-bg);color:var(--amber-fg);border-left:4px solid #d97706;padding:10px 14px;border-radius:8px;font-size:12.5px;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;}}
.kpi{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:12px 14px;}} .kpi .kl{{font-size:11.5px;color:var(--muted);}} .kpi .kv{{font-size:22px;font-weight:700;color:var(--navy);margin-top:4px;}}
body.theme-dark .kpi .kv{{color:var(--accent);}}
.card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:16px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:10px;border-bottom:2px solid var(--border);padding-bottom:6px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(400px,1fr));gap:16px;}}
.chart-card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px;}}
.chart-canvas{{width:100%;height:290px;}}
.filter-bar{{display:flex;gap:12px;flex-wrap:wrap;align-items:end;margin-bottom:12px;}}
.fgroup{{display:flex;flex-direction:column;gap:4px;min-width:150px;}} .fgroup label{{font-size:11.5px;color:var(--muted);}}
select,input{{padding:6px 9px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:12px;}}
.wall{{display:grid;grid-template-columns:repeat(auto-fill,minmax(285px,1fr));gap:12px;}}
.qcard{{border:1px solid var(--border);border-radius:10px;padding:12px 14px;background:var(--card);}}
.q-red{{border-left:4px solid #dc2626;background:var(--red-bg);color:var(--red-fg);}}
.q-amb{{border-left:4px solid #d97706;background:var(--amber-bg);color:var(--amber-fg);}}
.q-ok{{border-left:4px solid #16a34a;}}
.qtop{{display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:6px;}} .st{{font-size:11px;font-weight:600;}}
.qname{{font-weight:700;font-size:13.5px;margin-bottom:6px;}} .qmeta{{font-size:11.5px;opacity:.9;margin-top:2px;}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11px;font-weight:600;}}
@media print{{.actions,.filter-bar{{display:none !important;}}}}
</style>
</head>
<body>
<header class="topbar">
  <div>
    <h1>{_esc(model.get('subject_name'))} · 企业合规资质认证墙与到期看板</h1>
    <div class="sub">基准日期：{model.get('as_of')} ｜ 纳管证照：{len(certs)} 项</div>
  </div>
  <div class="actions">
    <button class="btn" id="btnTheme" type="button">切换暗夜/晴空</button>
    <button class="btn" id="btnCsv" type="button">导出证照台账 CSV</button>
    <button class="btn" onclick="window.print()" type="button">打印 / 存PDF</button>
  </div>
</header>
<main class="wrap">
  {hygiene_html}
  <div class="notice"><strong>合规与核验声明：</strong>{_esc(model.get('compliance_note'))}</div>
  <section class="kpi-grid">
    <div class="kpi"><div class="kl">纳管资质证照</div><div class="kv">{len(certs)}</div></div>
    <div class="kpi"><div class="kl">有效证照</div><div class="kv">{ec.get('valid', 0)}</div></div>
    <div class="kpi"><div class="kl">90天内临期预警</div><div class="kv">{ec.get('expiring_90d', 0)}</div></div>
    <div class="kpi"><div class="kl">已过期证照</div><div class="kv">{ec.get('expired', 0)}</div></div>
    <div class="kpi"><div class="kl">未披露到期日(待原件核)</div><div class="kv">{ec.get('unknown_date', 0)}</div></div>
  </section>
  {charts_html}
  {sub_agg_html}
  {forensics_html}
  <section class="card">
    <div class="panel-title">企业资质证书认证墙（<span id="wCnt">{len(certs)}</span> 项）</div>
    <div class="filter-bar">
      <div class="fgroup"><label>所属主体</label><select id="fEnt"><option value="">全部主体</option>{"".join(f"<option value='{_esc(e)}'>{_esc(e)}</option>" for e in entities_opt)}</select></div>
      <div class="fgroup"><label>证照大类</label><select id="fKind"><option value="">全部大类</option>{"".join(f"<option value='{_esc(k)}'>{_esc(k)}</option>" for k in kinds_opt)}</select></div>
      <div class="fgroup"><label>到期状态</label><select id="fAlert"><option value="">全部状态</option>{"".join(f"<option value='{_esc(a)}'>{_esc(a)}</option>" for a in alerts_opt)}</select></div>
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
      if(kw && !(eg+' '+c.name+' '+c.authority+' '+c.level).toLowerCase().includes(kw)) return false;
      return true;
    }});
    document.getElementById('wCnt').textContent=rows.length;
    wall.innerHTML=rows.length ? rows.map(c=>{{
      const eg=c.entity_group||'母公司本级';
      const cls=c.alert_status.includes('过期')?'q-red':(c.alert_status.includes('临期')?'q-amb':(c.alert_status==='有效'?'q-ok':''));
      const entStyle=eg!=='母公司本级'?' style="background:var(--amber-bg);color:var(--amber-fg);"':'';
      return '<div class="qcard '+cls+'"><div class="qtop"><span class="badge">'+esc(c.kind)+'</span><span class="badge"'+entStyle+'>'+esc(eg)+'</span><span class="st">'+esc(c.alert_status)+'</span></div><div class="qname">'+esc(c.name)+'</div><div class="qmeta">所属主体：'+esc(eg)+'</div><div class="qmeta">发证机关：'+esc(c.authority)+'</div><div class="qmeta">级别/文号：'+esc(c.level)+'</div><div class="qmeta">发布：'+esc(c.issue_date)+' ｜ 截止：'+esc(c.expire_date)+'</div></div>';
    }}).join('') : '<div style="color:#64748b;">当前筛选条件下无资质证书。</div>';
  }}
  if(fEnt) fEnt.addEventListener('input',render); fKind.addEventListener('input',render); fAlert.addEventListener('input',render); fKw.addEventListener('input',render);
  document.getElementById('btnTheme').onclick=()=>document.body.classList.toggle('theme-dark');
  document.getElementById('btnCsv').onclick=()=>{{
    const head=['所属主体','证书大类','证书名称','级别/文号','发证机关','发布日期','截止日期','预警状态'];
    const lines=[head.join(',')].concat(QUAL_DATA.certs.map(c=>[c.entity_group||'母公司本级',c.kind,c.name,c.level,c.authority,c.issue_date,c.expire_date,c.alert_status].map(v=>'"'+String(v??'').replace(/"/g,'""')+'"').join(',')));
    const blob=new Blob(['\\uFEFF'+lines.join('\\n')],{{type:'text/csv;charset=utf-8;'}});
    const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=(QUAL_DATA.subject||'企业')+'_资质到期预警台账.csv'; a.click();
  }};
}})();
</script>
<script>{vendor_js}</script>
<script>
(function(){{
  if(typeof echarts==='undefined'||typeof handaasChartOption!=='function') return;
  document.querySelectorAll('.chart-frame').forEach(function(frame){{
    var el=frame.querySelector('.chart-canvas'); if(!el) return;
    try{{var spec=JSON.parse(el.getAttribute('data-spec')||'{{}}');var opt=handaasChartOption(spec);if(!opt)return;var ch=echarts.init(el,null,{{renderer:'svg'}});ch.setOption(opt);frame.setAttribute('data-chart-state','interactive');var st=frame.querySelector('.chart-status');if(st)st.textContent='交互视图已就绪';}}catch(e){{}}
  }});
}})();
</script>
</body>
</html>"""
    return embed_static_charts(html_doc, vendor_path)
