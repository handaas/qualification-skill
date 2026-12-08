#!/usr/bin/env python3
"""Generate 4-Sheet Enterprise Qualification & Expiry Alert Excel Workbook (.xlsx)."""
from __future__ import annotations

import datetime as dt
import math
import pathlib
import unicodedata
from typing import Any, List, Mapping, Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from qual_expiry_model import build_qual_expiry_model


_NAVY_FILL = PatternFill("solid", fgColor="FF0B3768")
_WHITE_FILL = PatternFill("solid", fgColor="FFFFFFFF")
_ZEBRA_FILL = PatternFill("solid", fgColor="FFF8FBFF")
_RED_FILL = PatternFill("solid", fgColor="FFFEE2E2")
_AMBER_FILL = PatternFill("solid", fgColor="FFFEF3C7")
_GOOD_FILL = PatternFill("solid", fgColor="FFDCFCE7")

_HEADER_FONT = Font(name="PingFang SC", size=10, bold=True, color="FFFFFFFF")
_TITLE_FONT = Font(name="PingFang SC", size=13, bold=True, color="FF0B3768")
_SEC_FONT = Font(name="PingFang SC", size=11, bold=True, color="FF0B3768")
_BODY_FONT = Font(name="PingFang SC", size=10, color="FF1E293B")
_BOLD_FONT = Font(name="PingFang SC", size=10, bold=True, color="FF0F172A")
_MUTED_FONT = Font(name="PingFang SC", size=9, color="FF64748B")

_THIN = Side(style="thin", color="FFCBD5E1")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _vw(text: str) -> float:
    return sum(2.05 if unicodedata.east_asian_width(ch) in ("W", "F") else 1.0 for ch in text)


def _lines(text: str, width: float) -> int:
    if not text:
        return 1
    usable = max(8.0, width - 2.5)
    return max(1, sum(max(1, math.ceil((_vw(ln) * 1.08) / usable)) for ln in str(text).split("\n")))


def _banner(ws, max_col: int, title: str, subtitle: str) -> int:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = _TITLE_FONT
    c1.alignment = Alignment(vertical="center")
    c2 = ws.cell(2, 1, subtitle)
    c2.font = _MUTED_FONT
    c2.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 24
    return 4


def _prune_sparse_cols(
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths: Sequence[float],
    wrap_cols: set[int] | None = None,
    center_cols: set[int] | None = None,
    threshold: float = 0.60,
):
    if len(rows) < 3 or len(headers) <= 3:
        return headers, rows, widths, wrap_cols or set(), center_cols or set()
    keep = [0]
    for idx in range(1, len(headers)):
        empty_n = sum(1 for r in rows if idx >= len(r) or str(r[idx] if r[idx] is not None else "").strip() in ("", "-", "—", "暂无", "None"))
        if empty_n / len(rows) < threshold:
            keep.append(idx)
    if len(keep) < 3 or len(keep) == len(headers):
        return headers, rows, widths, wrap_cols or set(), center_cols or set()
    idx_map = {old + 1: new + 1 for new, old in enumerate(keep)}
    new_h = [headers[i] for i in keep]
    new_w = [widths[i] for i in keep]
    new_r = [[r[i] if i < len(r) else "-" for i in keep] for r in rows]
    new_wrap = {idx_map[c] for c in (wrap_cols or set()) if c in idx_map}
    new_center = {idx_map[c] for c in (center_cols or set()) if c in idx_map}
    return new_h, new_r, new_w, new_wrap, new_center


def _table(
    ws,
    start_row: int,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths: Sequence[float],
    *,
    wrap_cols: set[int] | None = None,
    center_cols: set[int] | None = None,
    status_col: int | None = None,
    prune_empty: bool = False,
) -> int:
    wrap_cols = wrap_cols or set()
    center_cols = center_cols or set()
    if prune_empty and status_col is None:
        headers, rows, widths, wrap_cols, center_cols = _prune_sparse_cols(headers, rows, widths, wrap_cols, center_cols)
    ws.row_dimensions[start_row].height = 26
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
        c = ws.cell(start_row, idx, h)
        c.fill = _NAVY_FILL
        c.font = _HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDER
    if not rows:
        ws.merge_cells(start_row=start_row + 1, start_column=1, end_row=start_row + 1, end_column=len(headers))
        c = ws.cell(start_row + 1, 1, "当前未返回对应资质记录。")
        c.fill = _ZEBRA_FILL
        c.font = _MUTED_FONT
        for idx in range(1, len(headers) + 1):
            ws.cell(start_row + 1, idx).border = _BORDER
        ws.row_dimensions[start_row + 1].height = 24
        return start_row + 3

    cur = start_row + 1
    for r_i, row in enumerate(rows):
        zebra = r_i % 2 == 1
        max_ln = 1
        for c_i, val in enumerate(row, start=1):
            cell = ws.cell(cur, c_i, val if val not in (None, "") else "-")
            txt = str(cell.value)
            if status_col == c_i:
                if "已过期" in txt or "异常" in txt:
                    cell.fill = _RED_FILL
                    cell.font = _BOLD_FONT
                elif "临期" in txt:
                    cell.fill = _AMBER_FILL
                    cell.font = _BOLD_FONT
                elif txt == "有效" or "IF(" in txt:
                    cell.fill = _GOOD_FILL
                    cell.font = _BOLD_FONT
                else:
                    cell.fill = _ZEBRA_FILL if zebra else _WHITE_FILL
                    cell.font = _MUTED_FONT
            else:
                cell.fill = _ZEBRA_FILL if zebra else _WHITE_FILL
                cell.font = _BOLD_FONT if c_i == 1 else _BODY_FONT
            horiz = "center" if c_i in center_cols else ("right" if isinstance(val, (int, float)) else "left")
            cell.alignment = Alignment(horizontal=horiz, vertical="top" if c_i in wrap_cols else "center", wrap_text=(c_i in wrap_cols))
            cell.border = _BORDER
            if isinstance(val, dt.date):
                cell.number_format = "yyyy-mm-dd"
            if c_i in wrap_cols:
                max_ln = max(max_ln, _lines(txt, widths[c_i - 1]))
        ws.row_dimensions[cur].height = max(22, min(110, max_ln * 15 + 8))
        cur += 1
    return cur + 1


def build_qual_workbook(payload: Mapping[str, Any], output_path: str | pathlib.Path) -> pathlib.Path:
    """Write Enterprise Qualification Certificate, Expiry Alert & Forensics Workbook (.xlsx)."""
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
    wb = openpyxl.Workbook()

    certs = [c for c in (model.get("unified_certs") or []) if ext_on or c.get("kind") != "排污许可证"]
    c_start = 5
    c_end = max(c_start, c_start + len(certs) - 1)

    # Sheet 1: 资质到期预警与总览
    ws1 = wb.active
    ws1.title = "资质到期预警与总览"
    hyg_txt = f" | 数据清洗：{hygiene.get('summary_text')}" if hygiene.get("summary_text") else ""
    r = _banner(ws1, 4, f"{model['subject_name']} · 合规资质证书清单与到期动态预警", f"{model['compliance_note']}{hyg_txt}")
    ws1.cell(r, 1, "一、资质到期状态实时统计（连接 Sheet2 动态日期公式）").font = _SEC_FONT
    r += 1
    alert_summary = [
        ["纳管证书记录数", f"=COUNTA('全量证书到期预警台账'!C{c_start}:C{c_end})" if certs else 0, "有效证书数", f"=COUNTIF('全量证书到期预警台账'!J{c_start}:J{c_end},\"有效\")" if certs else 0],
        ["90天内临期预警", f"=COUNTIF('全量证书到期预警台账'!J{c_start}:J{c_end},\"90天内临期\")" if certs else 0, "已过期证书数", f"=COUNTIF('全量证书到期预警台账'!J{c_start}:J{c_end},\"已过期\")" if certs else 0],
        ["未披露到期日(待原件核)", f"=COUNTIF('全量证书到期预警台账'!J{c_start}:J{c_end},\"未披露到期日\")" if certs else 0, "计算基准日", model.get("as_of")],
    ]
    r = _table(ws1, r, ["预警口径", "公式/计数", "预警口径", "公式/值"], alert_summary, [26, 28, 26, 28], center_cols={2, 4})
    sub_agg = model.get("subsidiary_aggregation") if isinstance(model.get("subsidiary_aggregation"), Mapping) else {}
    if sub_agg.get("triggered"):
        ws1.cell(r, 1, "二、集团母公司与核心运营主体资质分布对照（独立口径）").font = _SEC_FONT
        r += 1
        sub_ov = [
            ["母公司本级", sub_agg.get("parent_entity") or model["subject_name"], f"{sub_agg.get('parent_cert_count', 0)} 项", "查询主体本级公开持证"]
        ] + [
            [
                "核心运营主体",
                str(x.get("entity") or "-"),
                f"{x.get('fetched_total', 0)} 项（企业资质 {x.get('enterprise_count', 0)} / 许可 {x.get('license_count', 0)} / 高新 {x.get('hitech_count', 0)} / 荣誉 {x.get('honor_count', 0)}）",
                str(x.get("relation") or "独立主体持证，不直接替代母公司投标资格"),
            ]
            for x in (sub_agg.get("subsidiaries") or [])
            if isinstance(x, Mapping)
        ]
        r = _table(ws1, r, ["层级标注", "主体全称", "归集证照构成", "口径说明"], sub_ov, [16, 30, 34, 34], wrap_cols={2, 3, 4}, center_cols={1})
    ws1.cell(r, 1, ("三、" if sub_agg.get("triggered") else "二、") + "资质证书概况（公开数据原值）").font = _SEC_FONT
    r += 1
    prof_rows = [[k, v] for k, v in (model.get("cert_profile") or {}).items()]
    _table(ws1, r, ["概况字段", "内容"], prof_rows, [26, 56], wrap_cols={2})
    ws1.freeze_panes = "A5"

    # Sheet 2: 全量证书到期预警台账
    ws2 = wb.create_sheet("全量证书到期预警台账")
    r = _banner(ws2, 10, f"{model['subject_name']} · 全量资质许可与证书到期动态追踪表", "A 列区分母公司本级与核心运营主体；H/I/J 列使用 Excel 日期公式实时预警；缺失到期日保留「未披露到期日」。")
    cert_rows: List[List[Any]] = []
    for idx, c in enumerate(certs):
        rr = c_start + idx
        exp_val: Any = "-"
        if c.get("expire_date_obj"):
            exp_val = dt.date.fromisoformat(str(c["expire_date_obj"]))
        elif c.get("expire_date") not in (None, "", "-"):
            exp_val = str(c["expire_date"])
        cert_rows.append([
            c.get("entity_group") or "母公司本级",
            c.get("kind"),
            c.get("name"),
            c.get("level"),
            c.get("authority"),
            c.get("issue_date"),
            exp_val,
            f'=IF(ISNUMBER(G{rr}),G{rr}-TODAY(),"未披露")',
            c.get("raw_status"),
            f'=IF(ISNUMBER(H{rr}),IF(H{rr}<0,"已过期",IF(H{rr}<=90,"90天内临期","有效")),"未披露到期日")',
        ])
    _table(ws2, r, ["所属主体", "证书大类", "资质/许可名称", "级别/类别", "发证/发布机关", "颁证/发布日期", "有效期至", "剩余天数", "原始状态", "动态预警结论"], cert_rows, [24, 15, 30, 22, 26, 14, 14, 14, 16, 18], wrap_cols={1, 3, 4, 5}, center_cols={2, 6, 7, 8, 10}, status_col=10)
    ws2.freeze_panes = "A5"

    # Sheet 3: 企业资质与高新领域矩阵
    ws3 = wb.create_sheet("企业资质与高新领域矩阵")
    r = _banner(ws3, 7, f"{model['subject_name']} · 企业资质、高新技术领域及获证年度趋势", "按公开数据原样分主体呈现。")
    ws3.cell(r, 1, "一、企业资质明细").font = _SEC_FONT
    r += 1
    ent_rows = [[x.get("所属主体") or "母公司本级", x.get("资质类型"), x.get("资质类别聚类"), x.get("资质级别"), x.get("发布单位"), x.get("发布日期"), x.get("获证年度")] for x in (model.get("enterprise_records") or [])]
    r = _table(ws3, r, ["所属主体", "资质类型", "类别聚类", "资质级别", "发布单位", "发布日期", "获证年度"], ent_rows, [24, 28, 22, 14, 28, 14, 12], wrap_cols={1, 2, 5}, center_cols={4, 6, 7})
    ws3.cell(r, 1, "二、高新技术领域覆盖频次").font = _SEC_FONT
    r += 1
    hi_rows = [[x.get("高新技术领域"), x.get("覆盖次数")] for x in (model.get("hitech_industry") or [])]
    _table(ws3, r, ["高新技术领域", "覆盖次数"], hi_rows, [32, 18], center_cols={2})
    ws3.freeze_panes = "A5"

    # Sheet 4: 行政许可与扩展/高新荣誉（关闭 --basic-only 时彻底隐藏排污许可证口径）
    ws4 = wb.create_sheet("行政许可与排污许可证" if ext_on else "行政许可与高新荣誉")
    sub4 = "涵盖排污许可、行政许可、高新认定与荣誉资质明细，按所属主体独立标注。" if ext_on else "汇总行政许可、高新技术企业认定与荣誉资质明细，按所属主体独立标注。"
    r = _banner(ws4, 7, f"{model['subject_name']} · 行政许可、高新认定" + ("及排污许可证明细" if ext_on else "与荣誉明细"), sub4)
    ws4.cell(r, 1, "一、行政许可记录").font = _SEC_FONT
    r += 1
    lic_rows = [[x.get("所属主体") or "母公司本级", x.get("许可事项"), x.get("决定文书号"), x.get("许可机关"), x.get("当前状态"), x.get("有效期自"), x.get("有效期至")] for x in (model.get("license_records") or [])]
    r = _table(ws4, r, ["所属主体", "许可事项", "决定文书号", "许可机关", "当前状态", "有效期自", "有效期至"], lic_rows, [24, 30, 22, 24, 14, 14, 14], wrap_cols={1, 2, 4}, center_cols={5, 6, 7}, prune_empty=True)
    ws4.cell(r, 1, "二、排污许可证与高新/荣誉明细" if ext_on else "二、高新认定与荣誉资质明细").font = _SEC_FONT
    r += 1
    extra_rows: List[List[Any]] = []
    if ext_on:
        for x in (model.get("pollution_records") or []):
            extra_rows.append([x.get("所属主体") or "母公司本级", "排污许可证", x.get("certName") or x.get("qualificationType") or "排污许可证", x.get("certNo") or x.get("certificateNo") or "-", x.get("agency") or x.get("authority") or "-", x.get("beginDate") or x.get("publishDate") or "-", x.get("endDate") or "-"])
    for x in (model.get("hitech_records") or []):
        extra_rows.append([x.get("所属主体") or "母公司本级", "高新认定", x.get("资质类别"), x.get("证书编号"), x.get("发证机构"), x.get("颁证日期"), x.get("截止日期")])
    for x in (model.get("honor_records") or []):
        extra_rows.append([
            x.get("所属主体") or "母公司本级",
            "荣誉资质",
            x.get("资质类型") or next((v for k, v in x.items() if k != "所属主体"), "-"),
            x.get("资质级别") or x.get("级别") or "-",
            x.get("认定机关") or x.get("发布单位") or "-",
            x.get("发布日期") or x.get("获证年份") or "-",
            x.get("有效期") or "-",
        ])
    _table(ws4, r, ["所属主体", "类别", "证书名称", "证书编号/级别", "发证机构", "生效/发布日", "截止日期"], extra_rows, [24, 14, 28, 22, 26, 14, 14], wrap_cols={1, 3, 5}, center_cols={2, 6, 7}, prune_empty=True)
    ws4.freeze_panes = "A5"

    # Sheet 5: 资质到期穿透与多维核验（关闭 --no-deep-probe 时隐藏关联核验表）
    findings = [f for f in (forensics.get("findings") or []) if isinstance(f, Mapping)]
    cross_rows = [c for c in (forensics.get("cross_verifications") or []) if isinstance(c, Mapping)] if deep_on else []
    if findings or cross_rows:
        ws5 = wb.create_sheet("资质穿透与合规核验" if deep_on else "资质到期深度研判")
        r5 = _banner(ws5, 5, f"{model['subject_name']} · 资质续办风险与合规穿透", "基于清洗后证照台账评估到期悬崖与获证活跃度" + ("，并联动招投标与处罚穿透" if deep_on else ""))
        ws5.cell(r5, 1, "核心续办与合规研判信号").font = _SEC_FONT
        r5 = _table(
            ws5, r5 + 1,
            ["层级", "研判主题", "关注级别", "客观事实依据", "合规核查建议"],
            [[f.get("layer"), f.get("title"), f.get("risk_level"), f.get("evidence"), f.get("action")] for f in findings],
            [16, 26, 12, 46, 44],
            wrap_cols={2, 4, 5}, center_cols={1, 3},
        )
        if deep_on and cross_rows:
            ws5.cell(r5, 1, "招投标门槛与处罚吊销交叉核验").font = _SEC_FONT
            _table(
                ws5, r5 + 1,
                ["核验维度", "数据来源", "核查结果", "关注级别"],
                [[c.get("核验维度"), c.get("来源MCP"), c.get("核查结果"), c.get("关注级别")] for c in cross_rows],
                [28, 28, 52, 14],
                wrap_cols={1, 3}, center_cols={4},
            )
        ws5.freeze_panes = "A5"

    out = pathlib.Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out
