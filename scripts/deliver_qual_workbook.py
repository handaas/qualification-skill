#!/usr/bin/env python3
"""Generate Multi-Sheet Enterprise Qualification & Expiry Alert Excel Workbook (.xlsx)."""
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
_SKY_FILL = PatternFill("solid", fgColor="FFE0F2FE")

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
    ws.row_dimensions[2].height = 28
    return 4


def _prune_sparse_cols(
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths: Sequence[float],
    wrap_cols: set[int] | None = None,
    center_cols: set[int] | None = None,
    threshold: float = 0.70,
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
        c = ws.cell(start_row + 1, 1, "本次查询未取得该项资质记录。")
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
                elif "临期" in txt or "预警" in txt:
                    cell.fill = _AMBER_FILL
                    cell.font = _BOLD_FONT
                elif txt == "长期有效":
                    cell.fill = _SKY_FILL
                    cell.font = _BOLD_FONT
                elif "有效" in txt or "IF(" in txt:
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


def _renewal_copy(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    for old, new in (
        ("已开启核心运营子公司资质补充采集；核心运营主体：", "同时查询了以下运营主体的证照："),
        ("补充归集", "另查到"),
        ("母公司本级归集", "母公司本级查到"),
        ("补采", "查到"),
        ("检出未续期过期", "已过期且未见续证"),
        ("核查检出排污许可证", "查到排污许可证"),
        ("排污许可证归集", "查到排污许可证"),
        ("台账已按「所属主体」独立分列母公司与核心运营主体证照；参与招投标或合规准入时须以实际签约/投标主体持证为准。", "按实际签约或投标主体核对证照。"),
        ("逐条排查近12个月处罚事由（尤其环保/施工安全/特种许可类）是否触及", "逐条核对近12个月的处罚事由，确认是否涉及"),
    ):
        value = value.replace(old, new)
    return value


def build_qual_workbook(payload: Mapping[str, Any], output_path: str | pathlib.Path) -> pathlib.Path:
    """Write Enterprise Qualification Certificate, Five-Tier Expiry Alert & Forensics Workbook (.xlsx)."""
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    enabled = ds.get("enabled_modules") if isinstance(ds.get("enabled_modules"), Mapping) else {}
    ext_on = bool(enabled.get("extended_enabled", True))
    deep_on = bool(enabled.get("deep_probe_enabled", False))
    hygiene = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}
    forensics = core.get("qual_forensics") if isinstance(core.get("qual_forensics"), Mapping) else {}
    dual = payload.get("risk_dual_track") if isinstance(payload.get("risk_dual_track"), Mapping) else {}
    model = core.get("qual_expiry") or build_qual_expiry_model(
        payload, dry_run=bool(ds.get("dry_run"))
    )
    wb = openpyxl.Workbook()

    certs = [c for c in (model.get("unified_certs") or []) if ext_on or c.get("kind") != "排污许可证"]
    sheet2_name = "证照有效期明细"
    c_start = 5
    c_end = max(c_start, c_start + len(certs) - 1)
    ht_chk = model.get("hitech_renewal_check") if isinstance(model.get("hitech_renewal_check"), Mapping) else {}

    # Sheet 1: 资质与到期概况
    ws1 = wb.active
    ws1.title = "资质与到期概况"
    raw_hyg = (
        str(hygiene.get("summary_text") or "")
        .replace("数据清洗", "证照整理")
        .replace("清洗后有效", "整理后保留")
        .replace("归一长期有效占位日", "按长期有效列示的日期")
    )
    hyg_txt = f" | 记录核对：{raw_hyg}" if raw_hyg else ""
    compliance_note = (
        str(model["compliance_note"])
        .replace("本台账按五档效期口径（已过期 / 90天内临期 / 180天内预警 / 有效在期 / 长期有效）与「未披露到期日（待原件核验）」分层整理；", "")
        .replace("9999-12-31/2099-12-31 等行政许可远期占位符已自动归一为「长期有效」；", "")
        .replace("公开资质记录用于投标准入初筛与合规预警，正式投标或申报前请核对原件及发证部门最新公示。", "正式投标或申报前，请核对证照原件及发证部门最新公示。")
        .replace("历史换证已被新证覆盖的旧批记录已单独标注，避免与实质断档混淆；", "已换发新证的记录单独标注。")
        .replace("已按「所属主体」分列", "分别列示")
        .replace("各主体持证独立核算", "按实际持证主体计数")
    )
    r = _banner(ws1, 4, f"{model['subject_name']} · 企业资质及证照有效期", f"{compliance_note}{hyg_txt}")
    ws1.cell(r, 1, "一、证照有效期统计").font = _SEC_FONT
    r += 1
    alert_summary = [
        ["证照记录数", f"=COUNTA('{sheet2_name}'!C{c_start}:C{c_end})" if certs else 0, "有效（剩余超过180天）", f"=COUNTIF('{sheet2_name}'!J{c_start}:J{c_end},\"有效在期\")" if certs else 0],
        ["90天内到期", f"=COUNTIF('{sheet2_name}'!J{c_start}:J{c_end},\"90天内临期\")" if certs else 0, "91至180天内到期", f"=COUNTIF('{sheet2_name}'!J{c_start}:J{c_end},\"180天内预警\")" if certs else 0],
        ["已过期", f"=COUNTIF('{sheet2_name}'!J{c_start}:J{c_end},\"已过期\")" if certs else 0, "长期有效", f"=COUNTIF('{sheet2_name}'!J{c_start}:J{c_end},\"长期有效\")" if certs else 0],
        ["到期日未披露", f"=COUNTIF('{sheet2_name}'!J{c_start}:J{c_end},\"未披露到期日\")" if certs else 0, "查询日期", model.get("as_of")],
    ]
    r = _table(ws1, r, ["项目", "数量", "项目", "数量或日期"], alert_summary, [26, 28, 26, 28], center_cols={2, 4})

    sec_idx = 2
    if ht_chk.get("has_hitech"):
        ws1.cell(r, 1, "二、高新技术企业续期核查").font = _SEC_FONT
        sec_idx = 3
        r += 1
        ht_ov = [
            ["核查结论", ht_chk.get("status"), "最新证书编号", ht_chk.get("latest_cert_id")],
            ["颁证/截止日期", f"{ht_chk.get('latest_publish_date', '-')} 至 {ht_chk.get('latest_expire_date', '-')}", "荣誉记录到期日", ht_chk.get("honor_latest_expire", "-")],
            ["核查说明", ht_chk.get("summary"), "续期建议", ht_chk.get("action")],
        ]
        r = _table(ws1, r, ["核查项", "核查结果", "核查项", "核查结果"], ht_ov, [20, 42, 20, 42], wrap_cols={2, 4})

    sub_agg = model.get("subsidiary_aggregation") if isinstance(model.get("subsidiary_aggregation"), Mapping) else {}
    if sub_agg.get("triggered"):
        cn_no = ["一", "二", "三", "四", "五"][min(sec_idx - 1, 4)]
        ws1.cell(r, 1, f"{cn_no}、母公司及核心运营主体持证情况").font = _SEC_FONT
        sec_idx += 1
        r += 1
        sub_ov = [
            ["母公司本级", sub_agg.get("parent_entity") or model["subject_name"], f"{sub_agg.get('parent_cert_count', 0)} 项", "母公司持证记录"]
        ] + [
            [
                "核心运营主体",
                str(x.get("entity") or "-"),
                f"{x.get('fetched_total', 0)} 项（企业资质 {x.get('enterprise_count', 0)} / 许可 {x.get('license_count', 0)} / 高新 {x.get('hitech_count', 0)} / 荣誉 {x.get('honor_count', 0)} / 排污 {x.get('pollution_count', 0)}；概况总量 {x.get('profile_cert_count', '-')}）",
                str(x.get("relation") or "投标资格以实际投标主体持证为准"),
            ]
            for x in (sub_agg.get("subsidiaries") or [])
            if isinstance(x, Mapping)
        ]
        r = _table(ws1, r, ["主体类别", "主体全称", "证照数量及分类", "口径说明"], sub_ov, [16, 30, 40, 32], wrap_cols={2, 3, 4}, center_cols={1})

    cn_no = ["一", "二", "三", "四", "五"][min(sec_idx - 1, 4)]
    ws1.cell(r, 1, f"{cn_no}、公开资质证书概况").font = _SEC_FONT
    r += 1
    prof_rows = [[k, v] for k, v in (model.get("cert_profile") or {}).items()]
    _table(ws1, r, ["概况字段", "内容"], prof_rows, [26, 62], wrap_cols={2})
    ws1.freeze_panes = "A5"

    # Sheet 2: 证照有效期明细
    ws2 = wb.create_sheet(sheet2_name)
    r = _banner(ws2, 11, f"{model['subject_name']} · 证照有效期及续办事项", "按持证主体列示。9999-12-31 和 2099-12-31 按长期有效列示。剩余天数和到期状态按当天日期计算。")
    cert_rows: List[List[Any]] = []
    for idx, c in enumerate(certs):
        rr = c_start + idx
        exp_val: Any = "-"
        if c.get("expire_date") == "长期有效":
            exp_val = "长期有效"
        elif c.get("expire_date_obj"):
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
            f'=IF(G{rr}="长期有效","长期",IF(ISNUMBER(G{rr}),G{rr}-TODAY(),"未披露"))',
            c.get("raw_status"),
            f'=IF(G{rr}="长期有效","长期有效",IF(ISNUMBER(H{rr}),IF(H{rr}<0,"已过期",IF(H{rr}<=90,"90天内临期",IF(H{rr}<=180,"180天内预警","有效在期"))),IF(OR(ISNUMBER(SEARCH("过期",I{rr})),ISNUMBER(SEARCH("失效",I{rr}))),"已过期","未披露到期日")))',
            c.get("renewal_note") or "-",
        ])
    _table(
        ws2, r,
        ["所属主体", "证书大类", "资质/许可名称", "级别/类别", "发证/发布机关", "颁证/发布日期", "有效期至", "剩余天数", "公示状态", "到期状态", "续证说明"],
        cert_rows,
        [22, 14, 30, 22, 24, 14, 14, 12, 14, 16, 30],
        wrap_cols={1, 3, 4, 5, 11}, center_cols={2, 6, 7, 8, 10}, status_col=10,
    )
    ws2.freeze_panes = "A5"

    # Sheet 3: 企业资质与高新技术领域
    ws3 = wb.create_sheet("企业资质与高新技术领域")
    r = _banner(ws3, 7, f"{model['subject_name']} · 企业资质及高新技术领域", "公开资质记录按所属主体列示，重复记录仅保留一条。")
    ws3.cell(r, 1, "一、企业资质明细").font = _SEC_FONT
    r += 1
    ent_rows = [[x.get("所属主体") or "母公司本级", x.get("资质类型"), x.get("资质类别聚类"), x.get("资质级别"), x.get("发布单位"), x.get("发布日期"), x.get("获证年度")] for x in (model.get("enterprise_records") or [])]
    r = _table(ws3, r, ["所属主体", "资质类型", "资质类别", "资质级别", "发布单位", "发布日期", "获证年度"], ent_rows, [24, 28, 22, 14, 28, 14, 12], wrap_cols={1, 2, 5}, center_cols={4, 6, 7})
    ws3.cell(r, 1, "二、各高新技术领域的记录数量").font = _SEC_FONT
    r += 1
    hi_rows = [[x.get("高新技术领域"), x.get("覆盖次数")] for x in (model.get("hitech_industry") or [])]
    _table(ws3, r, ["高新技术领域", "记录数"], hi_rows, [32, 18], center_cols={2})
    ws3.freeze_panes = "A5"

    # Sheet 4: 行政许可与排污许可证
    ws4 = wb.create_sheet("行政许可与排污许可证" if ext_on else "行政许可与高新荣誉")
    sub4 = "涵盖行政许可、排污许可、高新认定与荣誉资质明细，按持证主体列示。" if ext_on else "汇总行政许可、高新技术企业认定与荣誉资质明细，按持证主体列示。"
    r = _banner(ws4, 8, f"{model['subject_name']} · 行政许可、高新认定" + ("及排污许可证明细" if ext_on else "与荣誉明细"), sub4)
    ws4.cell(r, 1, "一、行政许可记录").font = _SEC_FONT
    r += 1
    lic_rows = [[x.get("所属主体") or "母公司本级", x.get("许可事项"), x.get("决定文书号"), x.get("许可机关"), x.get("当前状态"), x.get("有效期自"), x.get("有效期至")] for x in (model.get("license_records") or [])]
    r = _table(ws4, r, ["所属主体", "许可事项", "决定文书号", "许可机关", "当前状态", "有效期自", "有效期至"], lic_rows, [24, 30, 22, 24, 14, 14, 14], wrap_cols={1, 2, 4}, center_cols={5, 6, 7}, prune_empty=True)
    ws4.cell(r, 1, "二、排污许可证、高新认定与荣誉资质明细" if ext_on else "二、高新认定与荣誉资质明细").font = _SEC_FONT
    r += 1
    extra_rows: List[List[Any]] = []
    if ext_on:
        for x in (model.get("pollution_records") or []):
            extra_rows.append([
                x.get("所属主体") or "母公司本级",
                "排污许可证",
                x.get("证照名称") or x.get("certType") or x.get("certName") or "排污许可证",
                x.get("证书编号") or x.get("certId") or x.get("certNo") or "-",
                x.get("发证机关") or x.get("certAuthority") or x.get("authority") or x.get("agency") or "-",
                x.get("发证日期") or x.get("certPublishTime") or x.get("beginDate") or "-",
                x.get("截止日期") or x.get("certExpireTime") or x.get("endDate") or "-",
                x.get("证书状态") or x.get("certStatus") or x.get("status") or "-",
            ])
    for x in (model.get("hitech_records") or []):
        extra_rows.append([
            x.get("所属主体") or "母公司本级",
            "高新认定",
            x.get("资质类别"),
            x.get("证书编号"),
            x.get("发证机构"),
            x.get("颁证日期"),
            x.get("截止日期"),
            x.get("证书状态") or x.get("有效性") or "-",
        ])
    for x in (model.get("honor_records") or []):
        extra_rows.append([
            x.get("所属主体") or "母公司本级",
            "荣誉资质",
            x.get("资质类型") or next((v for k, v in x.items() if k != "所属主体"), "-"),
            x.get("资质级别") or x.get("级别") or "-",
            x.get("认定机关") or x.get("发布单位") or "-",
            x.get("生效日期") or x.get("发布日期") or "-",
            x.get("截止日期") or x.get("有效期") or "-",
            "-",
        ])
    _table(ws4, r, ["所属主体", "类别", "证书名称", "证书编号/级别", "发证机构", "生效/发布日", "截止日期", "状态"], extra_rows, [22, 13, 26, 22, 24, 14, 14, 14], wrap_cols={1, 3, 5}, center_cols={2, 6, 7, 8})
    ws4.freeze_panes = "A5"

    # Sheet 5: 证照续办与处罚记录
    findings = [f for f in (forensics.get("findings") or []) if isinstance(f, Mapping)]
    cross_rows = [c for c in (forensics.get("cross_verifications") or []) if isinstance(c, Mapping)] if deep_on else []
    raw_risk = core.get("raw_risk") if isinstance(core.get("raw_risk"), Mapping) else {}
    pen_records = [p for p in (raw_risk.get("penalty_records") or []) if isinstance(p, Mapping)] if deep_on else []
    if findings or cross_rows or pen_records or dual:
        ws5 = wb.create_sheet("证照续办与处罚记录" if deep_on else "证照到期与续办")
        r5 = _banner(ws5, 5, f"{model['subject_name']} · 证照续办与处罚记录", "列出证照有效期，以及近12个月和更早的处罚记录。")
        if findings:
            ws5.cell(r5, 1, "一、到期与续办事项").font = _SEC_FONT
            r5 = _table(
                ws5, r5 + 1,
                ["核查维度", "事项", "关注级别", "核查依据", "建议事项"],
                [[f.get("layer"), _renewal_copy(f.get("title")), f.get("risk_level"), _renewal_copy(f.get("evidence")), _renewal_copy(f.get("action"))] for f in findings],
                [16, 28, 12, 46, 44],
                wrap_cols={2, 4, 5}, center_cols={1, 3},
            )
        if deep_on and cross_rows:
            ws5.cell(r5, 1, "二、招投标资质及行政处罚核查").font = _SEC_FONT
            r5 = _table(
                ws5, r5 + 1,
                ["核验维度", "数据来源", "核查结果", "关注级别"],
                [[c.get("核验维度"), c.get("数据来源") or "公开合规数据", c.get("核查结果"), c.get("关注级别")] for c in cross_rows],
                [28, 26, 56, 14],
                wrap_cols={1, 3}, center_cols={4},
            )
        if deep_on and (pen_records or dual):
            ws5.cell(r5, 1, f"三、行政处罚与严重违法失信明细（日期分界：{dual.get('cutoff_date', '-')}）").font = _SEC_FONT
            cutoff = str(dual.get("cutoff_date") or "")
            p_rows = []
            for p in pen_records:
                d_str = str(p.get("punishDecisionDate") or "-")[:10]
                track = "当前/近12个月新增" if (cutoff and d_str >= cutoff) else "历史/12个月前"
                p_rows.append([
                    track,
                    d_str,
                    p.get("punishType") or "-",
                    p.get("punishAuthority") or "-",
                    f"{p.get('punishId') or '-'}：{str(p.get('punishContent') or '-')[:140]}",
                ])
            if not p_rows:
                p_rows = [["当前及历史均无记录", "-", "行政处罚 0 条、严重违法失信 0 条", "公开监管公示库", "已查询的处罚记录"]]
            _table(
                ws5, r5 + 1,
                ["记录时期", "处罚决定日", "违法类型/事由", "执法机关", "文书号与处罚摘要"],
                p_rows,
                [20, 14, 30, 28, 52],
                wrap_cols={3, 4, 5}, center_cols={1, 2},
            )
        ws5.freeze_panes = "A5"

    out = pathlib.Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out
