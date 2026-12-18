#!/usr/bin/env python3
"""V3 Step 3 — Mode-Specific Deliverable Quality Gate for `qualification-skill`.

Enforces the exact V3 deliverable matrix across all 3 modes (ZERO .html / .md / .pdf / .pptx anywhere):
  - `compare`    : Word (.docx) + data.json (ZERO .html / .xlsx / .md / .pdf / .pptx)
  - `compliance` : Word (.docx) + data.json (ZERO .html / .xlsx / .md / .pdf / .pptx)
  - `standard`   : Word (.docx) + Excel (.xlsx) + data.json (ZERO .html / .md / .pdf / .pptx)
"""
from __future__ import annotations

import argparse
import json
import pathlib
import re
import sys
from typing import Any, Dict, List

from report_layout_flow import has_ordered_insight_copy

DELIVERABLE_MATRIX: Dict[str, Dict[str, bool]] = {
    "compare": {"emit_html": False, "emit_docx": True, "emit_xlsx": False, "emit_md": False, "emit_pdf": False},
    "compliance": {"emit_html": False, "emit_docx": True, "emit_xlsx": False, "emit_md": False, "emit_pdf": False},
    "standard": {"emit_html": False, "emit_docx": True, "emit_xlsx": True, "emit_md": False, "emit_pdf": False},
}

_VISIBLE_MCP_RE = re.compile(r"(?:\bMCP\b|[a-z]+(?:-[a-z]+)*-mcp-server)", re.I)

_VISIBLE_SKILL_META_RE = re.compile(
    r"(?:智能模式识别|当前自动启用|自动路由依据|识别依据：自动识别"
    r"|\b[a-z]+(?:-[a-z]+)+-skill\b|本\s*Skill|专项\s*Skill"
    r"|--max-pages|--deep-probe|--sweep-top|china-geo\.json|无外链\s*CDN|回归审查工具)",
    re.I,
)

_VISIBLE_TIER_LEAK_RE = re.compile(
    r"(?:(?:穿透|核验|核查|投资|股东|关联|风控|传导|取证)\s*[（(]L[1-4][)）]"
    r"|(?<![A-Za-z0-9/-])L[34](?![店层楼号铺室区座馆期门])(?=[\u4e00-\u9fff]{2}))"
)

_RAW_MD_BOLD_RE = re.compile(r"\*\*[^*\n]{1,60}\*\*")
_RETIRED_DOCX_REF_ALWAYS_RE = re.compile(
    r"(?:IM\s*速报|Markdown\s*速报|速报\s*MD|独立\s*PDF|A4\s*PDF|及\s*PDF|决策看板|对标看板|审计看板|交互看板|HTML\s*看板|\b\.html\b|\b\.md\b|\b\.pdf\b)",
    re.I,
)
_RETIRED_DOCX_REF_NO_XLSX_RE = re.compile(r"(?:\b\.xlsx\b|Excel\s*台账)", re.I)

_INSIGHT_ITEM_RE = re.compile(r"^0?\d\s*[｜|]")

FORBIDDEN_PHRASES = (
    "MCP 回数质检与清洗",
    "回数质检与清洗",
    "MCP回数质检与清洗",
    "不能据此推断总体",
    "明细含未完整采集的来源",
    "数据草稿（待AI语义审校）",
    "严禁将样本金额",
    "V2 旗舰",
    "旗舰出版级",
    "出版级",
    "作战驾驶舱",
    "按需模块直隐",
    "未选即直隐",
    "零空壳",
    "严禁甩锅",
    "草稿黄条",
    "宿主 AI",
    "跨源核验",
    "跨源穿透",
    "上游开放标记",
    "-公开数据源",
    "AI 潜在机会",
    "AI 机会排雷",
    "多因子智能研判",
    "客户心智占位",
    "商业落地抓手",
)

FORBIDDEN_LEGACY_FILES = ("report.html", "report.md")


def _find_matches(rx: re.Pattern[str], text: str) -> List[str]:
    if not text:
        return []
    hits: List[str] = []
    for m in rx.finditer(text):
        s = max(0, m.start() - 10)
        e = min(len(text), m.end() + 12)
        frag = " ".join(text[s:e].split())
        if frag not in hits:
            hits.append(frag)
        if len(hits) >= 4:
            break
    return hits


def _find_visible_mcp_leaks(text: str) -> List[str]:
    if not text or "mcp" not in text.lower():
        return []
    return _find_matches(_VISIBLE_MCP_RE, text)


def _find_visible_skill_meta_leaks(text: str) -> List[str]:
    return _find_matches(_VISIBLE_SKILL_META_RE, text)


def _find_visible_tier_leaks(text: str) -> List[str]:
    return _find_matches(_VISIBLE_TIER_LEAK_RE, text)


def _resolve_mode_from_data(data: Dict[str, Any]) -> str:
    ds = data.get("data_source") or {}
    core = data.get("core_analysis") or {}
    raw = str(ds.get("scenario_mode") or core.get("scenario_mode") or "").strip().lower()
    if raw in DELIVERABLE_MATRIX:
        return raw
    if core.get("bidder_compare"):
        return "compare"
    if core.get("compliance_audit"):
        return "compliance"
    return "standard"


def _check_docx_caliber_attention(doc: Any) -> bool:
    found_attn = False
    for tb in doc.tables:
        for row in tb.rows:
            if len(row.cells) >= 2:
                k = (row.cells[0].text or "").strip()
                v = (row.cells[1].text or "").strip()
                if "需要注意的点" in k:
                    found_attn = True
                    if not v or v in ("-", "—", "无", "暂无"):
                        return True
    return not found_attn


def _check_cross_file_consistency(
    data: Dict[str, Any],
    *,
    docx_text: str,
    errors: List[str],
    checks: Dict[str, Any],
) -> None:
    ds = data.get("data_source") or {}
    is_dry = bool(ds.get("dry_run"))
    if not is_dry and docx_text and "样例演练" in docx_text:
        errors.append("Word 专报残留演练占位文本（样例演练），与实采 data.json 不一致")

    metrics = [m for m in (data.get("metrics") or []) if isinstance(m, dict)]
    checked = 0
    mismatches: List[str] = []
    if docx_text and metrics:
        docx_compact = docx_text.replace(",", "")
        for m in metrics:
            lbl = str(m.get("label") or "").strip()
            val = str(m.get("value") or "").strip()
            if not lbl or not val or val in ("-", "0", "0 条", "0 家", "0 项"):
                continue
            checked += 1
            val_compact = val.replace(",", "")
            if val not in docx_text and val_compact not in docx_compact:
                mismatches.append(f"{lbl}={val}")
            if checked >= 3:
                break
    checks["cross_file_metrics_checked"] = checked
    if mismatches and checked > 0 and len(mismatches) == checked:
        errors.append(f"Word 专报与 data.json 核心指标不一致（疑似未重新生成）：{'、'.join(mismatches)}")


def verify_directory(out_dir: pathlib.Path, *, require_ai_insights: bool = False) -> Dict[str, Any]:
    out_dir = out_dir.expanduser().resolve()
    errors: List[str] = []
    warnings: List[str] = []
    checks: Dict[str, Any] = {}

    for leg in FORBIDDEN_LEGACY_FILES:
        if (out_dir / leg).is_file():
            errors.append(f"存在已废除的历史模板文件：{leg}")

    # 1. Always retired across ALL modes in qualification-skill: .html, .md, .pdf, .pptx
    retired_found: List[str] = []
    for pat, desc in (
        ("*.html", "HTML 看板/报告"),
        ("*.md", "Markdown 速报/报告"),
        ("*.pdf", "独立 PDF"),
        ("*.pptx", "PPTX 演示文稿"),
    ):
        for stale in sorted(out_dir.glob(pat)):
            if stale.is_file():
                retired_found.append(stale.name)
                errors.append(f"存在 V3 已退役交付物文件（{desc}）：{stale.name}")

    data_json = out_dir / "data.json"
    xlsx_files = sorted(p for p in out_dir.glob("*.xlsx") if p.is_file() and not p.name.startswith("~$"))
    docx_files = sorted(p for p in out_dir.glob("*.docx") if p.is_file() and not p.name.startswith("~$"))

    data: Dict[str, Any] = {}
    scenario_mode = "standard"
    if not data_json.is_file():
        errors.append("缺少 V3 必需交付物：data.json")
    else:
        try:
            data = json.loads(data_json.read_text(encoding="utf-8"))
        except Exception as exc:
            errors.append(f"data.json 解析失败：{exc}")

    if data:
        ds = data.get("data_source") or {}
        scenario_mode = _resolve_mode_from_data(data)
        checks["schema_version"] = data.get("schema_version") or "v3"
        checks["scenario_mode"] = scenario_mode
        checks["ai_insights_applied"] = bool(ds.get("ai_insights_applied"))
        if require_ai_insights and not checks["ai_insights_applied"]:
            errors.append("未检测到宿主 AI 深度研判注入（ai_insights_applied=false）")

    spec = DELIVERABLE_MATRIX.get(scenario_mode, DELIVERABLE_MATRIX["standard"])
    checks["expected_emit_html"] = False
    checks["expected_emit_docx"] = spec["emit_docx"]
    checks["expected_emit_xlsx"] = spec["emit_xlsx"]

    # 2. Enforce exact mode-specific presence AND absence
    if spec["emit_docx"]:
        if not docx_files:
            errors.append("缺少 V3 必需交付物：Word 专报（.docx）")
        elif len(docx_files) > 1:
            errors.append(f"输出目录存在多个 .docx 文件（应仅保留 1 份）：{[p.name for p in docx_files]}")

    if spec["emit_xlsx"]:
        if not xlsx_files:
            errors.append(f"场景 {scenario_mode} 缺少必需交付物：Excel 台账（.xlsx）")
        elif len(xlsx_files) > 1:
            errors.append(f"场景 {scenario_mode} 输出目录存在多个 .xlsx 文件：{[p.name for p in xlsx_files]}")
    else:
        for stale_x in xlsx_files:
            retired_found.append(stale_x.name)
            errors.append(f"场景 {scenario_mode} 已退役 Excel 台账，严禁输出：{stale_x.name}")

    checks["retired_files_count"] = len(retired_found)

    # Validate data.json deliverables list matches emitted files strictly
    if data:
        allowed_kinds = {"data_json", "docx"}
        if spec["emit_xlsx"]:
            allowed_kinds.add("xlsx")
        bad_delivs = []
        for item in (data.get("deliverables") or []):
            if not isinstance(item, dict):
                continue
            k = str(item.get("kind") or "").lower()
            p_str = str(item.get("path") or "").lower()
            if (
                k not in allowed_kinds
                or p_str.endswith((".html", ".md", ".pdf", ".pptx"))
                or (not spec["emit_xlsx"] and p_str.endswith(".xlsx"))
            ):
                bad_delivs.append(f"{k}:{pathlib.Path(p_str).name}")
        if bad_delivs:
            errors.append(f"data.json deliverables 仍包含当前模式已退役交付物记录：{'、'.join(bad_delivs)}")

    xlsx_file = xlsx_files[0] if (spec["emit_xlsx"] and xlsx_files) else None
    docx_file = docx_files[0] if docx_files else None

    files_found = {
        "data_json": str(data_json) if data_json.is_file() else None,
        "docx": str(docx_file) if docx_file else None,
        "xlsx": str(xlsx_file) if xlsx_file else None,
    }

    # 3. Validate Excel (.xlsx) when emitted (standard mode)
    if xlsx_file and xlsx_file.is_file():
        try:
            import openpyxl
            wb = openpyxl.load_workbook(xlsx_file)
            checks["excel_sheets"] = len(wb.sheetnames)
            checks["excel_sheetnames"] = list(wb.sheetnames)
            if len(wb.sheetnames) < 2:
                errors.append("Excel 工作表数量过少")
            x_parts = list(wb.sheetnames)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    if len(row) >= 2 and str(row[0] or "").strip() == "需要注意的点":
                        if str(row[1] or "").strip() in ("", "-", "—", "暂无", "无"):
                            errors.append(f"Excel 工作表「{ws.title}」存在空的「需要注意的点」")
                    for cell in row:
                        if isinstance(cell, str):
                            x_parts.append(cell)
            x_joined = "\n".join(x_parts)
            mcp_leaks = _find_visible_mcp_leaks(x_joined)
            if mcp_leaks:
                errors.append(f"Excel 台账残留底层术语 MCP：{'；'.join(mcp_leaks)}")
            meta_leaks = _find_visible_skill_meta_leaks(x_joined)
            if meta_leaks:
                errors.append(f"Excel 台账残留 Skill 自述/工程元描述：{'；'.join(meta_leaks)}")
            tier_leaks = _find_visible_tier_leaks(x_joined)
            if tier_leaks:
                errors.append(f"Excel 台账残留内部层级标签：{'；'.join(tier_leaks)}")
            for bad in FORBIDDEN_PHRASES:
                if bad in x_joined:
                    errors.append(f"Excel 台账残留禁用文案：{bad}")
        except Exception as exc:
            errors.append(f"Excel 打开校验失败：{exc}")

    # 4. Validate Word (.docx) across ALL modes
    docx_joined = ""
    if docx_file and docx_file.is_file():
        try:
            import docx as _dx
            d = _dx.Document(str(docx_file))
            checks["docx_paragraphs"] = len(d.paragraphs)
            checks["docx_tables"] = len(d.tables)
            checks["docx_images"] = len(d.inline_shapes)
            checks["docx_bytes"] = docx_file.stat().st_size

            if len(d.tables) < 4:
                errors.append(f"Word 专报表格数过少（{len(d.tables)} < 4）")
            if len(d.inline_shapes) < 2:
                errors.append(f"Word 专报嵌入可视化图表图片不足（docx_images={len(d.inline_shapes)} < 2）")

            para_texts = [p.text.strip() for p in d.paragraphs if p.text and p.text.strip()]
            d_parts: List[str] = list(para_texts)
            for tb in d.tables:
                for row in tb.rows:
                    for c in row.cells:
                        if c.text and c.text.strip():
                            d_parts.append(c.text.strip())
            docx_joined = "\n".join(d_parts)

            # Data insights checks
            insight_paras = [t for t in para_texts if _INSIGHT_ITEM_RE.match(t)]
            for tbl in d.tables:
                for row in tbl.rows:
                    for cell in row.cells:
                        cps = [pp.text.strip() for pp in cell.paragraphs if pp.text and pp.text.strip()]
                        if cps and _INSIGHT_ITEM_RE.match(cps[0]):
                            insight_paras.append(" ".join(cps))
            has_di_heading = any(t.startswith("数据洞察") for t in para_texts)
            good_logic = 0
            for t in insight_paras:
                if has_ordered_insight_copy(t, data):
                    good_logic += 1
            checks["data_insights_docx_count"] = len(insight_paras)
            from data_insights_engine import INSIGHTS_INSUFFICIENT_NOTICE

            has_sparse_notice = INSIGHTS_INSUFFICIENT_NOTICE in para_texts
            valid_items = bool(insight_paras) and good_logic == len(insight_paras)
            checks["data_insights_docx_ok"] = has_di_heading and (valid_items or (not insight_paras and has_sparse_notice))
            if not has_di_heading:
                errors.append("Word 专报缺少「数据洞察」板块")
            if not insight_paras and not has_sparse_notice:
                errors.append("Word 专报「数据洞察」缺少条目或证据不足说明")
            elif insight_paras and not valid_items:
                errors.append(f"Word 专报「数据洞察」按顺序展示事实和判断的条数不足（{good_logic}/{len(insight_paras)}）")

            # Clean bottom appendix checks
            for req in ("口径与边界", "数据范围", "参考依据", "需要注意的点", "术语注释"):
                if req not in docx_joined:
                    errors.append(f"Word 专报缺少必需板块或口径项：{req}")
            if "数据问题发现以及处理方式" in docx_joined:
                errors.append("Word 专报残留已移出附录的「数据问题发现以及处理方式」")
            empty_attn = _check_docx_caliber_attention(d)
            checks["docx_empty_attention"] = 1 if empty_attn else 0
            if empty_attn:
                errors.append("Word 专报「需要注意的点」为空或占位文本")

            md_bold_hits = _find_matches(_RAW_MD_BOLD_RE, docx_joined)
            if md_bold_hits:
                errors.append(f"Word 专报残留原始 Markdown 加粗标记 **：{'；'.join(md_bold_hits)}")
            retired_ref_hits = _find_matches(_RETIRED_DOCX_REF_ALWAYS_RE, docx_joined)
            if not spec["emit_xlsx"]:
                retired_ref_hits.extend(_find_matches(_RETIRED_DOCX_REF_NO_XLSX_RE, docx_joined))
            if retired_ref_hits:
                errors.append(f"Word 专报残留已退役交付物引用：{'；'.join(retired_ref_hits[:4])}")

            mcp_leaks = _find_visible_mcp_leaks(docx_joined)
            if mcp_leaks:
                errors.append(f"Word 文档残留底层术语 MCP：{'；'.join(mcp_leaks)}")
            meta_leaks = _find_visible_skill_meta_leaks(docx_joined)
            if meta_leaks:
                errors.append(f"Word 文档残留 Skill 自述/工程元描述：{'；'.join(meta_leaks)}")
            tier_leaks = _find_visible_tier_leaks(docx_joined)
            if tier_leaks:
                errors.append(f"Word 文档残留内部层级标签：{'；'.join(tier_leaks)}")
            for bad in FORBIDDEN_PHRASES:
                if bad in docx_joined:
                    errors.append(f"Word 文档残留禁用文案：{bad}")
        except Exception as exc:
            errors.append(f"Word DOCX 校验失败：{exc}")

    if data and docx_joined:
        _check_cross_file_consistency(
            data,
            docx_text=docx_joined,
            errors=errors,
            checks=checks,
        )

    # Universal V3 30-point Word (.docx) + HTML JS hard-gate (cover, font, insights, appendices, zero leaks)
    _vg_scripts_dir = str(pathlib.Path(__file__).resolve().parent)
    if _vg_scripts_dir not in sys.path:
        sys.path.insert(0, _vg_scripts_dir)
    from report_layout_flow import enforce_v3_directory_quality
    enforce_v3_directory_quality(out_dir, checks, errors, files_map=files_found)

    return {
        "ok": len(errors) == 0,
        "dir": str(out_dir),
        "files": files_found,
        "checks": checks,
        "errors": errors,
        "warnings": warnings,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("bundle_dir", nargs="?", help="V3 deliverable output directory (positional)")
    parser.add_argument("--dir", dest="dir_flag", help="V3 deliverable output directory")
    parser.add_argument("--require-ai-insights", action="store_true")
    args = parser.parse_args()
    target_dir = args.dir_flag or args.bundle_dir
    if not target_dir:
        parser.error("请提供交付物目录路径（位置参数 <bundle_dir> 或 --dir <bundle_dir>）")
    res = verify_directory(pathlib.Path(target_dir), require_ai_insights=args.require_ai_insights)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if not res["ok"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
