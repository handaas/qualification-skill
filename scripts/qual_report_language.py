"""Wording of compiled qualification reports, including reports from earlier data snapshots."""

from __future__ import annotations

import re
from typing import Any, Mapping

# Earlier report builders wrote these phrases into derived display fields.
_REPORT_PHRASES = {
    "高风险关注（存在当前存续或近12月实质红线风险）": "有当前存续或近12个月新增处罚，须核查是否影响相关许可和投标",
    "低风险清洁（当前及历史公开维度均未见异常或涉诉记录）": "已查询的近期和历史公开记录中未见行政处罚或严重违法失信",
    "低风险清洁（当前存续及历史公开维度均未检出行政处罚与严重违法失信记录）": "已查询的近期和历史公开记录中未见行政处罚或严重违法失信",
    "当前及历史公开记录均未检出行政处罚（0 条）与严重违法失信记录（0 条），监管处罚维度清洁。": "已查询的当前和历史公开记录中，行政处罚和严重违法失信均为0条。",
    "行政处罚与严重违法时效双轨核验": "近期及历史处罚与严重违法失信记录",
    "行政处罚与严重违法双轨核验": "行政处罚与严重违法失信记录",
    "高企复审红线": "高新技术企业复审要求",
    "五档效期悬崖、高企续期与处罚时效双轨研判": "证照有效期、高新技术企业认定续期及处罚记录",
    "到期悬崖预警": "证照到期及续证",
    "近12月处罚穿透": "近12个月处罚核查",
    "处罚清洁度领先": "处罚与证照参考分最高",
    "监管合规清洁度": "处罚与证照参考分",
    "监管处罚清洁度": "处罚与证照参考分",
    "清洁度约 ": "参考分约 ",
    "合规清洁度最高": "处罚与证照参考分最高",
    "监管处罚时效双轨分化": "各候选的近期与历史处罚记录",
    "横向清洁：各方近12个月无新增处罚": "各候选的公开记录中未见近12个月新增处罚",
    "横向低风险清洁：各对标主体当前及历史均未检出行政处罚与严重违法记录": "各候选已查询的公开记录中未见行政处罚和严重违法失信",
    "横向提示：存在 ": "各候选合计有 ",
    "近12个月新增监管处罚记录，需分主体重点核查": "近12个月新增处罚记录，须分企业核查处罚决定",
    "环保与处罚双轨": "排污许可与处罚记录",
    "强制性生产运营或环保合规证照的持证状态已核验落地，是制造型主体合法连续生产与供应链验厂准入的硬性前置条件，需同步盯紧证照有效期与基地覆盖范围": "核验证照有效期、适用范围与拟供货基地。投标或验厂应以项目要求及现场核验为准",
    "横向量化对比清晰勾勒出参评主体在核心规模与关键指标上的梯队分化，既明确了直接竞争交集，也为差异化突破与短板补齐提供了客观基准": "核对招标文件要求各候选提供的证照种类、持证主体及有效期",
    "，既明确了直接竞争交集，也为差异化突破与短板补齐提供了客观基准": "",
    "在核心规模与关键指标上的梯队分化": "在证照数量和类别上的差异",
    "行政处罚/严重违法双轨核查": "行政处罚和严重违法失信记录核查",
    "行政处罚/严重违法时效双轨数据": "行政处罚及严重违法失信记录",
    "行政处罚时效双轨": "行政处罚记录",
    "按时效双轨核查行政处罚与严重违法失信": "按日期核查行政处罚与严重违法失信",
    "处罚时效双轨边界": "处罚记录查询范围",
    "处罚双轨对比": "近期与历史处罚记录",
    "风险时效双轨": "近期与历史处罚记录",
    "执行同一口径横向资质准入对标": "按统一查询条件比较资质和处罚记录",
    "执行同口径多主体资质准入横向对标": "按统一查询条件比较资质和处罚记录",
    "证照效期预警与环保行政合规专项审计": "证照到期、排污许可及处罚记录核查",
    "合规准入良好（核心资质有效、近期无处罚红线）": "按项目要求核验投标资格",
    "阻断预警（存在在列严重违法失信记录）": "须核查准入限制（存在在列严重违法失信记录）",
    "独有高门槛证照拉开准入差距": "独有证照按招标文件要求核验",
    "联系买家前先核实采购品类、最近订单时间及是否具备同类产品的交付条件": "向持证企业查验最新证照、续证受理回执及证照适用范围",
    "当前纳管有效在期/长期有效证照": "已查到有效或长期有效证照",
    "实质待续期/已过期": "已过期未见续证",
    "实质未续期过期": "已过期未见续证",
    "在纳管 ": "本次核查的 ",
    "合并纳管证照 ": "合计查到证照 ",
    "临期重点：": "优先查验的证照包括 ",
    "当前纳管排污许可均处于有效状态": "本次查到的排污许可证均处于有效期内",
    "180天内预警 ": "91至180天内到期 ",
    "重点样例": "优先核查的证照",
    "严格区分近12个月新增处罚与12个月前历史记录，避免将历史陈案与当前在列风险混为一谈": "分别列出近12个月新增处罚和12个月以前的处罚记录",
    "按风险时效切分点 ": "以 ",
    " 严格区分近12个月新增监管处罚与历史记录": " 为日期分界，分别列出近12个月新增处罚和历史记录",
    "研发实力与税收优惠资格": "高新技术企业认定状态",
    "纳管证照明细合计": "证照记录数合计",
    "监管处罚维度清洁": "已查询的处罚记录",
    "断证预警": "证照到期及续证",
    "，前期旧证均已正常换证衔接": "",
    "，系高企证照库同步延迟所致": "，须向企业核对新证编号和有效期",
    "，表明核心研发与绿色制造体系仍保持活跃": "",
    "立即核查新一轮高新技术企业复审申报与公示进度，避免影响 15% 企业所得税优惠与政企投标加分": "核查重新认定申报和公示进度，并按企业适用的税收政策和招标文件确认有效期要求",
    "立即向企业核实 2026 年高新技术企业重新认定受理回执/公示名单，确认是否处于公示换证过渡期或存在税收优惠与投标资质断档风险": "向企业查验重新认定受理回执、公示名单或新证，并按适用税收政策和招标文件核对认定有效期要求",
}


def _phrase(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    value = re.sub(r"资质深度显著领先（相对综合分约 ([\d.]+)）", r"综合参考得分约 \1 分", value)
    value = re.sub(r"^纳管 (\d+) 项证照中", r"本次核查的 \1 项证照中", value)
    for original, revised in _REPORT_PHRASES.items():
        value = value.replace(original, revised)
    return value


def _wording(row: Mapping[str, Any], fields: tuple[str, ...]) -> dict[str, Any]:
    return {**row, **{key: _phrase(row[key]) for key in fields if key in row}}


def _rows(rows: Any, fields: tuple[str, ...]) -> list[Any]:
    return [_wording(row, fields) if isinstance(row, Mapping) else _phrase(row) for row in rows or []]


def present_qualification_report(payload: Mapping[str, Any]) -> dict[str, Any]:
    """Revise derived report prose, preserving raw source records, dates, scores and flags."""
    output = _wording(payload, ("abstract", "summary"))
    for name, fields in (
        ("executive_summary", ()),
        ("executive_highlights", ("tag", "title", "body")),
        ("metrics", ("label", "value", "hint")),
        ("insights", ("feature", "evidence", "interpretation")),
        ("synthesized_conclusions", ("layer", "headline", "evidence", "action", "summary_line")),
        ("data_insights", ("topic", "tag", "evidence", "conclusion", "sentence")),
    ):
        if name in payload:
            output[name] = _rows(payload[name], fields)
    if isinstance(payload.get("caliber"), Mapping):
        output["caliber"] = _wording(payload["caliber"], ("data_scope", "match_type", "limit"))
    if isinstance(payload.get("risk_dual_track"), Mapping):
        output["risk_dual_track"] = _wording(payload["risk_dual_track"], ("verdict",))

    core = payload.get("core_analysis")
    if isinstance(core, Mapping):
        output["core_analysis"] = {**core}
        for name in ("qual_forensics", "compliance_audit", "bidder_compare"):
            if not isinstance(core.get(name), Mapping):
                continue
            model = {**core[name]}
            for section, fields in (
                ("findings", ("layer", "title", "evidence", "action")),
                ("cross_verifications", ("核验维度", "核查结果", "复核建议")),
                ("summary_kpis", ("label", "value", "hint")),
                ("synthesized_conclusions", ("layer", "headline", "evidence", "action", "summary_line")),
                ("executive_highlights", ("tag", "title", "body")),
                ("kpis", ("label", "value", "hint")),
                ("radar_indicators", ("name",)),
                ("bidders", ("risk_verdict",)),
            ):
                if section in model:
                    model[section] = _rows(model[section], fields)
            if isinstance(model.get("caliber_formal"), Mapping):
                caliber = _wording(model["caliber_formal"], ("data_scope", "attention_text"))
                if "attention_points" in caliber:
                    caliber["attention_points"] = _rows(caliber["attention_points"], ())
                model["caliber_formal"] = caliber
            if isinstance(model.get("risk_dual_track"), Mapping):
                model["risk_dual_track"] = _wording(model["risk_dual_track"], ("verdict",))
            if isinstance(model.get("bidding_correlation"), Mapping):
                model["bidding_correlation"] = _wording(model["bidding_correlation"], ("eligibility_verdict",))
            if isinstance(model.get("hitech_renewal_check"), Mapping):
                model["hitech_renewal_check"] = _wording(model["hitech_renewal_check"], ("status", "summary", "action"))
            output["core_analysis"][name] = model
        if isinstance(core.get("qual_expiry"), Mapping):
            expiry = core["qual_expiry"]
            if isinstance(expiry.get("hitech_renewal_check"), Mapping):
                output["core_analysis"]["qual_expiry"] = {
                    **expiry,
                    "hitech_renewal_check": _wording(expiry["hitech_renewal_check"], ("status", "summary", "action")),
                }
    return output
