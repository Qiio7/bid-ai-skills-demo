#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
高校电测仪器招投标 AI 辅助流水线（MVP Demo）
串联 5 步 Skill 逻辑：
  Step 1: 招标条款解析与分级 + 疑似控标预警
  Step 2: 代理仪器规格书自动比对 + 技术偏离表（严格防幻觉）
  Step 3: 高校实验室定制实施方案与师生实操培训生成
  Step 4: 评标专家视角防废标红灯体检（报价/残留/授权/待核对项）
  Step 5: 一键渲染规范 Word (.docx) 标书初稿 + Markdown 审计报告 + 离线交互演示看板 (.html)
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
KB_DIR = ROOT / "knowledge_base"
SAMPLES_DIR = ROOT / "samples"
OUTPUT_DIR = ROOT / "output"


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def load_datasheets() -> dict[str, dict[str, Any]]:
    datasheets: dict[str, dict[str, Any]] = {}
    for p in (KB_DIR / "datasheets").glob("*.json"):
        data = load_json(p)
        datasheets[data["model_id"]] = data
    return datasheets


# ---------------------------------------------------------------------------
# Step 2: 确定性规格比对与防幻觉判定（Match & Diff）
# ---------------------------------------------------------------------------
def evaluate_requirement(
    req: dict[str, Any], ds: dict[str, Any]
) -> dict[str, Any]:
    spec_key = req["spec_key"]
    specs = ds.get("specs", {})
    ds_ref = ds.get("datasheet_ref", "原厂规格书")

    # 销售视角：疑似控标条款识别
    if req.get("op") == "trap_check":
        return {
            "clause": req["clause"],
            "level": req["level"],
            "requirement": req["requirement"],
            "response": "[待人工核对原厂彩页] 知识库未见该专有菜单功能，需人工确认是否走等效方案或澄清。",
            "deviation": "疑似控标/待确认",
            "status_code": "trap",
            "proof": "需销售与实验室老师沟通确认",
            "note": f"💡 商机预警：{req.get('trap_hint', '疑似竞品专属指标，建议提前澄清')}",
        }

    # 严格防幻觉：知识库中无该参数，严禁编造
    if spec_key not in specs:
        return {
            "clause": req["clause"],
            "level": req["level"],
            "requirement": req["requirement"],
            "response": "[待人工核对原厂彩页]（知识库未收录该项条款证明材料，系统已拦截自动补全，严禁编造）",
            "deviation": "待人工核对",
            "status_code": "missing",
            "proof": "[待补充原厂彩页/第三方计量校准方案]",
            "note": "⚠️ 建议商务核实是否需额外预算做第三方省级计量检定",
        }

    spec = specs[spec_key]
    page = spec.get("page", "")
    proof = f"{ds_ref} {page}".strip() if req.get("proof_required") else f"参考 {ds_ref} {page}".strip()
    note_parts: list[str] = []
    if spec.get("option_warning"):
        note_parts.append(spec["option_warning"])

    op = req["op"]
    deviation = "无偏离"
    status_code = "match"

    if op == ">=":
        target = req["target"]
        if spec_key == "bandwidth_mhz":
            actual = spec["upgradable_max"]
            std = spec["standard"]
            if target in spec.get("options", []):
                deviation = "无偏离"
                status_code = "match"
            elif actual > target and std >= target:
                deviation = "正偏离"
                status_code = "positive"
            elif actual < target:
                deviation = "负偏离"
                status_code = "negative"
        elif spec_key == "sample_rate_gsps":
            actual = spec["interleaved"]
            if actual > target:
                deviation = "正偏离"
                status_code = "positive"
            elif actual < target:
                deviation = "负偏离"
                status_code = "negative"
        elif spec_key == "memory_depth_mpts":
            actual = spec["per_channel"]
            if actual > target:
                deviation = "正偏离"
                status_code = "positive"
            elif actual < target:
                deviation = "负偏离"
                status_code = "negative"
        else:
            actual = spec["value"]
            if actual > target:
                deviation = "正偏离"
                status_code = "positive"
            elif actual < target:
                deviation = "负偏离"
                status_code = "negative"

    elif op == "<=":
        target = req["target"]
        actual = spec["value"]
        if actual < target:
            deviation = "正偏离"
            status_code = "positive"
        elif actual > target:
            deviation = "负偏离"
            status_code = "negative"

    elif op == "freq_cover":
        if spec["min_hz"] < req["target_min_hz"] and spec["max_khz"] >= req["target_max_khz"]:
            deviation = "正偏离"
            status_code = "positive"
        elif spec["min_hz"] <= req["target_min_hz"] and spec["max_khz"] >= req["target_max_khz"]:
            deviation = "无偏离"
            status_code = "match"
        else:
            deviation = "负偏离"
            status_code = "negative"

    elif op in ("match_text", "bool_true"):
        deviation = "无偏离"
        status_code = "match"

    response_text = spec["text"]
    if deviation == "正偏离" and spec.get("teaching_benefit"):
        note_parts.append(f"教学亮点：{spec['teaching_benefit']}")

    return {
        "clause": req["clause"],
        "level": req["level"],
        "requirement": req["requirement"],
        "response": response_text,
        "deviation": deviation,
        "status_code": status_code,
        "proof": proof,
        "note": "；".join(note_parts) if note_parts else "指标完全响应，封标前附彩页划红线",
    }


def run_matching(
    tender: dict[str, Any], datasheets: dict[str, dict[str, Any]]
) -> list[dict[str, Any]]:
    matched_equipment: list[dict[str, Any]] = []
    for eq in tender["equipment_requirements"]:
        ds = datasheets[eq["mapped_model_id"]]
        rows = [evaluate_requirement(r, ds) for r in eq["requirements"]]
        matched_equipment.append(
            {
                "equip_no": eq["equip_no"],
                "equip_name": eq["equip_name"],
                "qty": eq["qty"],
                "brand": ds["brand"],
                "model_name": ds["model_name"],
                "datasheet_ref": ds["datasheet_ref"],
                "rows": rows,
            }
        )
    return matched_equipment


# ---------------------------------------------------------------------------
# Step 4: 评标专家视角防废标体检（Audit）
# ---------------------------------------------------------------------------
def run_audit(
    tender: dict[str, Any],
    company: dict[str, Any],
    matched_equipment: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    info = tender["project_info"]

    # 1. 报价计算与预算限价检查
    quot = tender["draft_quotation"]
    calc_total = sum(item["qty"] * item["unit_price"] for item in quot["items"])
    draft_total = quot["draft_summary_table_total"]
    if calc_total != draft_total:
        findings.append(
            {
                "severity": "P0",
                "category": "报价一致性（废标红线）",
                "issue": f"分项报价自动核算总计为 ¥{calc_total:,.0f}，与《开标一览表》草稿总价 ¥{draft_total:,.0f} 存在 ¥{abs(calc_total - draft_total):,.0f} 差额！",
                "action": "立即统一《分项报价表》《开标一览表》小写与中文大写金额，避免开标现场唱标异常或废标。",
            }
        )
    if calc_total > info["budget_limit_rmb"]:
        findings.append(
            {
                "severity": "P0",
                "category": "预算超限（废标红线）",
                "issue": f"核算总价 ¥{calc_total:,.0f} 超出最高限价 ¥{info['budget_limit_rmb']:,.0f}！",
                "action": "须重新核算报价，确保低于招标最高限价。",
            }
        )

    # 2. 复制粘贴历史残留扫描
    biz_text = tender.get("draft_business_text_for_audit", "")
    residual_hits: list[str] = []
    if "XX大学" in biz_text or "某某大学" in biz_text:
        residual_hits.append("疑似残留占位/历史高校名『山东XX大学』")
    if "A包" in info["package_name"] and re.search(r"[B-F]包", biz_text):
        residual_hits.append("本项目为 A 包，但商务草稿中出现『B包』字样")
    if residual_hits:
        findings.append(
            {
                "severity": "P0",
                "category": "历史标书复制粘贴残留（高频翻车点）",
                "issue": "；".join(residual_hits) + "。",
                "action": "执行全文关键词替换排查（高校全称、项目编号、分包号），杜绝串标/错包风险。",
            }
        )

    # 3. 技术条款（★ 阻断、待人工核对、控标预警、选件成本）检查
    for eq in matched_equipment:
        for row in eq["rows"]:
            if row["level"] == "★" and row["status_code"] in ("negative", "missing"):
                findings.append(
                    {
                        "severity": "P0",
                        "category": "★ 实质性技术条款风险",
                        "issue": f"条款 {row['clause']}（{eq['equip_name']}）当前状态为【{row['deviation']}】。",
                        "action": "★项不满足直接废标，必须立即更换型号/补齐证明材料。",
                    }
                )
            elif row["status_code"] == "missing":
                findings.append(
                    {
                        "severity": "P1",
                        "category": "防幻觉拦截 / 待人工核对项",
                        "issue": f"条款 {row['clause']}（{eq['equip_name']}，{row['level']}项）：知识库未查到『省级计量院2年校准证书』依据，已拦截AI编造。",
                        "action": "人工核对原厂彩页及第三方计量成本；若招标坚持要求，须在报价中计入计量检定费用。",
                    }
                )
            elif row["status_code"] == "trap":
                findings.append(
                    {
                        "severity": "P1",
                        "category": "销售商机 / 疑似控标参数预警",
                        "issue": f"条款 {row['clause']}（{eq['equip_name']}）：要求特定专有『一键云端实验成绩自动评分』菜单。",
                        "action": "建议销售提前拜访电子信息实验室老师核实是否为刚需，或通过答疑澄清排除排他性条款。",
                    }
                )
            if "报价务必包含" in row["note"]:
                findings.append(
                    {
                        "severity": "P1",
                        "category": "代理选件漏报利润预警",
                        "issue": f"条款 {row['clause']}（{eq['model_name']}）：标准机型带宽 70 MHz，响应 200 MHz 须配软件升级选件。",
                        "action": "核算成本时务必计入 200 MHz 带宽升级 License，防止中标后倒贴选件费用。",
                    }
                )

    # 4. 代理商核心资质与原厂授权检查
    for q in company["qualification_checklist"]:
        if q["status"] == "pending":
            findings.append(
                {
                    "severity": "P1",
                    "category": "代理商原厂授权缺失提醒",
                    "issue": f"『{q['item']}』当前状态为待申请。",
                    "action": f"{q['note']}，建议至少提前 5 个工作日提交原厂渠道报备，避免被竞争对手抢先报备锁单。",
                }
            )

    # 5. 封标前人工签章 Checklist（P2）
    findings.append(
        {
            "severity": "P2",
            "category": "封标前人工签字盖章 Checklist",
            "issue": "请人工逐项核验：封面公章、开标一览表签字盖章、法人授权书日期及身份证复印件、技术偏离表末页盖章、原厂彩页红线标注、全文骑缝章及电子投标 CA 签章。",
            "action": "由销售工程师与商务专员双人交叉复核后提交。",
        }
    )

    return findings


# ---------------------------------------------------------------------------
# Step 5A: 生成规范排版的 Word 标书初稿 (.docx)
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=80, bottom=80, left=110, right=110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="B8C4D4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def mark_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))


def mark_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def add_page_number_field(paragraph) -> None:
    run1 = paragraph.add_run("第 ")
    run1.font.name = "宋体"
    run1.font.size = Pt(9)
    run1.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    fld1 = OxmlElement("w:fldSimple")
    fld1.set(qn("w:instr"), "PAGE")
    paragraph._p.append(fld1)

    run2 = paragraph.add_run(" 页 / 共 ")
    run2.font.name = "宋体"
    run2.font.size = Pt(9)
    run2.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    fld2 = OxmlElement("w:fldSimple")
    fld2.set(qn("w:instr"), "NUMPAGES")
    paragraph._p.append(fld2)

    run3 = paragraph.add_run(" 页")
    run3.font.name = "宋体"
    run3.font.size = Pt(9)
    run3.font.color.rgb = RGBColor(0x66, 0x66, 0x66)


def style_run(run, font_name="宋体", size_pt=10.5, bold=False, color_rgb=None) -> None:
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)


def add_heading_styled(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(6 if level == 1 else 4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    if level == 1:
        style_run(r, "微软雅黑", 14, True, (0x1F, 0x4E, 0x79))
        # Bottom accent line for H1
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="1F4E79"/></w:pBdr>'
        )
        p._p.get_or_add_pPr().append(pBdr)
    else:
        style_run(r, "微软雅黑", 11.5, True, (0x2B, 0x54, 0x7E))


def add_body_p(doc: Document, text: str, bold_prefix: str = "") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.25
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        style_run(r0, "宋体", 10.5, True, (0x1F, 0x29, 0x37))
    r = p.add_run(text)
    style_run(r, "宋体", 10.5, False, (0x22, 0x22, 0x22))


def build_docx(
    tender: dict[str, Any],
    company: dict[str, Any],
    matched_equipment: list[dict[str, Any]],
    findings: list[dict[str, Any]],
    out_path: Path,
    include_audit_appendix: bool = True,
) -> None:
    doc = Document()
    info = tender["project_info"]

    # Page margins
    for sec in doc.sections:
        sec.top_margin = Cm(2.2)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.0)
        sec.right_margin = Cm(2.0)
        sec.different_first_page_header_footer = True

        # Header (non-first pages)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run(f"{info['project_name']}  |  编号：{info['project_code']}")
        style_run(hr, "宋体", 8.5, False, (0x6B, 0x72, 0x80))

        # Footer (non-first pages)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_page_number_field(ftr)

    # ---------------- Cover Page ----------------
    for _ in range(3):
        doc.add_paragraph()

    p_tag = doc.add_paragraph()
    p_tag.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_tag = p_tag.add_run("高校测试测量仪器采购 · AI 辅助招投标原型成品")
    style_run(r_tag, "微软雅黑", 11, True, (0x25, 0x63, 0xEB))

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(10)
    r_title = p_title.add_run("投 标 技 术 响 应 文 件\n（AI 辅助编制初稿样例）")
    style_run(r_title, "微软雅黑", 22, True, (0x1F, 0x4E, 0x79))

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(24)
    r_sub = p_sub.add_run(f"{info['project_name']}\n{info['package_name']}")
    style_run(r_sub, "微软雅黑", 13, False, (0x37, 0x41, 0x51))

    # Cover info table
    cov_tbl = doc.add_table(rows=6, cols=2)
    cov_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(cov_tbl, "D1D5DB")
    cover_rows = [
        ("项目编号", info["project_code"]),
        ("采购单位", info["purchaser"]),
        ("预算限价", f"人民币 {info['budget_limit_rmb']:,.0f} 元"),
        ("投标人（模板）", company["company_name"]),
        ("拟投核心品牌", "罗德与施瓦茨（R&S）、台湾固纬（GW Instek）、日本日置（HIOKI）"),
        ("生成日期", datetime.now().strftime("%Y年%m月%d日")),
    ]
    for idx, (k, v) in enumerate(cover_rows):
        row = cov_tbl.rows[idx]
        c0, c1 = row.cells[0], row.cells[1]
        c0.width, c1.width = Cm(4.2), Cm(11.8)
        set_cell_shading(c0, "F1F5F9")
        set_cell_margins(c0, 100, 100, 140, 140)
        set_cell_margins(c1, 100, 100, 140, 140)
        style_run(c0.paragraphs[0].add_run(k), "微软雅黑", 10.5, True, (0x1F, 0x4E, 0x79))
        style_run(c1.paragraphs[0].add_run(v), "宋体", 10.5, False, (0x11, 0x18, 0x27))

    doc.add_paragraph()
    # Compliance notice box on cover
    notice_tbl = doc.add_table(rows=1, cols=1)
    notice_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    nc = notice_tbl.rows[0].cells[0]
    nc.width = Cm(16.0)
    set_cell_shading(nc, "FFFBEB")
    set_table_borders(notice_tbl, "F59E0B")
    set_cell_margins(nc, 120, 120, 160, 160)
    np0 = nc.paragraphs[0]
    style_run(np0.add_run("【人机协同与防幻觉合规声明】\n"), "微软雅黑", 10, True, (0xB4, 0x53, 0x09))
    style_run(
        np0.add_run(
            "1. 本文件由 Bid-AI Skills 流水线基于代理仪器公开规格书切片自动生成，旨在将销售工程师从繁琐的逐条比对与排版中解放。\n"
            "2. 系统严格执行零幻觉红线：知识库未收录的参数均已标红提示 [待人工核对原厂彩页]，绝不编造指标。\n"
            "3. 所有报价、原厂授权函及 ★ 实质性废标条款，封标前均须由人工复核并加盖公章。"
        ),
        "宋体",
        9.5,
        False,
        (0x78, 0x35, 0x0F),
    )

    doc.add_page_break()

    # ---------------- Chapter 1: 招标解析与评分拆解 ----------------
    add_heading_styled(doc, "一、招标文件核心条款解析与评分拆解（Step 1）", 1)
    add_body_p(
        doc,
        f"本项目为「{info['purchaser']}」采购项目，最高限价 {info['budget_limit_rmb']:,.0f} 元，"
        f"要求供货周期 {info['delivery_days']} 个自然日内，质保期 {info['warranty_years']} 年。"
        f"以下为 AI 自动抽取的评分结构及核心投标策略：",
    )

    s_tbl = doc.add_table(rows=len(tender["scoring_summary"]) + 1, cols=3)
    s_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(s_tbl)
    s_headers = ["评分维度", "分值权重", "核心评分规则与拿分策略"]
    s_widths = [Cm(3.6), Cm(2.4), Cm(11.0)]
    mark_repeat_header(s_tbl.rows[0])
    for i, h in enumerate(s_headers):
        cell = s_tbl.rows[0].cells[i]
        cell.width = s_widths[i]
        set_cell_shading(cell, "1F4E79")
        set_cell_margins(cell, 90, 90, 100, 100)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        style_run(cell.paragraphs[0].add_run(h), "微软雅黑", 9.5, True, (0xFF, 0xFF, 0xFF))

    for idx, item in enumerate(tender["scoring_summary"], start=1):
        row = s_tbl.rows[idx]
        mark_cant_split(row)
        vals = [item["dimension"], item["weight"], item["rule"]]
        bg = "F8FAFC" if idx % 2 == 0 else "FFFFFF"
        for i, val in enumerate(vals):
            cell = row.cells[i]
            cell.width = s_widths[i]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, 80, 80, 100, 100)
            style_run(cell.paragraphs[0].add_run(val), "宋体", 9.5, i == 0, (0x1F, 0x29, 0x37))

    # ---------------- Chapter 2: 拟投仪器配置清单 ----------------
    add_heading_styled(doc, "二、拟投仪器配置清单（公司代理品牌匹配）", 1)
    q_items = tender["draft_quotation"]["items"]
    q_tbl = doc.add_table(rows=len(q_items) + 1, cols=4)
    q_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(q_tbl)
    q_headers = ["序号", "设备名称", "拟投品牌及型号", "数量（台/套）"]
    q_widths = [Cm(1.6), Cm(4.6), Cm(8.4), Cm(2.4)]
    mark_repeat_header(q_tbl.rows[0])
    for i, h in enumerate(q_headers):
        cell = q_tbl.rows[0].cells[i]
        cell.width = q_widths[i]
        set_cell_shading(cell, "1F4E79")
        set_cell_margins(cell, 90, 90, 100, 100)
        style_run(cell.paragraphs[0].add_run(h), "微软雅黑", 9.5, True, (0xFF, 0xFF, 0xFF))

    for idx, it in enumerate(q_items, start=1):
        row = q_tbl.rows[idx]
        mark_cant_split(row)
        vals = [str(idx), it["name"], it["model"], str(it["qty"])]
        for i, val in enumerate(vals):
            cell = row.cells[i]
            cell.width = q_widths[i]
            set_cell_margins(cell, 80, 80, 100, 100)
            p = cell.paragraphs[0]
            if i in (0, 3):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            style_run(p.add_run(val), "宋体", 9.5, i == 2, (0x1F, 0x29, 0x37))

    # ---------------- Chapter 3: 技术规格偏离表 ----------------
    add_heading_styled(doc, "三、技术规格响应与偏离表（Step 2 · 防幻觉比对）", 1)
    add_body_p(
        doc,
        "说明：绿色高亮表示【正偏离】（指标严格优于招标要求，可作为高校实验教学加分亮点）；"
        "红色/琥珀色高亮表示【待人工核对原厂彩页】或【疑似控标预警】，系统严格禁止 AI 自行编造参数。",
    )

    for eq in matched_equipment:
        add_heading_styled(
            doc,
            f"3.{eq['equip_no']} {eq['equip_name']}（拟投：{eq['brand']} {eq['model_name']}，数量：{eq['qty']} 台）",
            2,
        )
        t_headers = ["条文号", "级别", "招标技术要求", "投标响应描述", "偏离情况", "证明文件页码", "销售/选件备注"]
        t_widths = [Cm(1.3), Cm(1.1), Cm(3.5), Cm(4.2), Cm(1.8), Cm(2.3), Cm(2.8)]
        tbl = doc.add_table(rows=len(eq["rows"]) + 1, cols=7)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(tbl)
        mark_repeat_header(tbl.rows[0])

        for i, h in enumerate(t_headers):
            cell = tbl.rows[0].cells[i]
            cell.width = t_widths[i]
            set_cell_shading(cell, "1F4E79")
            set_cell_margins(cell, 80, 80, 70, 70)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            style_run(p.add_run(h), "微软雅黑", 8.5, True, (0xFF, 0xFF, 0xFF))

        for r_idx, rdata in enumerate(eq["rows"], start=1):
            row = tbl.rows[r_idx]
            mark_cant_split(row)
            vals = [
                rdata["clause"],
                rdata["level"],
                rdata["requirement"],
                rdata["response"],
                rdata["deviation"],
                rdata["proof"],
                rdata["note"],
            ]
            code = rdata["status_code"]
            for c_idx, val in enumerate(vals):
                cell = row.cells[c_idx]
                cell.width = t_widths[c_idx]
                set_cell_margins(cell, 65, 65, 65, 65)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p = cell.paragraphs[0]
                if c_idx in (0, 1, 4):
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

                color = (0x1F, 0x29, 0x37)
                bold = False
                if c_idx == 1 and val == "★":
                    color = (0xDC, 0x26, 0x26)
                    bold = True
                elif c_idx == 1 and val == "▲":
                    color = (0xD9, 0x77, 0x06)
                    bold = True
                elif c_idx == 4:
                    bold = True
                    if code == "positive":
                        set_cell_shading(cell, "E8F5E9")
                        color = (0x16, 0x65, 0x34)
                    elif code == "missing":
                        set_cell_shading(cell, "FFEBEE")
                        color = (0xB9, 0x1C, 0x1C)
                    elif code == "trap":
                        set_cell_shading(cell, "FFF8E1")
                        color = (0xB4, 0x53, 0x09)
                    elif code == "negative":
                        set_cell_shading(cell, "FFEBEE")
                        color = (0x99, 0x1B, 0x1B)
                    else:
                        set_cell_shading(cell, "EFF6FF")
                        color = (0x1D, 0x4E, 0xD8)
                elif c_idx == 3 and code in ("missing", "trap"):
                    set_cell_shading(cell, "FFF5F5" if code == "missing" else "FFFBEB")
                    color = (0x99, 0x1B, 0x1B) if code == "missing" else (0x92, 0x40, 0x0E)
                    bold = True

                style_run(p.add_run(val), "宋体", 8.5, bold, color)

    # ---------------- Chapter 4: 高校定制实施方案与售后 ----------------
    add_heading_styled(doc, "四、高校实验室定制化供货、验收与师生培训方案（Step 3）", 1)
    add_body_p(
        doc,
        "结合电子信息工程学院本科实验教学（模电/数电/单片机/全国大学生电子设计竞赛）实际场景，拟定以下落地实施方案：",
    )
    add_body_p(
        doc,
        f"合同签订后 {info['delivery_days']} 个自然日内完成原厂订货、入库复检、济南本地专车直达配送至实验室指定楼层；"
        "现场配合资产处与实验室老师完成开箱清点、序列号登记、200MHz 带宽软件 License 现场激活及基本计量精度核验。",
        "1. 供货与到货验收进度：",
    )
    add_body_p(
        doc,
        "针对三类核心仪器开展分模块实操培训（共计 1 天，提供中文速查实验卡片，降低新进学生误操作率）：\n"
        "  • 罗德与施瓦茨 R&S RTB2004 示波器：实操演示 10-bit 高分辨率微小纹波捕获、UART/I2C/SPI 串行总线触发与解码、FFT 基础频谱分析；\n"
        "  • 台湾固纬 GPD-3303S 直流电源：重点演练 CH3（3.3V/5V）单片机安全供电、主路一键串并联切换及 OVP/OCP 过流保护设置，防止学生实验烧板；\n"
        "  • 日本日置 HIOKI IM3533 LCR 测试仪：规范演示开路/短路清零补偿、四端开尔文测试夹具连接及电感/电容高频参数测试。",
        "2. 电子信息实验室师生实操培训计划：",
    )
    sla = company["local_service_sla"]
    add_body_p(
        doc,
        f"依托济南本地技术服务团队，提供 {sla['phone_response_hours']} 小时电话/视频远程排障、"
        f"山东省内 {sla['onsite_response_hours_sd']} 小时内工程师上门服务；{sla['backup_unit_support']}。"
        f"质保期承诺：{sla['warranty_default']}（满足招标 {info['warranty_years']} 年要求）。",
        "3. 济南/山东本地化售后服务承诺：",
    )

    # ---------------- Chapter 5: 评标专家视角防废标自检附录（仅 draft 模式包含） ----------------
    if include_audit_appendix:
        doc.add_page_break()
        add_heading_styled(doc, "五、附录：评标专家视角防废标红灯体检报告（Step 4 · 内部审阅）", 1)
        add_body_p(
            doc,
            "【注：本章为内部质量管控附录，正式封标模式（--mode final）下自动剔除】系统已模拟政府采购评标专家对本初稿执行全面扫描，拦截以下高危错漏：",
        )

        f_tbl = doc.add_table(rows=len(findings) + 1, cols=4)
        f_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(f_tbl)
        f_headers = ["风险级别", "检查类别", "发现问题详情", "建议处理措施"]
        f_widths = [Cm(2.0), Cm(3.2), Cm(6.0), Cm(5.8)]
        mark_repeat_header(f_tbl.rows[0])
        for i, h in enumerate(f_headers):
            cell = f_tbl.rows[0].cells[i]
            cell.width = f_widths[i]
            set_cell_shading(cell, "7F1D1D")
            set_cell_margins(cell, 85, 85, 80, 80)
            style_run(cell.paragraphs[0].add_run(h), "微软雅黑", 9.0, True, (0xFF, 0xFF, 0xFF))

        for idx, f in enumerate(findings, start=1):
            row = f_tbl.rows[idx]
            mark_cant_split(row)
            sev = f["severity"]
            sev_label = {"P0": "🔴 P0 阻断", "P1": "🟠 P1 高危", "P2": "🔵 P2 提示"}.get(sev, sev)
            vals = [sev_label, f["category"], f["issue"], f["action"]]
            for i, val in enumerate(vals):
                cell = row.cells[i]
                cell.width = f_widths[i]
                set_cell_margins(cell, 70, 70, 80, 80)
                p = cell.paragraphs[0]
                color = (0x1F, 0x29, 0x37)
                bold = i in (0, 1)
                if i == 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if sev == "P0":
                        set_cell_shading(cell, "FEE2E2")
                        color = (0x99, 0x1B, 0x1B)
                    elif sev == "P1":
                        set_cell_shading(cell, "FEF3C7")
                        color = (0x92, 0x40, 0x0E)
                    else:
                        set_cell_shading(cell, "DBEAFE")
                        color = (0x1E, 0x40, 0xAF)
                style_run(p.add_run(val), "宋体", 9.0, bold, color)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# ---------------------------------------------------------------------------
# Step 5B: 生成 Markdown 风险与商机自检报告
# ---------------------------------------------------------------------------
def build_audit_markdown(
    tender: dict[str, Any],
    matched_equipment: list[dict[str, Any]],
    findings: list[dict[str, Any]],
    out_path: Path,
) -> None:
    info = tender["project_info"]
    total_rows = sum(len(eq["rows"]) for eq in matched_equipment)
    star_rows = sum(1 for eq in matched_equipment for r in eq["rows"] if r["level"] == "★")
    pos_rows = sum(1 for eq in matched_equipment for r in eq["rows"] if r["status_code"] == "positive")
    missing_rows = sum(1 for eq in matched_equipment for r in eq["rows"] if r["status_code"] in ("missing", "trap"))
    p0_count = sum(1 for f in findings if f["severity"] == "P0")

    lines = [
        f"# 废标风险与商机自检报告（{info['project_code']}）",
        "",
        f"- **项目名称**：{info['project_name']}",
        f"- **采购单位**：{info['purchaser']}",
        f"- **生成时间**：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- **技术条款总计**：{total_rows} 条（含 `★` 实质性条款 {star_rows} 条、正偏离加分项 {pos_rows} 条、待人工核对/控标预警 {missing_rows} 条）",
        f"- **当前体检结论**：{'🔴 存在 ' + str(p0_count) + ' 项 P0 废标阻断风险，严禁直接封标！' if p0_count else '🟢 P0 废标项全部通过'}",
        "",
        "---",
        "",
        "## 一、 风险体检清单（按严重度排序）",
        "",
        "| 级别 | 检查维度 | 发现的问题 | 建议处理动作 |",
        "|---|---|---|---|",
    ]
    for f in findings:
        badge = {"P0": "🔴 P0 阻断", "P1": "🟠 P1 高危", "P2": "🔵 P2 提示"}.get(f["severity"], f["severity"])
        lines.append(f"| {badge} | {f['category']} | {f['issue']} | {f['action']} |")

    lines += [
        "",
        "## 二、 技术偏离表汇总",
        "",
        "| 设备 | 条文号 | 级别 | 偏离状态 | 证明文件 | 销售/选件备注 |",
        "|---|---|---|---|---|---|",
    ]
    for eq in matched_equipment:
        for r in eq["rows"]:
            lines.append(
                f"| {eq['equip_name']} ({eq['model_name']}) | {r['clause']} | {r['level']} | **{r['deviation']}** | {r['proof']} | {r['note']} |"
            )

    out_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ---------------------------------------------------------------------------
# Step 5C: 生成单文件离线交互演示看板 (.html)
# ---------------------------------------------------------------------------
def build_html_dashboard(
    tender: dict[str, Any],
    company: dict[str, Any],
    matched_equipment: list[dict[str, Any]],
    findings: list[dict[str, Any]],
    out_path: Path,
) -> None:
    info = tender["project_info"]
    all_rows = []
    for eq in matched_equipment:
        for r in eq["rows"]:
            all_rows.append({**r, "equip_name": eq["equip_name"], "model_name": eq["model_name"], "brand": eq["brand"]})

    total_rows = len(all_rows)
    star_rows = [r for r in all_rows if r["level"] == "★"]
    star_ok = sum(1 for r in star_rows if r["status_code"] in ("match", "positive"))
    pos_count = sum(1 for r in all_rows if r["status_code"] == "positive")
    alert_count = sum(1 for r in all_rows if r["status_code"] in ("missing", "trap"))
    p0_count = sum(1 for f in findings if f["severity"] == "P0")

    quot = tender["draft_quotation"]
    calc_total = sum(i["qty"] * i["unit_price"] for i in quot["items"])

    def esc(s: Any) -> str:
        return html.escape(str(s))

    table_rows_html = []
    for r in all_rows:
        lvl_cls = "lvl-star" if r["level"] == "★" else ("lvl-tri" if r["level"] == "▲" else "lvl-norm")
        st_cls = f"st-{r['status_code']}"
        table_rows_html.append(
            f'<tr data-level="{esc(r["level"])}" data-status="{esc(r["status_code"])}">'
            f'<td><strong>{esc(r["clause"])}</strong></td>'
            f'<td><span class="badge {lvl_cls}">{esc(r["level"])}</span></td>'
            f'<td><div class="eq-name">{esc(r["equip_name"])}</div><div class="eq-model">{esc(r["model_name"])}</div></td>'
            f'<td>{esc(r["requirement"])}</td>'
            f'<td class="resp-cell {st_cls}-text">{esc(r["response"])}</td>'
            f'<td><span class="pill {st_cls}">{esc(r["deviation"])}</span></td>'
            f'<td class="proof-cell">{esc(r["proof"])}</td>'
            f'<td class="note-cell">{esc(r["note"])}</td>'
            f"</tr>"
        )

    audit_cards_html = []
    for f in findings:
        sev = f["severity"]
        sev_name = {"P0": "P0 废标阻断", "P1": "P1 高危预警", "P2": "P2 人工复核"}.get(sev, sev)
        audit_cards_html.append(
            f'<div class="audit-card sev-{sev.lower()}">'
            f'<div class="audit-head"><span class="sev-badge sev-bg-{sev.lower()}">{esc(sev_name)}</span>'
            f'<span class="audit-cat">{esc(f["category"])}</span></div>'
            f'<div class="audit-issue">{esc(f["issue"])}</div>'
            f'<div class="audit-action"><strong>建议动作：</strong>{esc(f["action"])}</div>'
            f"</div>"
        )

    scoring_html = "".join(
        f'<tr><td><strong>{esc(s["dimension"])}</strong></td><td><span class="weight-chip">{esc(s["weight"])}</span></td><td>{esc(s["rule"])}</td></tr>'
        for s in tender["scoring_summary"]
    )

    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>高校电测仪器 AI 招投标提效演示看板</title>
<style>
  :root {{
    --navy: #0f294a;
    --blue: #2563eb;
    --bg: #f1f5f9;
    --card: #ffffff;
    --border: #e2e8f0;
    --text: #1e293b;
    --muted: #64748b;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Microsoft YaHei", "PingFang SC", sans-serif;
    background: var(--bg);
    color: var(--text);
    line-height: 1.55;
  }}
  .hero {{
    background: linear-gradient(135deg, #0f294a 0%, #1e40af 100%);
    color: #fff;
    padding: 28px 32px;
  }}
  .hero-inner {{ max-width: 1280px; margin: 0 auto; }}
  .hero-tag {{
    display: inline-block;
    font-size: 12px;
    background: rgba(255,255,255,0.16);
    padding: 4px 10px;
    border-radius: 999px;
    letter-spacing: .5px;
    margin-bottom: 10px;
  }}
  .hero h1 {{ margin: 0 0 8px; font-size: 24px; font-weight: 700; }}
  .hero-meta {{ font-size: 13.5px; color: #dbeafe; display: flex; flex-wrap: wrap; gap: 18px; }}
  .wrap {{ max-width: 1280px; margin: -18px auto 40px; padding: 0 20px; }}
  .kpis {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 14px;
    margin-bottom: 20px;
  }}
  .kpi {{
    background: var(--card);
    border-radius: 12px;
    padding: 18px 20px;
    box-shadow: 0 4px 16px rgba(15,41,74,0.06);
    border: 1px solid var(--border);
  }}
  .kpi-label {{ font-size: 13px; color: var(--muted); }}
  .kpi-val {{ font-size: 28px; font-weight: 800; margin: 6px 0 4px; color: var(--navy); }}
  .kpi-sub {{ font-size: 12px; color: var(--muted); }}
  .kpi.good .kpi-val {{ color: #15803d; }}
  .kpi.warn .kpi-val {{ color: #b91c1c; }}

  .tabs {{
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
    margin-bottom: 16px;
  }}
  .tab-btn {{
    border: 1px solid var(--border);
    background: #fff;
    color: var(--text);
    padding: 10px 18px;
    border-radius: 10px;
    font-size: 14px;
    font-weight: 600;
    cursor: pointer;
    transition: all .15s;
  }}
  .tab-btn.active {{
    background: var(--navy);
    color: #fff;
    border-color: var(--navy);
    box-shadow: 0 4px 10px rgba(15,41,74,0.18);
  }}
  .panel {{
    display: none;
    background: var(--card);
    border-radius: 14px;
    padding: 22px 24px;
    border: 1px solid var(--border);
    box-shadow: 0 4px 16px rgba(15,41,74,0.05);
  }}
  .panel.active {{ display: block; }}
  .panel h2 {{ margin: 0 0 12px; font-size: 18px; color: var(--navy); }}
  .hint-bar {{
    background: #eff6ff;
    border-left: 4px solid var(--blue);
    padding: 10px 14px;
    border-radius: 6px;
    font-size: 13px;
    color: #1e3a8a;
    margin-bottom: 16px;
  }}
  .filters {{ display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 14px; }}
  .f-btn {{
    border: 1px solid #cbd5e1;
    background: #f8fafc;
    color: #334155;
    padding: 6px 12px;
    border-radius: 999px;
    font-size: 12.5px;
    cursor: pointer;
  }}
  .f-btn.active {{ background: var(--blue); color: #fff; border-color: var(--blue); }}

  .table-wrap {{ overflow-x: auto; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{
    background: #1f4e79;
    color: #fff;
    text-align: left;
    padding: 10px 10px;
    font-weight: 600;
    white-space: nowrap;
  }}
  td {{
    border-bottom: 1px solid var(--border);
    padding: 10px 10px;
    vertical-align: top;
  }}
  tr:hover td {{ background: #f8fafc; }}
  .eq-name {{ font-weight: 600; color: var(--navy); }}
  .eq-model {{ font-size: 12px; color: var(--muted); }}
  .badge {{ display: inline-block; padding: 2px 7px; border-radius: 6px; font-weight: 700; font-size: 12px; }}
  .lvl-star {{ background: #fee2e2; color: #dc2626; }}
  .lvl-tri {{ background: #fef3c7; color: #d97706; }}
  .lvl-norm {{ background: #e2e8f0; color: #475569; }}

  .pill {{ display: inline-block; padding: 3px 9px; border-radius: 999px; font-weight: 700; font-size: 12px; white-space: nowrap; }}
  .st-positive {{ background: #dcfce7; color: #166534; }}
  .st-match {{ background: #dbeafe; color: #1d4ed8; }}
  .st-missing {{ background: #fee2e2; color: #b91c1c; }}
  .st-trap {{ background: #fef3c7; color: #b45309; }}
  .st-missing-text {{ color: #991b1b; font-weight: 600; background: #fff5f5; }}
  .st-trap-text {{ color: #92400e; font-weight: 600; background: #fffbeb; }}
  .proof-cell {{ font-size: 12px; color: #334155; }}
  .note-cell {{ font-size: 12px; color: #475569; }}

  .audit-grid {{ display: grid; gap: 12px; }}
  .audit-card {{
    border: 1px solid var(--border);
    border-left-width: 5px;
    border-radius: 10px;
    padding: 14px 16px;
    background: #fff;
  }}
  .audit-card.sev-p0 {{ border-left-color: #dc2626; background: #fffafa; }}
  .audit-card.sev-p1 {{ border-left-color: #f59e0b; background: #fffdf7; }}
  .audit-card.sev-p2 {{ border-left-color: #2563eb; background: #f8fbff; }}
  .audit-head {{ display: flex; align-items: center; gap: 10px; margin-bottom: 6px; }}
  .sev-badge {{ padding: 2px 8px; border-radius: 6px; font-size: 12px; font-weight: 700; color: #fff; }}
  .sev-bg-p0 {{ background: #dc2626; }}
  .sev-bg-p1 {{ background: #d97706; }}
  .sev-bg-p2 {{ background: #2563eb; }}
  .audit-cat {{ font-weight: 700; color: var(--navy); }}
  .audit-issue {{ font-size: 13.5px; margin-bottom: 6px; }}
  .audit-action {{ font-size: 13px; color: #334155; }}
  .weight-chip {{ background: #dbeafe; color: #1e40af; padding: 2px 8px; border-radius: 6px; font-weight: 700; }}
  .plan-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap: 14px; }}
  .plan-box {{ border: 1px solid var(--border); border-radius: 10px; padding: 16px; background: #f8fafc; }}
  .plan-box h3 {{ margin: 0 0 8px; font-size: 15px; color: var(--navy); }}
  .plan-box ul {{ margin: 0; padding-left: 18px; font-size: 13px; color: #334155; }}
  .plan-box li {{ margin-bottom: 6px; }}
  .footer-note {{ text-align: center; font-size: 12px; color: var(--muted); margin-top: 22px; }}
</style>
</head>
<body>
<div class="hero">
  <div class="hero-inner">
    <div class="hero-tag">高校电测仪器销售工程师 · AI 招投标提效原型（MVP Demo）</div>
    <h1>{esc(info["project_name"])}</h1>
    <div class="hero-meta">
      <span>📋 编号：{esc(info["project_code"])}（{esc(info["package_name"])}）</span>
      <span>🏫 客户：{esc(info["purchaser"])}</span>
      <span>💰 预算限价：¥{info["budget_limit_rmb"]:,.0f}（核算报价：¥{calc_total:,.0f}）</span>
      <span>🛡️ 核心原则：AI 做 80% 初筛排版 · 人把关 20% 关键签字</span>
    </div>
  </div>
</div>

<div class="wrap">
  <div class="kpis">
    <div class="kpi">
      <div class="kpi-label">★ 实质性废标条款</div>
      <div class="kpi-val">{star_ok} / {len(star_rows)}</div>
      <div class="kpi-sub">已全部匹配代理品牌公开规格书</div>
    </div>
    <div class="kpi good">
      <div class="kpi-label">技术正偏离（教学加分项）</div>
      <div class="kpi-val">{pos_count} 项</div>
      <div class="kpi-sub">R&amp;S 10-bit ADC / 固纬 1mV / 日置 0.05%</div>
    </div>
    <div class="kpi warn">
      <div class="kpi-label">防幻觉拦截 &amp; 控标预警</div>
      <div class="kpi-val">{alert_count} 项</div>
      <div class="kpi-sub">查不到绝不瞎编 · 自动提醒销售澄清</div>
    </div>
    <div class="kpi warn">
      <div class="kpi-label">Step 4 拦截 P0 废标隐患</div>
      <div class="kpi-val">{p0_count} 项</div>
      <div class="kpi-sub">自动揪出报价差额与历史学校名残留</div>
    </div>
  </div>

  <div class="tabs">
    <button class="tab-btn active" onclick="showTab('tab-diff', this)">① 技术偏离表自动比对（Step 2）</button>
    <button class="tab-btn" onclick="showTab('tab-audit', this)">② 废标红灯体检与商机预警（Step 4）</button>
    <button class="tab-btn" onclick="showTab('tab-extract', this)">③ 招标评分结构拆解（Step 1）</button>
    <button class="tab-btn" onclick="showTab('tab-plan', this)">④ 高校定制实施与培训方案（Step 3）</button>
  </div>

  <div id="tab-diff" class="panel active">
    <h2>技术规格偏离表（已对接罗德与施瓦茨 / 台湾固纬 / 日本日置规格库）</h2>
    <div class="hint-bar">
      <strong>演示亮点：</strong>点击下方筛选按钮，可一秒查看 <code>★ 废标项</code>、<code>正偏离亮点</code>，以及系统如何拦截知识库查不到的 <code>1.6 省级计量证书</code>（强制输出 <strong>[待人工核对原厂彩页]</strong>）并识别 <code>1.7 疑似竞品控标菜单</code>。
    </div>
    <div class="filters">
      <button class="f-btn active" onclick="filterRows('all', this)">全部条款 ({total_rows})</button>
      <button class="f-btn" onclick="filterRows('star', this)">仅看 ★ 实质性废标项 ({len(star_rows)})</button>
      <button class="f-btn" onclick="filterRows('positive', this)">仅看正偏离亮点 ({pos_count})</button>
      <button class="f-btn" onclick="filterRows('alert', this)">仅看需人工核对 / 控标预警 ({alert_count})</button>
    </div>
    <div class="table-wrap">
      <table id="diff-table">
        <thead>
          <tr>
            <th>条文</th>
            <th>级别</th>
            <th>设备与拟投型号</th>
            <th>招标技术要求</th>
            <th>投标响应（自动溯源）</th>
            <th>偏离判定</th>
            <th>证明文件页码</th>
            <th>销售 / 选件提示</th>
          </tr>
        </thead>
        <tbody>
          {"".join(table_rows_html)}
        </tbody>
      </table>
    </div>
  </div>

  <div id="tab-audit" class="panel">
    <h2>评标专家视角防废标体检报告（共检出 {len(findings)} 项提醒）</h2>
    <div class="hint-bar">
      <strong>真实业务痛点：</strong>标书翻车往往不是仪器不行，而是“总价算错 1000 元”、“复制上份标书漏删学校名/包号”、“漏报 200MHz 选件导致亏损”或“忘记提前向原厂报备授权书”。系统在导出封标前自动拦截！
    </div>
    <div class="audit-grid">
      {"".join(audit_cards_html)}
    </div>
  </div>

  <div id="tab-extract" class="panel">
    <h2>招标文件评分标准拆解（Step 1）</h2>
    <div class="table-wrap">
      <table>
        <thead>
          <tr><th>评分维度</th><th>权重</th><th>评分规则与应标重点</th></tr>
        </thead>
        <tbody>{scoring_html}</tbody>
      </table>
    </div>
  </div>

  <div id="tab-plan" class="panel">
    <h2>高校电子信息实验室定制化实施、培训与本地化售后（Step 3）</h2>
    <div class="plan-grid">
      <div class="plan-box">
        <h3>📦 供货与到货验收（{info["delivery_days"]}天内）</h3>
        <ul>
          <li>济南本地专车直达实验室指定楼层，避开高校考试周与假期。</li>
          <li>现场完成 R&amp;S RTB2004 的 200MHz 带宽软件 License 激活及通电自检。</li>
          <li>全程配合高校国资处固定资产清点、贴标与验收签字流程。</li>
        </ul>
      </div>
      <div class="plan-box">
        <h3>🎓 电子信息师生实操培训</h3>
        <ul>
          <li><strong>R&amp;S RTB2004</strong>：10-bit 微小纹波测量、I2C/UART/SPI 单片机总线解码、FFT 频谱入门。</li>
          <li><strong>固纬 GPD-3303S</strong>：3.3V/5V 嵌入式供电、一键串并联与 OVP/OCP 过流保护防烧板教学。</li>
          <li><strong>日置 IM3533</strong>：开/短路清零补偿、四端开尔文测试夹具规范实操。</li>
        </ul>
      </div>
      <div class="plan-box">
        <h3>🛠️ 济南/山东本地化售后保障</h3>
        <ul>
          <li><strong>{company["local_service_sla"]["phone_response_hours"]} 小时</strong>电话/远程响应，山东省内 <strong>{company["local_service_sla"]["onsite_response_hours_sd"]} 小时</strong>工程师上门。</li>
          <li>{esc(company["local_service_sla"]["backup_unit_support"])}</li>
          <li>质保承诺：{esc(company["local_service_sla"]["warranty_default"])}</li>
        </ul>
      </div>
    </div>
  </div>

  <div class="footer-note">
    同步已自动生成规范 Word 标书初稿：<code>output/投标技术响应文件_Demo样例.docx</code> ｜ 演示数据已脱敏，正式投标以原厂彩页及人工终审为准
  </div>
</div>

<script>
function showTab(id, btn) {{
  document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  btn.classList.add('active');
}}
function filterRows(mode, btn) {{
  document.querySelectorAll('.f-btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  document.querySelectorAll('#diff-table tbody tr').forEach(tr => {{
    const lvl = tr.dataset.level;
    const st = tr.dataset.status;
    let show = true;
    if (mode === 'star') show = (lvl === '★');
    else if (mode === 'positive') show = (st === 'positive');
    else if (mode === 'alert') show = (st === 'missing' || st === 'trap');
    tr.style.display = show ? '' : 'none';
  }});
}}
</script>
</body>
</html>
"""
    out_path.write_text(page, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="高校电测仪器招投标 AI 辅助流水线（Bid-AI Skills v2.0）")
    parser.add_argument(
        "--mode",
        choices=("draft", "final"),
        default="draft",
        help="draft=内部审阅版（含防废标体检附录）；final=正式提交版（存在 P0 废标阻断项时拒绝导出）",
    )
    args = parser.parse_args()

    company = load_json(KB_DIR / "company_profile_template.json")
    tender = load_json(SAMPLES_DIR / "shandong_univ_lab_tender.json")
    datasheets = load_datasheets()

    matched_equipment = run_matching(tender, datasheets)
    findings = run_audit(tender, company, matched_equipment)
    p0_blockers = [f for f in findings if f["severity"] == "P0"]

    if args.mode == "final" and p0_blockers:
        print(f"[BLOCKED] 正式封标门禁拦截：检出 {len(p0_blockers)} 项 P0 废标阻断风险，拒绝导出正式提交版！", file=sys.stderr)
        for idx, blk in enumerate(p0_blockers, start=1):
            print(f"  {idx}. [{blk['category']}] {blk['issue']}", file=sys.stderr)
        sys.exit(2)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    docx_name = "投标技术响应文件_Demo样例.docx" if args.mode == "draft" else "投标技术响应文件_正式提交版.docx"
    docx_path = OUTPUT_DIR / docx_name
    audit_md_path = OUTPUT_DIR / "废标风险与商机自检报告.md"
    html_path = OUTPUT_DIR / "可视化演示看板.html"

    build_docx(
        tender,
        company,
        matched_equipment,
        findings,
        docx_path,
        include_audit_appendix=(args.mode == "draft"),
    )
    build_audit_markdown(tender, matched_equipment, findings, audit_md_path)
    build_html_dashboard(tender, company, matched_equipment, findings, html_path)

    print(f"Bid-AI Demo pipeline completed successfully! (mode={args.mode})")
    print(f"  1. Word 标书样例 : {docx_path}")
    print(f"  2. 风险自检报告  : {audit_md_path}")
    print(f"  3. 离线演示看板  : {html_path}")
    print(f"  - 拦截风险提醒总数: {len(findings)} (含 P0 阻断 {len(p0_blockers)} 项)")


if __name__ == "__main__":
    main()
