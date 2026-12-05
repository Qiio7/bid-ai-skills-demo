#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Bid-AI Skills 自动化回归校验脚本（validate_outputs.py）
校验内容：
  1. Skills 套件结构完整（YAML Frontmatter、引用的 references/ 与 scripts/ 真实存在）
  2. 规格书知识库 JSON Schema 与页码溯源完整性
  3. --mode draft 正常产出 Word / Markdown / HTML 且关键防幻觉与 P0 拦截项无漏检
  4. --mode final 在存在 P0 阻断项时必须强制拦截（返回非 0 退出码）
"""

from __future__ import annotations

import json
import re
import subprocess
import sys
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
SKILLS_DIR = ROOT / "skills"
KB_DIR = ROOT / "knowledge_base"
OUTPUT_DIR = ROOT / "output"
PIPELINE = ROOT / "scripts" / "run_bid_pipeline.py"


def check(condition: bool, msg: str) -> None:
    if not condition:
        print(f"[FAIL] {msg}", file=sys.stderr)
        sys.exit(1)
    print(f"[PASS] {msg}")


def validate_skills() -> None:
    global_rules = SKILLS_DIR / "00-global-rules.md"
    check(global_rules.exists() and global_rules.stat().st_size > 1500, "全局红线规范 00-global-rules.md 完整")

    expected_skills = [
        "01-tender-extract",
        "02-spec-match-diff",
        "03-service-plan-gen",
        "04-bid-risk-audit",
        "05-docx-render",
    ]
    for folder in expected_skills:
        skill_md = SKILLS_DIR / folder / "SKILL.md"
        check(skill_md.exists(), f"Skill 存在: {folder}/SKILL.md")
        text = skill_md.read_text(encoding="utf-8")
        check(text.startswith("---"), f"{folder}/SKILL.md 含 YAML Frontmatter")
        for key in ("name:", "description:", "version:"):
            check(key in text[:600], f"{folder}/SKILL.md Frontmatter 含 {key}")
        check(len(text) > 1500, f"{folder}/SKILL.md 具备完整工程 SOP 深度（{len(text)} 字符）")

        # 校验 frontmatter 中声明的依赖与参考文件路径全部真实存在
        fm_match = re.match(r"^---\s*\n(.*?)\n---", text, re.S)
        check(fm_match is not None, f"{folder}/SKILL.md Frontmatter 闭合正常")
        for rel in re.findall(r"^\s*-\s+([./\w\-]+\.(?:md|py|json))\s*$", fm_match.group(1), re.M):
            resolved = (skill_md.parent / rel).resolve()
            check(resolved.exists(), f"{folder} 引用文件存在: {rel}")


def validate_knowledge_base() -> None:
    ds_files = list((KB_DIR / "datasheets").glob("*.json"))
    check(len(ds_files) >= 3, f"规格书切片数量达标（共 {len(ds_files)} 份）")
    for p in ds_files:
        data = json.loads(p.read_text(encoding="utf-8"))
        for k in ("model_id", "brand", "model_name", "datasheet_ref", "specs"):
            check(k in data and data[k], f"{p.name} 包含必填字段 {k}")
        for spec_name, spec_obj in data["specs"].items():
            check("text" in spec_obj and "page" in spec_obj, f"{p.name}::{spec_name} 包含彩页页码溯源")


def validate_pipeline_and_gate() -> None:
    # 1. 验证 draft 模式正常产出
    res_draft = subprocess.run([sys.executable, str(PIPELINE), "--mode", "draft"], capture_output=True, text=True)
    check(res_draft.returncode == 0, "流水线 --mode draft 运行成功")

    docx_path = OUTPUT_DIR / "投标技术响应文件_Demo样例.docx"
    audit_path = OUTPUT_DIR / "废标风险与商机自检报告.md"
    html_path = OUTPUT_DIR / "可视化演示看板.html"
    check(docx_path.exists() and audit_path.exists() and html_path.exists(), "三份交付物全部生成")

    doc = Document(str(docx_path))
    check(len(doc.tables) == 8, f"Word 标书表格结构完整（8 张表，实际 {len(doc.tables)} 张）")

    audit_text = audit_path.read_text(encoding="utf-8")
    check("¥1,000 差额" in audit_text, "Audit 成功拦截报价差额 P0 风险")
    check("山东XX大学" in audit_text and "B包" in audit_text, "Audit 成功拦截历史学校名与串包残留 P0 风险")
    check("200 MHz" in audit_text and "选件" in audit_text, "Audit 成功触发 R&S 200MHz License 选件防漏报预警")
    check("待人工核对" in audit_text and "省级计量" in audit_text, "防幻觉机制成功拦截未收录的省级计量证书项")

    # 2. 验证 final 模式硬门禁（存在 P0 时必须拒绝导出）
    res_final = subprocess.run([sys.executable, str(PIPELINE), "--mode", "final"], capture_output=True, text=True)
    check(res_final.returncode == 2, "流水线 --mode final 硬门禁生效（存在 P0 风险时拒绝导出并返回码 2）")
    check("拒绝导出正式提交版" in res_final.stderr, "门禁输出清晰拦截原因")


def main() -> None:
    print("=== Bid-AI Skills v2.0 自动化质检开始 ===")
    validate_skills()
    validate_knowledge_base()
    validate_pipeline_and_gate()
    print("=== 全部校验项 PASS！ ===")


if __name__ == "__main__":
    main()
