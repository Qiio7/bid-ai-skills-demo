---
name: docx-render
description: 调用 Python (python-docx) 自动化渲染引擎，将结构化解析结果、防幻觉技术偏离表、高校定制方案与风险体检报告输出为规范 Word (.docx) 标书文档、Markdown 审计报告与离线交互 HTML 演示看板，并在 --mode final 下强制执行 P0 废标阻断门禁。
version: 2.0.0
depends_on:
  - ../00-global-rules.md
  - ../04-bid-risk-audit/SKILL.md
scripts:
  - ../../scripts/run_bid_pipeline.py
  - ../../scripts/validate_outputs.py
---

# Step 5：标准化 Word 标书渲染与封标门禁（Render）

## 一、 CLI 运行规范与双模式门禁

```bash
# 1. 内部审阅草稿模式（默认）：保留“第五章 内部防废标红灯体检附录”，用于销售/商务内部排雷
python scripts/run_bid_pipeline.py --mode draft

# 2. 正式提交封标模式（硬门禁）：
#    - 若 Audit 检出任意 P0 阻断风险，脚本直接返回非 0 退出码并拒绝导出正式版！
#    - 仅当 P0 == 0 时放行，自动剔除“第五章 内部审阅附录”与封面草稿字样
python scripts/run_bid_pipeline.py --mode final

# 3. 自动化流水线质检（校验 Skills、知识库 Schema 与成品文件完整性）
python scripts/validate_outputs.py
```

---

## 二、 Word (`.docx`) 视觉与排版工程规范

| 元素 | 规范标准 | 工程实现要点 |
|---|---|---|
| 页面边距 | 上 2.2cm / 下 2.0cm / 左 2.0cm / 右 2.0cm | `section.different_first_page_header_footer = True`（封面隐藏页眉页脚） |
| 字体体系 | 标题：`微软雅黑` 加粗；正文/表格：`宋体`（显式写入 `w:eastAsia` 防止跨机乱码） | 正文 10.5pt、1.25 倍行距；宽表 8.5pt 紧凑防撑爆 |
| 表格跨页保护 | 所有表格首行强制重复表头、单行禁止跨页撕裂 | 注入 OOXML `<w:tblHeader/>` 与 `<w:cantSplit/>` |
| 状态色语义 | 表头深商务蓝 `#1F4E79`；`正偏离` 浅绿 `#E8F5E9`；`待核对/负偏离` 浅红 `#FFEBEE`；`控标预警` 琥珀 `#FFF8E1` | 一秒区分亮点与红灯区，便于副总与评标专家快速扫读 |
| 页眉页脚 | 页眉右对齐写入 `项目名称 \| 项目编号`；页脚居中插入动态 `PAGE / NUMPAGES` 域 | 避免手工填页码导致增删内容后错页 |

---

## 三、 双形态交付物说明
1. **`output/投标技术响应文件_Demo样例.docx`**：面向商务封标与打印审阅的标准 Word 文件。
2. **`output/废标风险与商机自检报告.md`**：面向销售/商务内部复盘的结构化文本报告。
3. **`output/可视化演示看板.html`**：零外部 CDN 依赖的单文件离线网页，支持筛选 `★ 废标项` / `正偏离` / `需人工核对与控标预警`，适合会议室投屏、笔记本或平板现场演示。
