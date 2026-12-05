# 高校电测仪器招投标 AI 辅助提效 Demo（Bid-AI Skills Suite）

> 面向测试测量仪器仪表（高校实验室采购场景）的 **AI Skills 规则套件 + 确定性偏离比对 + 防废标自检 + Word 标书一键排版** 最小可行原型（MVP）。

---

## 一、 为什么做这个工具？（销售工程师视角）

在高校电子信息、自动化、测控类实验室的仪器采购项目中，销售工程师往往面临两大痛点：
1. **案头工作耗时长**：一份几十页的政府采购招标文件，逐条核对示波器、直流电源、LCR 电桥等仪器参数并手填《技术偏离表》，极易占用大量拜访老师与项目跟进时间。
2. **低级失误成本极高**：漏看一条 `★` 实质性条款、AI 幻觉瞎编一个指标、或者复制历史标书时漏改学校名称/总价大写，都可能导致直接废标。

本 Demo 坚持 **“人机协同（Human-in-the-loop）”** 原则：
- **AI 承担 80% 繁重初筛与起草工作**：条款提取、分级高亮、规格比对、初稿排版、红灯体检；
- **人把关 20% 关键签字与决策**：严禁 AI 编造参数，知识库查不到的指标强制标注 `[待人工核对原厂彩页]`，敏感底价与真实资质支持脱敏/本地隔离运行。

---

## 二、 核心架构（5 步闭环 Skills）

```mermaid
flowchart LR
    A["招标文件输入"] --> S1["Step 1: 条款解析与控标预警\n(01-tender-extract)"]
    KB["私有知识库\n公司标准库 + 代理仪器规格书"] --> S2
    R["全局红线规则\n防幻觉 / ★▲分级 / 保密边界"] -.-> S1
    R -.-> S2
    R -.-> S4
    S1 --> S2["Step 2: 技术偏离表自动比对\n(02-spec-match-diff)"]
    S2 --> S3["Step 3: 高校实施与培训定制\n(03-service-plan-gen)"]
    S3 --> S4["Step 4: 评标专家视角防废标体检\n(04-bid-risk-audit)"]
    S4 --> S5["Step 5: 一键渲染 Word 标书 & 看板\n(05-docx-render)"]
```

| 模块路径 | 功能说明 | 核心风控 / 销售亮点 |
|---|---|---|
| `skills/00-global-rules.md` | 全局防幻觉与数据安全总宪章（v2.0） | 7 条不可突破红线 + **电测仪器 6 大参数文字游戏/工况陷阱对照表** |
| `skills/01-tender-extract/` | 招标文件解析与商机预警 + `references/trap_patterns.md` | 5 阶段提取 SOP、`★`/`▲`/普通分级、**6 大控标陷阱与销售破局话术库** |
| `skills/02-spec-match-diff/` | 规格书比对与防幻觉偏离表 + `references/unit_conversion_rules.md` | 6 步决策树、量纲工况归一化、Few-Shot 防幻觉校准、选件成本预警 |
| `skills/03-service-plan-gen/` | 高校实验室定制化实施与培训方案 | 院系课程→仪器实操映射矩阵、去套话禁词表、防越权商务占位符 |
| `skills/04-bid-risk-audit/` | 评标专家视角防废标体检 + `references/disqualification_checklist.md` | 6 大审计维度 + **政府采购高频废标 20 条真实避坑 Checklist** |
| `skills/05-docx-render/` | 标准化 Word 渲染与 `--mode final` 硬门禁 | 存在 P0 废标风险时强制拒绝导出正式版 + 自动化校验脚本 `validate_outputs.py` |

---

## 三、 快速运行（一键生成成品）

```bash
# 1. 安装依赖（仅需 python-docx）
pip install python-docx

# 2. 运行内部审阅草稿模式（含防废标红灯体检附录）
python scripts/run_bid_pipeline.py --mode draft

# 3. 测试正式提交封标硬门禁（若存在 P0 废标风险将直接阻断退出）
python scripts/run_bid_pipeline.py --mode final

# 4. 运行自动化回归校验（检查 Skills Frontmatter、知识库溯源、门禁与成品）
python scripts/validate_outputs.py
```

运行后将在 `output/` 目录生成 3 份可直接演示的文件：
1. `output/投标技术响应文件_Demo样例.docx` —— 排版规范的 Word 投标技术响应文档（可直接打印或 Word 打开审阅）。
2. `output/废标风险与商机自检报告.md` —— 模拟评标专家 + 销售视角输出的风险体检报告。
3. `output/可视化演示看板.html` —— 零依赖离线网页，双击浏览器即可向团队/客户直观演示全流程效果。

---

## 四、 免责与边界声明
- 本仓库中涉及的公司资质、案例及报价均为**脱敏示例占位模板**，不包含任何企业真实商业机密。
- 仪器参数切片参考各品牌公开资料整理，仅用于流程演示；**正式投标前必须以原厂最新正式彩页（Datasheet）及书面确认函为准**。
