# Paper → Academic PPT Skill (v2.3, baseline + mandatory refinement + filled layout + real-paper text forms)

把论文转成可编辑学术汇报 PPT：**两阶段**——先一条命令全管线建防崩基线，再由 agent 必须精修 spec（claim 标题、一页一结论、短要点、方法流程按原文顺序、口语化讲稿）后一条命令重跑；自动起草只是安全脚手架、不是交付物（v2 教训：一条命令包办使 agent 不再精修，抽句拼凑 deck 掉分）。管线——自动发现
case/task/论文/模板，先写契约完整的占位 `result.json`，抽取论文
（txt/md/docx/pdf，pdftotext 或纯 stdlib PDF 解析），自动起草
背景-方法-结果-结论 spec（核心数字逐字复制、原文表转原生表格+图表、
方法流程形状、计时讲稿备注、每页论文来源定位），数字逐字门禁
自动修复违规内容，生成原生可编辑 pptx（有 python-pptx 用原生图表，
没有则纯 stdlib OOXML 引擎：原生形状/表格/形状条形图/讲稿备注，
绝不因缺库交不出 deck），再对成品验数字+审计自动修复，最后写
契约完整的 `result.json`。坏 PDF/缺文件/坏 case.json/空输入也
诚实降级 `partial` 并 exit 0，绝不编造论文内容。玻尔挑战赛
北化分站第二期「论文转学术 PPT」。

## Quick start

```bash
# 阶段1：一条命令建防崩基线（随后必须精修，见 SKILL.md）
python3 scripts/build_deck.py run --input /input --output /app/output
python3 /app/output/validate_output.py --input /input --output /app/output

# 必须精修：改 spec 后重跑（论文可读时不可跳过）
python3 scripts/build_deck.py run --input /input --output /app/output \
  --spec /app/work/spec.json

# 自检（正例+负例，无需 python-pptx）
python3 scripts/build_deck.py --self-test
```

单步工具仍可用：`extract_paper.py`（章节/数字清单）、
`verify_numbers.py`（数字逐字门禁）、`build_deck.py --spec … --out …`
（双引擎建 deck，`--engine stdlib` 或 `PAPER_PPT_FORCE_STDLIB=1`
模拟缺 python-pptx）、`audit_pptx.py`、`validate_output.py`。
v2.3 定点修真实论文文本形态（v2.2 版式合成得 67）：章节分类补
前言/序言、裸「实验/试验」、Experimental 标题（实验结果仍归结果），
行内「摘要：…」识别为摘要，期刊页眉行（DOI/ISSN/年-卷-页）不再冒充
论文标题，无可分类方法章节时方法页声明原文未报告而非空白；数字门禁
把区间连字符/en-dash、Unicode 负号、全角数字/百分号折叠为等价 token，
改写 250-300 为 250–300 不再误报删要点，编造数字任何字形仍被修复剔除。
v2.2 定点修版式天花板（v1 69 / v2 61 / v2.1 两阶段精修只回 69）：
要点渲染为撑满页面主体的原生卡片（提纲 2 列卡片网格、单条结论居中
面板）、表/图/flow 按剩余高度放大、方法 flow ≤6 步单行且不压页脚、
标题页信息面板——精修文本不再被上堆下空的版式封顶。全部 stdlib；
python-pptx 仅为可选增强（原生图表）。见 SKILL.md。
