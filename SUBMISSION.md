# SUBMISSION — 论文转学术 PPT (ppt-c7b80f0d) v2.2 定点修复

## 好任务
把论文变成能站得住的汇报：背景-方法-结果-结论结构、原生可编辑
形状/表格/图表、每页讲稿与论文来源定位，且每个数字都能回到原文
逐字核对——解决文献汇报最常见的"数字记错/来源说不清/整页截图
改不动"。v2 针对 v1 得分 69 防崩（缺 python-pptx/pdftotext、轮次有限时七步手工
序列易中途崩掉），但 v2 得 61：一条命令包办+精修仅 Optional 使 agent
停在自动起草的抽句拼凑 deck（通用标题、结果全挤一页、方法 flow 按
关键词分数排序致顺序错乱），不如 agent 自己著述。v2.1 单一假设定点
修复、不加新功能：管线降为防崩基线（先跑、备份），随后 agent 必须
精修 spec 再重跑并与基线对比、变差则还原；自动起草选句/flow 改为
按原文顺序输出。v2.1 得 69、只回到 v1：精修修好了文本，渲染版式
仍是天花板——实测每页内容只占上 1/3、下半页空白，提纲/结论纯
bullet 无视觉锚点，结果表+图小且靠上，方法 flow 5 步折两行大框压
页脚。v2.2 单一假设定点只改版式合成一处（双引擎镜像）：要点卡片化
撑满页面主体（提纲 2 列网格、单条结论居中面板、字号随条数放大），
有图页要点只占估算高度、表/图/flow 放大到剩余高度，flow ≤6 步单行
适配不压页脚，标题页加信息面板；内容、门禁、两阶段流程不动。

## 好作品
一条命令全管线 `build_deck.py run --input /input --output /app/output`：
占位契约完整 result.json 先写（崩溃/超时仍有交付）→ 自动发现
case/task/论文/模板/原图 → extract（stdlib 解析 txt/md/docx/pdf，
pdftotext 缺失时纯 stdlib PDF 流抽取；章节分类、数字逐字清单含
原句与章节、图表题注、markdown 表）→ 自动起草 spec（核心结果句
优先、背景/方法/结论逐字句、原文表转原生表+图、方法流程形状、
计时讲稿、来源定位；agent 必须精修 spec_used.json 后一条命令重跑、与基线对比）
→ 数字逐字门禁+自动修复（编造/改写数字的内容被剔除并在 limits
声明，门禁本身不放宽，计算值须声明公式并标注）→ 双引擎建 deck
（python-pptx 原生图表；缺失/失败自动切纯 stdlib OOXML 引擎：
原生形状/表格/形状条形图带逐字数值标签/讲稿备注，套模板母版，
模板缺 notes master 时注入）→ 成品数字复验+audit 自动修复轮 →
deck.pptx + speaker_script.md + source_mapping.md + extract/verify/
audit/spec_used 证据 + 契约完整 result.json（case_id+全部
output_contract 字段，status 机械判定）。SKILL.md 强指令：第一动作一条命令建基线，第二阶段必须精修、
论文可读时不可跳过。

## 好效果
自检全过（本机无 python-pptx，正好验证兜底路径）：spec 示例
stdlib 建 9 页 audit errors=0、原生表格+形状条形图+讲稿覆盖 1.0、
成品数字门禁干净；管线正例（中文合成论文）status=ok、9 页、
检查 51 个数字错误 0、核心结果 84.6% 逐字进 summary；模板+论文
套母版 audit 干净；英文 docx 论文 status=ok；spec 混入编造
99.9% 被门禁修复剔除并声明、成品无此数；负例坏 PDF/缺论文/
坏 case.json（salvage case_id）/空输入全部 partial+limits、
契约完整 result+deck+讲稿仍交付、exit 0；合成 born-digital PDF
纯 stdlib 抽取成功。未在平台真实三案例运行，如实标注；扫描版
PDF/无 ToUnicode 的 CJK 子集字体抽取低产时声明限制，绝不冒充
已生成或编造原文数据。
