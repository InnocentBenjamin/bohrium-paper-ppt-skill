# SUBMISSION — 论文转学术 PPT (ppt-c7b80f0d) v2 防崩改版

## 好任务
把论文变成能站得住的汇报：背景-方法-结果-结论结构、原生可编辑
形状/表格/图表、每页讲稿与论文来源定位，且每个数字都能回到原文
逐字核对——解决文献汇报最常见的"数字记错/来源说不清/整页截图
改不动"。v2 针对 v1 得分 69 的教训防崩：隐藏案例环境可能缺
python-pptx/pdftotext、agent 轮次有限，七步手工序列太容易中途
崩掉或交不出契约完整的 result.json。

## 好作品
一条命令全管线 `build_deck.py run --input /input --output /app/output`：
占位契约完整 result.json 先写（崩溃/超时仍有交付）→ 自动发现
case/task/论文/模板/原图 → extract（stdlib 解析 txt/md/docx/pdf，
pdftotext 缺失时纯 stdlib PDF 流抽取；章节分类、数字逐字清单含
原句与章节、图表题注、markdown 表）→ 自动起草 spec（核心结果句
优先、背景/方法/结论逐字句、原文表转原生表+图、方法流程形状、
计时讲稿、来源定位；agent 可改 spec_used.json 精修后一条命令重跑）
→ 数字逐字门禁+自动修复（编造/改写数字的内容被剔除并在 limits
声明，门禁本身不放宽，计算值须声明公式并标注）→ 双引擎建 deck
（python-pptx 原生图表；缺失/失败自动切纯 stdlib OOXML 引擎：
原生形状/表格/形状条形图带逐字数值标签/讲稿备注，套模板母版，
模板缺 notes master 时注入）→ 成品数字复验+audit 自动修复轮 →
deck.pptx + speaker_script.md + source_mapping.md + extract/verify/
audit/spec_used 证据 + 契约完整 result.json（case_id+全部
output_contract 字段，status 机械判定）。SKILL.md 极简强指令：
第一动作就是那一条命令。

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
