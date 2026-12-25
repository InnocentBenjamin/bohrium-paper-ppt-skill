# Paper → Academic PPT Skill

把论文转成可编辑学术汇报 PPT：背景-方法-结果-结论结构，原生形状流程图/
表格/图表（不整页贴图），每页讲稿备注 + 计时讲稿，每页论文来源定位 +
来源映射表，且所有数字经逐字核对门禁（原文没有的数字过不了关，计算值
须声明公式并标注）。玻尔挑战赛北化分站第二期「论文转学术 PPT」。

## Quick start

```bash
python3 scripts/extract_paper.py examples/paper_example.txt --out extract.json
python3 scripts/verify_numbers.py --paper examples/paper_example.txt \
  --spec examples/spec_example.json --extract extract.json
python3 scripts/build_deck.py --spec examples/spec_example.json --out deck.pptx
python3 scripts/verify_numbers.py --paper examples/paper_example.txt \
  --spec examples/spec_example.json --deck deck.pptx
python3 scripts/audit_pptx.py deck.pptx --spec examples/spec_example.json
python3 scripts/validate_output.py --output-dir .
```

extract/verify/audit/validate are stdlib-only; build uses python-pptx
(declared `partial` fallback if unavailable). See SKILL.md for the
full contract, hard rules, and deliverables checklist.
