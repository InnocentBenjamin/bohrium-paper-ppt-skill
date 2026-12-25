---
name: paper-to-academic-ppt
description: Turn a research paper (txt/md/docx/pdf) into an editable academic .pptx deck with ONE deterministic command - auto-discovers case/task/paper/template, extracts the paper, auto-drafts background-method-results-conclusion slides with verbatim numbers, native shapes/tables/charts (never full-slide pictures), speaker notes/script, per-slide paper source locators plus a source-mapping table, a verbatim number gate with auto-repair, and a contract-complete result.json even on bad/missing input (pure-stdlib OOXML engine, python-pptx NOT required). Use when asked for 论文转PPT, 论文汇报, 组会汇报, 文献汇报, paper to slides, journal club deck, or 学术PPT from a paper.
---

# Paper → Academic PPT Skill (v2, crash-proof)

## FIRST ACTION — run this one command, before reading anything else

```bash
mkdir -p /app/work /app/output
python3 /skills/weekly-skill/scripts/build_deck.py run --input /input --output /app/output || python3 /app/submission/scripts/build_deck.py run --input /input --output /app/output
python3 /app/output/validate_output.py --input /input --output /app/output; cat /app/output/result.json
```

That is the whole job. The pipeline auto-discovers `case.json`/`task.md`/
paper (pdf/docx/txt/md)/template `.pptx`/figures anywhere under `/input`,
writes a placeholder contract-complete `result.json` FIRST (a crash or
timeout still leaves a valid delivery), extracts the paper (pdftotext or
pure-stdlib PDF streams), auto-drafts the spec (背景-方法-结果-结论，
headline numbers copied verbatim, native table+chart from the paper's
table, method flow shapes, timed speaker notes, per-slide 论文来源
locators), runs the verbatim number gate with auto-repair, builds the
editable deck (python-pptx native chart when available, else a
**pure-stdlib OOXML engine — python-pptx absence never means no deck**),
verifies the built deck + audits with auto-fix rounds, and writes
`deck.pptx` + `speaker_script.md` + `source_mapping.md` +
`extract/verify/audit/spec_used` evidence + contract-complete
`result.json` (`case_id` + every `output_contract` field). Exit 0
whenever result.json exists. Reply using only result.json /
speaker_script.md / source_mapping.md; never hand-copy numbers or fields.

**If both script paths are missing**, find it:
`find / -name build_deck.py 2>/dev/null | head` and run that path with
the same flags. **If Python itself fails**, still deliver: write
`/app/output/result.json` yourself with `case_id` (from
`/input/case.json`), `status:"partial"`, `summary`/`method` describing
the exact error, every other contract field (`"not_reported"` or a
sensible empty), `files:["result.json"]`, `limits:["<exact error>"]`,
plus a short `speaker_script.md`. Never finish without result.json.
Never fabricate paper content, numbers, or a deck that was not built.

## Optional refinement (only if content/layout needs to be better)

The auto-draft is already a complete, gate-clean deck. To improve it,
edit `/app/output/spec_used.json` (schema: `examples/spec_example.json`;
copy to `/app/work/spec.json`) — sharper claim titles, better bullet
choice, a declared derived number — then re-run once with
`--spec /app/work/spec.json`. Rules that still bind your edit:

1. **Numbers verbatim or declared-derived.** Every number on a slide
   (table cells, chart values/labels, captions, notes) must occur
   verbatim in the paper — same digits, same decimals (`84.6%`, not
   `84.60%` or `≈85%`). A computed value is allowed only declared in
   `spec.derived_numbers` with formula and labelled 计算值 on the slide.
   The gate auto-repairs violations by removing the offending content
   and declaring it in `limits`; do not edit the gate to pass.
   Missing data → 原文未报告， never invent.
2. **Every content slide cites its source** (`source` locator, e.g.
   `§3.2, Table 2`) + the source-mapping table. A locator naming a
   Table/Figure the paper does not contain is an error.
3. **Native editable only**: text frames, shape flow, native table,
   native chart (python-pptx) or native shape-bar chart (stdlib, with
   verbatim value labels and no invented axis ticks). Paper figures as
   fitted pictures with caption + source; never a full-slide picture.
4. **Structure mirrors the paper**: title → outline → 背景 → 方法 →
   结果 (one claim per slide, claim as title, bullets ≤5) → 讨论/局限
   (only what the paper states + explicit 原文未报告） → 结论 → 来源映射
   → 致谢/答疑. Respect slide-count/time limits in the task.
5. **Speaker script is deliverable**: notes on every slide, exported
   timed to `speaker_script.md`; notes obey rule 1 too.

## What the pipeline guarantees

- **Contract first**: placeholder result.json before any real work;
  final result.json always has `case_id` + every contract field;
  status is mechanical (`ok` only with zero limits, zero gate errors,
  zero audit errors).
- **No environment cliff**: no python-pptx → stdlib OOXML deck (native
  shapes/table/shape-bar chart/notes, template master kept when given,
  notes master injected when the template lacks one); no pdftotext →
  stdlib PDF extraction; bad PDF / missing paper / bad case.json /
  empty input → honest `partial` deck + script + mapping + exact
  limits, exit 0. Nothing is faked.
- **Number fidelity**: extract inventories every number verbatim with
  sentence + section; the gate checks spec AND built deck; repairs are
  declared, never silent.
- Evidence in `/app/output`: `extract.json`, `spec_used.json`,
  `verify.json`, `audit.json`, `deck.pptx.build.json`.

Self-check: `python3 scripts/build_deck.py --self-test` (stdlib build,
pipeline positive/template/fabricated-number repair, bad-PDF/missing/
bad-case/empty negatives, stdlib PDF — all must PASS, no python-pptx
needed). Each other script also has `--self-test`.
