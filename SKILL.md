---
name: paper-to-academic-ppt
description: Turn a research paper (txt/md/docx/pdf text) into an editable academic .pptx deck - background-method-results-conclusion structure, native shapes/tables/charts (never full-slide pictures), speaker notes/script per slide, per-slide paper source locators plus a source-mapping table, and a verbatim number gate proving every number on the slides occurs in the paper. Use when asked for 论文转PPT, 论文汇报, 组会汇报, 文献汇报, paper to slides, journal club deck, or 学术PPT from a paper.
---

# Paper → Academic PPT Skill (v1)

> **Execution contract first**: input `/input/case.json` + `/input/task.md`;
> work in `/app/work`; deliver to `/app/output`. Minimum complete delivery
> per case = editable `.pptx` + `speaker_script.md` + `source_mapping.md`
> + number-verification + audit results + `result.json`. Exact sequence in
> "Harbor execution contract"; if anything conflicts, that contract wins.

Goal: a deck a presenter can actually defend — every claim traceable to a
paper section/table/figure, every number verbatim from the paper, data as
native editable tables/charts, and a timed speaker script in the notes.

## Hard rules (never break)

1. **Numbers are verbatim or declared-derived.** Every number on a slide
   (incl. table cells, chart values, captions, notes) must occur verbatim
   in the paper text — same digits, same decimals (`84.6%`, not `84.60%`
   or `≈85%`). A computed value (difference, ratio) is allowed only when
   declared in `spec.derived_numbers` with its formula and labelled
   计算值 on the slide. `verify_numbers.py` is the gate; fix the deck,
   never edit the gate. Missing data → say 原文未报告， never invent.
2. **Every content slide cites its source.** `source` locator on the slide
   (论文来源：§3.2, Table 2) + per-bullet sources where bullets mix
   sections + a source-mapping table (slide ↔ paper). A locator naming a
   Table/Figure the paper does not contain is an error.
3. **Native editable only.** Text in text frames, method as native
   shape flow, data as native table and/or native chart with editable
   data. Paper figures may be fitted pictures with caption + source;
   never render a slide, table, or chart as a full-slide picture.
4. **Structure mirrors the paper**: title → outline → 背景 (problem/gap) →
   方法 (flow + key conditions) → 结果 (one claim per slide, table/chart
   evidence) → 讨论/局限 (only what the paper states, plus explicitly
   "原文未报告" items) → 结论 → 来源映射 → 致谢/答疑. Respect any
   slide-count/time limit in the task; default 9–12 slides.
5. **One claim per results slide**, title = the claim (not "实验结果"),
   bullets ≤5, each bullet one fact with its number verbatim. Long text
   shrink-to-fit with a floor (12pt body); still overflowing → split the
   slide or shorten, declared in the build log.
6. **Speaker script is part of the deliverable**: notes on every slide
   (what to say, transition, anticipated question), exported to
   `speaker_script.md` with per-slide timing. Notes obey rule 1 too.
7. **Audit + verify before delivery.** Run `verify_numbers.py` (with
   `--deck`) and `audit_pptx.py`; fix errors at the source. Then
   `validate_output.py`; its status recommendation is binding.
8. **Honest degradation.** No `python-pptx` → deliver spec + script +
   mapping, report `partial`, never fake a `.pptx`. PDF without
   `pdftotext` → ask for text / declare the limit. Check
   `environment/resources.yaml` first for preinstalled tools.

## Harbor execution contract

- Submission entry `/app/submission/SKILL.md`, mounted at
  `/skills/weekly-skill`; input `/input/case.json` + `/input/task.md`
  (paper/template paths inside), work `/app/work`, output `/app/output`
  with `result.json` containing `case_id` and **every** `output_contract`
  field. Budget: 64 model requests / 900 s / 16384 tokens per response.
  Resources ≤50 text files, ≤500KB each, ≤2MB total.
- Sequence (one command per step, no hand transcription of numbers):
  1. `python3 scripts/extract_paper.py <paper> --out /app/work/extract.json`
     → sections classified 背景/方法/结果/结论， every number verbatim with
     sentence + section, captions, markdown tables, suggested outline.
     Read this, not the raw paper, when drafting; copy numbers from it.
  2. Write `/app/work/spec.json` (schema in `examples/spec_example.json`):
     one entry per slide with `kind`, claim title, bullets (each with
     `source`), `table`/`chart`/`flow` from extracted data, `notes`,
     `timing_sec`; declare any computed number in `derived_numbers`.
     If the task gives a template `.pptx`, pass it in step 4 — its
     master/theme/background are kept.
  3. `python3 scripts/verify_numbers.py --paper <paper> --spec /app/work/spec.json --extract /app/work/extract.json --out /app/output/verify.json`
     → fix every error (fabricated/reformatted number, missing source)
     before building.
  4. `python3 scripts/build_deck.py --spec /app/work/spec.json --out /app/output/deck.pptx [--template T.pptx]`
     → also writes `speaker_script.md` + `source_mapping.md` beside it.
  5. `python3 scripts/verify_numbers.py --paper <paper> --spec /app/work/spec.json --deck /app/output/deck.pptx --out /app/output/verify.json`
     and `python3 scripts/audit_pptx.py /app/output/deck.pptx --spec /app/work/spec.json --out /app/output/audit.json`
     → fix errors, re-run 4–5 until clean or declare remainder in `limits`.
  6. Write `result.json` from `examples/result_template.json`: copy
     `case_id`, fill every contract field, embed verify + audit summaries
     and the source mapping, honest `limits`.
  7. `python3 scripts/validate_output.py --output-dir /app/output --case /input/case.json`
     → adopt its status (`ok|partial|failed`) verbatim.

## Method notes

- **Drafting from extract.json**: background = problem + gap sentences;
  method = flow steps (label + verbatim condition) + evaluation setup;
  results = pick the paper's headline table/figure, rebuild it as native
  table + chart from the extracted values (never screenshot it);
  conclusion = author's claims, attributed （作者认为…), not upgraded.
- **Chart choice**: comparison of groups → `column`; ranking → `bar`;
  trend over time/dose → `line`. Chart values are paper numbers, checked
  by the gate; axis unit from the paper, in `chart.unit`.
- **Timing**: ~60–90 s per content slide; set `timing_sec` to the task's
  talk length and trim bullets, not font size, to fit.
- **CJK fonts**: style block sets latin + east-asian typeface together;
  default Microsoft YaHei, swap in `spec.style` if the template dictates.

## Deliverables checklist (per case)

- [ ] `deck.pptx` — native editable, source line + page number per slide
- [ ] `speaker_script.md` — timed script (also in slide notes)
- [ ] `source_mapping.md` — slide ↔ paper section/table/figure table
- [ ] `verify.json` — verbatim number gate, errors = 0
- [ ] `audit.json` — residue/overflow/editability/notes/structure, errors = 0
- [ ] `result.json` — case_id + all contract fields + honest limits/status
