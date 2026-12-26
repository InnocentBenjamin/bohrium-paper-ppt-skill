---
name: paper-to-academic-ppt
description: Turn a research paper (txt/md/docx/pdf) into an editable academic .pptx deck in two phases - FIRST one deterministic command builds a crash-proof baseline (auto-discovers case/task/paper/template, placeholder contract-complete result.json, extracts the paper, auto-drafts background-method-results-conclusion slides with verbatim numbers, native shapes/tables/charts never full-slide pictures, speaker notes, per-slide paper source locators, verbatim number gate with auto-repair, pure-stdlib OOXML engine so python-pptx is NOT required), THEN you MUST refine the auto-drafted spec yourself (claim titles, one claim per results slide, short bullets, method flow in paper order, spoken speaker script) and re-run once with --spec. The auto-draft is a safety scaffold, not the deliverable. Use when asked for 论文转PPT, 论文汇报, 组会汇报, 文献汇报, paper to slides, journal club deck, or 学术PPT from a paper.
---

# Paper → Academic PPT Skill (v2.3, baseline + mandatory refinement + filled layout + real-paper text forms)

## Phase 1 — run this one command FIRST, before reading anything else

```bash
mkdir -p /app/work /app/output
python3 /skills/weekly-skill/scripts/build_deck.py run --input /input --output /app/output || python3 /app/submission/scripts/build_deck.py run --input /input --output /app/output
cp -r /app/output /app/work/baseline
cat /app/output/result.json
```

This guarantees a delivery no matter what happens later: the pipeline
auto-discovers `case.json`/`task.md`/paper (pdf/docx/txt/md)/template
`.pptx`/figures anywhere under `/input`, writes a placeholder
contract-complete `result.json` FIRST, extracts the paper (pdftotext or
pure-stdlib PDF streams), auto-drafts the spec, runs the verbatim
number gate with auto-repair, builds the editable deck (python-pptx
native chart when available, else a **pure-stdlib OOXML engine —
python-pptx absence never means no deck**), verifies + audits with
auto-fix rounds, and writes `deck.pptx` + `speaker_script.md` +
`source_mapping.md` + `extract/verify/audit/spec_used` evidence +
contract-complete `result.json`. Exit 0 whenever result.json exists.

**If both script paths are missing**, find it:
`find / -name build_deck.py 2>/dev/null | head` and run that path with
the same flags (remember the path that worked — Phase 2 reuses it).
**If Python itself fails**, still deliver: write
`/app/output/result.json` yourself with `case_id` (from
`/input/case.json`), `status:"partial"`, `summary`/`method` describing
the exact error, every other contract field (`"not_reported"` or a
sensible empty), `files:["result.json"]`, `limits:["<exact error>"]`,
plus a short `speaker_script.md`. Never finish without result.json.
Never fabricate paper content, numbers, or a deck that was not built.

## Phase 2 — MANDATORY refinement (the actual quality work)

**Do not stop after Phase 1 when the paper was readable.** The
auto-draft is extractive scaffolding: generic titles, bullets that are
truncated verbatim sentences, all results crammed on one slide with
table+chart, notes that just concatenate bullets. Delivering it
unrefined is the known failure mode of this skill — a deck you author
yourself from the paper beats it. Your judgment is the product; the
pipeline is the safety net (number gate, audit, contract,
crash-proofing) under it.

1. Read `/app/output/extract.json` (sections, numbers with context,
   captions, tables) and skim the paper itself for the story: what
   problem, what was done, what is the single headline result, what
   supports it, what are the stated limits. Read the task for slide
   count / talk time / template / focus requirements.
2. Copy `/app/output/spec_used.json` to `/app/work/spec.json` and
   rewrite it (schema: `examples/spec_example.json`):
   - **Claim titles**: every content slide title states its conclusion
     (e.g. a results title naming the headline value vs the control),
     not a section label like the auto-draft's generic titles.
   - **One claim per results slide**: split results so table and chart
     are not crowded with 4 bullets on one slide; respect the task's
     slide-count/time limits (drop outline/source-map/qa slides before
     dropping a results slide).
   - **Short bullets**: paraphrase to about 40 chars or less each, at
     most 5 per slide; keep every number digit-for-digit verbatim
     (rule 1 below). Delete filler bullets unless the paper truly
     lacks that content — then say so once, on the limitations slide.
   - **Method flow in paper order**, steps as the paper did them.
   - **Speaker notes as spoken script**: transitions + what to point
     at + the source to cite if challenged; not a bullet read-out.
   - Keep table/chart data exactly as extracted; keep `source`
     locators accurate per slide; do not change style/footer unless
     the task asks.
3. Re-run once with your spec, then validate (reuse the script path
   that worked in Phase 1):
   ```bash
   python3 <build_deck.py> run --input /input --output /app/output --spec /app/work/spec.json
   python3 /app/output/validate_output.py --input /input --output /app/output; cat /app/output/result.json
   ```
4. **Compare against the baseline.** If the refined run introduced
   gate repairs or audit errors the baseline did not have, fix the
   spec once and re-run; if it is still worse, restore the baseline
   (`cp -r /app/work/baseline/. /app/output/`) — never deliver a
   refinement that degraded the guaranteed delivery.
5. Reply using only result.json / speaker_script.md /
   source_mapping.md; never hand-copy numbers or fields.

Skip Phase 2 only when the paper was unreadable/missing (degraded
baseline — refinement would mean inventing content) or you genuinely
have no turns left; in both cases the Phase 1 baseline is the delivery
and its `limits` already say why.

## Rules that bind your Phase 2 edit

1. **Numbers verbatim or declared-derived.** Every number on a slide
   (table cells, chart values/labels, captions, notes) must occur
   verbatim in the paper — same digits, same decimals. A computed
   value is allowed only declared in `spec.derived_numbers` with
   formula and labelled 计算值 on the slide. The gate
   auto-repairs violations by removing the offending content and
   declaring it in `limits`; do not edit the gate to pass, and do not
   keep an unverifiable number with a warning label. Missing data → 原文未报告，
   never invented.
2. **Every content slide cites its source** (`source` locator, e.g.
   section + Table number) + the source-mapping table. A locator
   naming a Table/Figure the paper does not contain is an error.
3. **Native editable only**: text frames, shape flow, native table,
   native chart (python-pptx) or native shape-bar chart (stdlib, with
   verbatim value labels and no invented axis ticks). Paper figures as
   fitted pictures with caption + source; never a full-slide picture.
4. **Structure mirrors the paper**: title → outline → 背景 → 方法 →
   结果 (one claim per slide, claim as title, bullets at
   most 5), 讨论/局限 (only what the paper states plus
   explicit 原文未报告), conclusion, 来源映射, 致谢/答疑.
   Respect slide-count/time limits in the task.
5. **Speaker script is deliverable**: notes on every slide, exported
   timed to `speaker_script.md`; notes obey rule 1 too.

## What the pipeline guarantees

- **Contract first**: placeholder result.json before any real work;
  final result.json always has `case_id` + every contract field;
  status is mechanical (`ok` only with zero limits, zero gate errors,
  zero audit errors).
- **No environment cliff**: no python-pptx means stdlib OOXML deck
  (native shapes/table/shape-bar chart/notes, template master kept
  when given, notes master injected when the template lacks one); no
  pdftotext means stdlib PDF extraction; bad PDF / missing paper /
  bad case.json / empty input means honest `partial` deck + script +
  mapping + exact limits, exit 0. Nothing is faked.
- **Number fidelity**: extract inventories every number verbatim with
  sentence + section; the gate checks spec AND built deck; repairs are
  declared, never silent. Dash glyphs are equivalent (range hyphen /
  en-dash, Unicode minus, fullwidth digits/percent fold to ASCII), so
  retyping 250-300 as 250–300 never trips the gate; fabricated numbers
  in any glyph are still repaired out.
- **Real-paper text forms (v2.3)**: section classification covers
  前言/序言, bare 实验/试验 and Experimental (Section/Procedures)
  headings (实验结果/Experimental Results stay results), inline
  摘要：/Abstract: lines, and journal masthead lines (DOI/ISSN/
  year-volume-pages) are skipped so title/footer carry the paper
  title; a paper with no classifiable method section gets a declared
  原文未报告 method slide, never a blank one.
- **Auto-draft order**: selected sentences and method-flow steps are
  emitted in paper order, never keyword-score order.
- **Filled layout (v2.2)**: bullets render as native cards distributed
  over the full slide body (outline as a 2-column card grid, a single
  takeaway as a centred panel), table/chart/flow sized to the remaining
  body height, method flow in one row up to 6 steps and never over the
  footer. Refined text in a top-stacked, half-empty layout was the
  ceiling that held v2.1 at the v1 score; do not add filler bullets to
  fill space — the renderer fills it.
- Evidence in `/app/output`: `extract.json`, `spec_used.json`,
  `verify.json`, `audit.json`, `deck.pptx.build.json`.

Self-check: `python3 scripts/build_deck.py --self-test` (stdlib build,
pipeline positive incl. flow-order assertion/template/fabricated-number
repair, bad-PDF/missing/bad-case/empty negatives, stdlib PDF — all
must PASS, no python-pptx needed). Each other script also has
`--self-test`.
