# Expected output (synthetic example, v2)

One command does everything:
`python3 scripts/build_deck.py run --input /input --output /app/output`
with `examples/paper_example.txt` as the paper → placeholder
contract-complete `result.json` first, then `extract.json` (sections
classified abstract/background/method/results/conclusion, numbers
inventoried verbatim — 84.6%, 71.2%, 3.0, 6000, … — with sentence +
section, Table 1 caption + markdown table parsed), auto-drafted
`spec_used.json`, verbatim number gate (`verify.json`, errors []),
9-slide 16:9 editable `deck.pptx` (title, outline, background, method
with native shape flow, results with native table + chart, limitations
原文未报告， conclusion, source map, Q&A; 论文来源 line + footer + page
number + speaker notes on content slides), timed `speaker_script.md`,
`source_mapping.md`, `audit.json` (errors [], native_tables ≥1,
notes_coverage ≥0.8, structure all true), and final contract-complete
`result.json` (status ok when limits and gate/audit errors are empty).

Engines: with python-pptx the chart is a native editable chart; without
it the pure-stdlib OOXML engine builds the same deck with a native
shape-bar chart carrying verbatim value labels (no invented axis
ticks) — the deck is never skipped for a missing library. Changing any
slide number to a value absent from the paper (e.g. 99.9%) makes the
gate remove that content and declare the repair in `limits` — that is
the point. Bad PDF / missing paper / empty input still deliver a
partial deck + script + contract-complete result.json, exit 0.
All example content is synthetic, not a real paper.
