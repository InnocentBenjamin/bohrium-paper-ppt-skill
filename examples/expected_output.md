# Expected output (synthetic example)

`extract_paper.py examples/paper_example.txt` → sections classified
abstract/background/method/results/conclusion, numbers inventoried
verbatim (84.6%, 71.2%, 3.0, 6000, …) with sentence + section, Table 1
caption + markdown table parsed. `verify_numbers.py` on
`examples/spec_example.json` passes (errors []); the one computed value
13.4 is declared in `derived_numbers` and labelled 计算值， reported as a
warning. Changing any slide number to a value absent from the paper
(e.g. 99.9%) makes verify fail — that is the point.

`build_deck.py` produces a 9-slide 16:9 editable deck: title, outline,
background, method (native 4-step shape flow), results (native table +
native column chart side by side), limitations （原文未报告）, conclusion,
source map, Q&A. Every content slide has 论文来源 line, footer, page
number, and speaker notes; `speaker_script.md` (timed) and
`source_mapping.md` are written beside the deck. `audit_pptx.py` reports
status ok, errors [], native_tables ≥1, native_charts ≥1,
notes_coverage ≥0.8, structure all true. All example content is
synthetic, not a real paper.
