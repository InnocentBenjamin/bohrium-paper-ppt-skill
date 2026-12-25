#!/usr/bin/env python3
"""Build an editable academic deck from a paper spec (python-pptx).

Native everything: text boxes, method flow = rounded-rectangle shapes +
arrow shapes, data = native table and/or native chart (editable data,
never a screenshot), figure images only as fitted pictures with caption
+ source. Every content slide carries a source line (论文来源：§x/Table y)
and speaker notes; also writes speaker_script.md + source_mapping.md.
Layout is drawn on the blank layout of the given template (its master/
theme/background survive) or a 16:9 default deck when no template given.
Long text shrink-to-fit with a floor; overflow events are logged.
Usage: build_deck.py --spec spec.json --out /app/output/deck.pptx
       [--template T.pptx] [--script-out s.md] [--mapping-out m.md]
       | --self-test
Exit 2 = python-pptx unavailable (declare limit, status partial)."""
import argparse, json, os, re, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import dump_json, est_text_overflow, load_json, EMU_PER_INCH

KIND_LABEL = {"title": "", "outline": "提纲", "background": "背景",
              "gap": "背景 · 问题", "method": "方法", "method_flow": "方法",
              "results": "结果", "results_table": "结果", "results_chart": "结果",
              "discussion": "讨论", "conclusion": "结论",
              "limitations": "局限与展望", "references": "参考文献",
              "source_map": "来源映射", "qa": "致谢"}
DEFAULT_STYLE = {"title_font": "Microsoft YaHei", "body_font": "Microsoft YaHei",
                 "title_color": "1F3864", "body_color": "262626",
                 "accent_color": "2E75B6", "muted_color": "595959",
                 "title_size": 30, "body_size": 20, "min_size": 12,
                 "footer": "", "page_numbers": True}

def _rgb(hexstr):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(str(hexstr).lstrip("#").upper())

def _set_run(run, font=None, size=None, color=None, bold=None):
    from pptx.util import Pt
    if font:
        run.font.name = font
        rpr = run._r.get_or_add_rPr()
        from pptx.oxml.ns import qn
        for tag in ("a:ea", "a:cs"):
            el = rpr.find(qn(tag))
            if el is None:
                el = rpr.makeelement(qn(tag), {})
                rpr.append(el)
            el.set("typeface", font)
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = _rgb(color)
    if bold is not None:
        run.font.bold = bold

def _fit(text, box_emu, start_pt, min_pt):
    size, shrunk = start_pt, False
    while size > min_pt and est_text_overflow(text, box_emu, size) > 1.0:
        size = max(min_pt, size - 2)
        shrunk = True
    return size, shrunk

def _textbox(slide, x, y, w, h, lines, style, size, color, bold=False,
             align=None, min_pt=None, events=None, spacing=1.15):
    """lines: [str] or [(text, level)]; returns fitted size."""
    from pptx.util import Inches
    tx = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tx.text_frame
    tf.word_wrap = True
    norm = [(ln, 0) if isinstance(ln, str) else ln for ln in lines]
    box = (int(x * EMU_PER_INCH), int(y * EMU_PER_INCH),
           int(w * EMU_PER_INCH), int(h * EMU_PER_INCH))
    fit, shrunk = _fit("\n".join(t for t, _ in norm), box, size,
                       min_pt or style["min_size"])
    if shrunk and events is not None:
        events.append(f"font shrunk {size}->{fit}pt: {norm[0][0][:28]!r}")
    for i, (text, level) in enumerate(norm):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.level = min(level, 4)
        para.line_spacing = spacing
        para.space_after = None
        if align is not None:
            para.alignment = align
        run = para.add_run()
        run.text = text
        _set_run(run, style["title_font"] if bold else style["body_font"],
                 max(style["min_size"], fit - 2 * level), color,
                 bold=True if bold else None)
    return fit

def _rect(slide, x, y, w, h, fill, line=None, shape="ROUNDED_RECTANGLE"):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt
    sp = slide.shapes.add_shape(getattr(MSO_SHAPE, shape),
                                Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        sp.fill.solid()
        sp.fill.fore_color.rgb = _rgb(fill)
    else:
        sp.fill.background()
    if line:
        sp.line.color.rgb = _rgb(line)
        sp.line.width = Pt(1)
    else:
        sp.line.fill.background()
    sp.shadow.inherit = False
    return sp

def _shape_text(sp, lines, style, size, color, bold=False):
    tf = sp.text_frame
    tf.word_wrap = True
    for i, text in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = 2  # center
        run = para.add_run()
        run.text = text
        _set_run(run, style["body_font"], size, color, bold=bold and i == 0)

def _bullets_of(slide_spec):
    out = []
    for b in slide_spec.get("bullets", []):
        if isinstance(b, dict):
            out.append((b.get("text", ""), b.get("level", 0), b.get("source", "")))
        else:
            m = re.match(r"^(\s*)-\s+(.*)$", str(b))
            if m:
                out.append((m.group(2), min(2, len(m.group(1)) // 2 + 1), ""))
            else:
                out.append((str(b), 0, ""))
    return out

def _add_table(slide, table, x, y, w, max_h, style, events):
    from pptx.util import Inches
    rows = [table.get("headers", [])] + table.get("rows", [])
    rows = [r for r in rows if r]
    if not rows:
        return 0
    cols = max(len(r) for r in rows)
    if cols > 8:
        events.append(f"table has {cols} cols (>8): split recommended")
    h = min(0.46 * len(rows), max_h)
    gf = slide.shapes.add_table(len(rows), cols, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    for r, row in enumerate(rows):
        for c in range(cols):
            cell = gf.table.cell(r, c)
            cell.text = str(row[c]) if c < len(row) else ""
            for para in cell.text_frame.paragraphs:
                para.alignment = 2 if c > 0 else 1
                for run in para.runs:
                    _set_run(run, style["body_font"], 14 if r else 15,
                             "FFFFFF" if r == 0 else style["body_color"],
                             bold=True if r == 0 else None)
            if r == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(style["accent_color"])
    events.append(f"native table {len(rows)}x{cols}")
    return h

def _add_chart(slide, chart, x, y, w, h, style, events):
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.util import Inches, Pt
    types = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED,
             "bar": XL_CHART_TYPE.BAR_CLUSTERED,
             "line": XL_CHART_TYPE.LINE_MARKERS}
    data = CategoryChartData()
    data.categories = [str(c) for c in chart.get("categories", [])]
    for ser in chart.get("series", []):
        data.add_series(str(ser.get("name", "")),
                        tuple(float(v) for v in ser.get("values", [])))
    gf = slide.shapes.add_chart(types.get(chart.get("type", "column"),
                                          XL_CHART_TYPE.COLUMN_CLUSTERED),
                                Inches(x), Inches(y), Inches(w), Inches(h), data)
    ch = gf.chart
    ch.has_legend = len(chart.get("series", [])) > 1
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
    ch.has_title = bool(chart.get("title"))
    if ch.has_title:
        ch.chart_title.text_frame.text = chart["title"]
        for para in ch.chart_title.text_frame.paragraphs:
            for run in para.runs:
                _set_run(run, style["body_font"], 14, style["title_color"], bold=True)
    for axis in (ch.category_axis, ch.value_axis):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = style["body_font"]
    if chart.get("unit"):
        ch.value_axis.has_title = True
        ch.value_axis.axis_title.text_frame.text = chart["unit"]
    events.append(f"native chart {chart.get('type','column')} "
                  f"{len(chart.get('series', []))} series (editable data)")
    return h

def _add_flow(slide, flow, x, y, w, style, events):
    """Method flow as native shapes: boxes + arrows, wraps to 2 rows if >4."""
    n = len(flow)
    if not n:
        return 0
    per_row = n if n <= 4 else (n + 1) // 2
    rows = [flow[:per_row], flow[per_row:]] if n > 4 else [flow]
    box_h, gap = 1.25, 0.42
    total_h = 0
    for r, row in enumerate(rows):
        bw = (w - gap * (len(row) - 1)) / len(row)
        for i, step in enumerate(row):
            bx = x + i * (bw + gap)
            by = y + r * (box_h + 0.55)
            sp = _rect(slide, bx, by, bw, box_h, "DEEBF7", style["accent_color"])
            lines = [step.get("label", "")]
            if step.get("detail"):
                lines.append(step["detail"])
            _shape_text(sp, lines, style, 15, style["title_color"], bold=True)
            if i < len(row) - 1:
                _rect(slide, bx + bw + 0.04, by + box_h / 2 - 0.14,
                      gap - 0.08, 0.28, style["accent_color"], shape="RIGHT_ARROW")
        total_h = r * (box_h + 0.55) + box_h
    events.append(f"native flow {n} steps")
    return total_h

def build(spec, out, template=None, script_out=None, mapping_out=None):
    from pptx import Presentation
    from pptx.util import Inches
    style = {**DEFAULT_STYLE, **spec.get("style", {})}
    paper = spec.get("paper", {})
    prs = Presentation(template) if template else Presentation()
    if not template:
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    while len(prs.slides) > 0:  # drop template sample slides, keep master/theme
        r_id = prs.slides._sldIdLst[0].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[0]
    blank = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
    W = prs.slide_width / EMU_PER_INCH
    H = prs.slide_height / EMU_PER_INCH
    slides_spec = spec.get("slides", [])
    log = {"slides": [], "limits": [], "slide_size_in": [round(W, 2), round(H, 2)]}
    script_lines = [f"# 讲稿：{paper.get('title', '')}", ""]
    mapping_lines = ["# 论文来源映射表", "",
                     "| 页 | 类型 | 标题 | 论文来源 |", "|---|---|---|---|"]
    total_sec = 0
    for idx, ss in enumerate(slides_spec, 1):
        kind = ss.get("kind", "background")
        slide = prs.slides.add_slide(blank)
        events = []
        bullets = _bullets_of(ss)
        if kind == "title":
            _rect(slide, 0, 0, 0.28, H, style["accent_color"], shape="RECTANGLE")
            _textbox(slide, 1.1, 1.7, W - 2.2, 2.2,
                     [ss.get("title") or paper.get("title", "")], style,
                     40, style["title_color"], bold=True, min_pt=24, events=events)
            sub = [s for s in [ss.get("subtitle"), paper.get("authors"),
                               paper.get("venue")] if s]
            if sub:
                _textbox(slide, 1.1, 4.1, W - 2.2, 1.6, sub, style, 20,
                         style["muted_color"], events=events)
        else:
            label = ss.get("section_label") or KIND_LABEL.get(kind, "")
            if label:
                _textbox(slide, 0.7, 0.32, 4.5, 0.4, [label], style, 14,
                         style["accent_color"], bold=True)
            _textbox(slide, 0.7, 0.72, W - 1.4, 0.95, [ss.get("title", "")],
                     style, style["title_size"], style["title_color"],
                     bold=True, min_pt=20, events=events)
            _rect(slide, 0.7, 1.62, W - 1.4, 0.045, style["accent_color"],
                  shape="RECTANGLE")
            y = 1.95
            has_visual = bool(ss.get("table") or ss.get("chart") or ss.get("flow"))
            if bullets:
                lines = [("•  " + t if lv == 0 else "–  " + t, lv)
                         for t, lv, _ in bullets]
                bh = 2.1 if has_visual else H - y - 1.15
                _textbox(slide, 0.85, y, W - 1.7, bh, lines, style,
                         style["body_size"], style["body_color"], events=events)
                y += bh + 0.15
            if ss.get("flow"):
                y += _add_flow(slide, ss["flow"], 0.85, y, W - 1.7, style, events) + 0.15
            if ss.get("table") and ss.get("chart"):
                tw = (W - 1.9) * 0.52
                _add_table(slide, ss["table"], 0.7, y, tw, H - y - 1.2, style, events)
                _add_chart(slide, ss["chart"], 0.85 + tw, y, W - 1.7 - tw,
                           min(3.4, H - y - 1.2), style, events)
            elif ss.get("table"):
                y += _add_table(slide, ss["table"], 0.85, y, W - 1.7,
                                H - y - 1.2, style, events) + 0.1
            elif ss.get("chart"):
                y += _add_chart(slide, ss["chart"], 1.6, y, W - 3.2,
                                min(3.6, H - y - 1.2), style, events) + 0.1
            if ss.get("image"):
                if os.path.exists(ss["image"]):
                    slide.shapes.add_picture(ss["image"], Inches(0.85), Inches(y),
                                             width=Inches(W - 1.7),
                                             height=Inches(max(1.0, H - y - 1.25)))
                    events.append(f"figure image fitted: {os.path.basename(ss['image'])}")
                else:
                    log["limits"].append(f"slide {idx}: figure not found {ss['image']}")
            if ss.get("caption"):
                _textbox(slide, 0.85, H - 1.08, W - 1.7, 0.4, [ss["caption"]],
                         style, 12, style["muted_color"], events=events)
            # source line + footer + page number (every content slide)
            src = ss.get("source") or "; ".join(
                s for _, _, s in bullets if s)
            if src:
                _textbox(slide, 0.7, H - 0.68, W - 2.6, 0.35,
                         [f"论文来源：{src}"], style, 11, style["muted_color"])
            footer = style.get("footer") or paper.get("short_title", "")
            if footer:
                _textbox(slide, 0.7, H - 0.38, W - 2.6, 0.3, [footer], style,
                         10, style["muted_color"])
            if style.get("page_numbers"):
                _textbox(slide, W - 1.7, H - 0.42, 1.0, 0.3,
                         [f"{idx} / {len(slides_spec)}"], style, 11,
                         style["muted_color"], align=2)
        notes = ss.get("notes", "")
        if notes:
            slide.notes_slide.placeholders[1].text = notes
        elif kind != "title":
            log["limits"].append(f"slide {idx}: no speaker notes")
        sec = ss.get("timing_sec", 60)
        total_sec += sec
        script_lines += [f"## 第 {idx} 页 · {ss.get('title','')}（约 {sec} 秒）",
                         "", notes or "（无讲稿）",
                         f"\n> 来源：{ss.get('source','—')}", ""]
        mapping_lines.append(f"| {idx} | {kind} | {ss.get('title','')} | "
                             f"{ss.get('source','—')} |")
        log["slides"].append({"slide": idx, "kind": kind,
                              "title": ss.get("title", ""),
                              "source": ss.get("source", ""), "events": events})
    script_lines.insert(2, f"总时长约 {total_sec // 60} 分 {total_sec % 60} 秒"
                           f"（{len(slides_spec)} 页）\n")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    log.update({"output": out, "slide_count": len(slides_spec),
                "total_timing_sec": total_sec})
    if script_out:
        open(script_out, "w", encoding="utf-8").write("\n".join(script_lines))
        log["speaker_script"] = script_out
    if mapping_out:
        open(mapping_out, "w", encoding="utf-8").write("\n".join(mapping_lines) + "\n")
        log["source_mapping"] = mapping_out
    dump_json(log, out + ".build.json")
    return log

def self_test():
    try:
        import pptx  # noqa
    except ImportError:
        print("SKIP self-test: python-pptx not installed")
        return 0
    spec = load_json(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                  "..", "examples", "spec_example.json"))
    with tempfile.TemporaryDirectory() as d:
        out = os.path.join(d, "deck.pptx")
        log = build(spec, out, script_out=os.path.join(d, "script.md"),
                    mapping_out=os.path.join(d, "mapping.md"))
        assert log["slide_count"] == len(spec["slides"]) >= 8, log
        assert os.path.getsize(out) > 0
        assert "讲稿" in open(os.path.join(d, "script.md"), encoding="utf-8").read()
        assert "论文来源" in open(os.path.join(d, "mapping.md"), encoding="utf-8").read()
        from audit_pptx import audit
        r = audit(out, spec)
        assert r["status"] == "ok", r["errors"]
        assert r["native_tables"] >= 1 and r["native_charts"] >= 1, r
        assert r["notes_coverage"] >= 0.8, r
    print("self-test OK (build: title/outline/flow/table+chart/notes/script/mapping, audit clean)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec"); ap.add_argument("--out", default="/app/output/deck.pptx")
    ap.add_argument("--template"); ap.add_argument("--script-out")
    ap.add_argument("--mapping-out"); ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not a.spec:
        ap.error("--spec required")
    try:
        import pptx  # noqa
    except ImportError as e:
        print(json.dumps({"status": "partial",
                          "limits": [f"python-pptx unavailable ({e}); deck NOT "
                                     "built - deliver spec+script+mapping and "
                                     "declare, never fake a .pptx"]},
                         ensure_ascii=False))
        return 2
    out_dir = os.path.dirname(os.path.abspath(a.out))
    log = build(load_json(a.spec), a.out, a.template,
                a.script_out or os.path.join(out_dir, "speaker_script.md"),
                a.mapping_out or os.path.join(out_dir, "source_mapping.md"))
    print(json.dumps(log, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
