#!/usr/bin/env python3
"""Paper -> academic PPT, v2 crash-proof one-command pipeline.

ONE COMMAND (the whole job):
  python3 build_deck.py run --input /input --output /app/output
  [optional refinement: --spec /app/work/spec.json]

Pipeline: placeholder contract-complete result.json FIRST -> discover
case.json/task.md/paper/template/images anywhere under --input ->
extract paper (txt/md/docx/pdf; pdftotext or pure-stdlib PDF) ->
auto-draft spec (background-method-results-conclusion, headline numbers
verbatim, native table+chart from the paper's table, method flow,
speaker notes, source locators) or use --spec -> verbatim number gate
with auto-repair (fabricated numbers removed + declared, never passed)
-> build editable deck: python-pptx when available (native chart),
else pure-stdlib OOXML engine (native shapes/table/shape-bar chart/
notes - python-pptx absence NEVER degrades to no deck) -> verify deck
+ audit with auto-fix rounds -> deck.pptx + speaker_script.md +
source_mapping.md + extract/verify/audit/spec_used evidence +
contract-complete result.json (case_id + every output_contract field).
Any exception still leaves a parseable result.json (partial + exact
error in limits, nothing fabricated). Exit 0 whenever result.json exists.

Compat: build_deck.py --spec spec.json --out deck.pptx [--template T]
        [--engine auto|stdlib|pptx] | --self-test
Simulate missing python-pptx: PAPER_PPT_FORCE_STDLIB=1 (or --engine stdlib).
"""
import argparse, io, json, os, re, shutil, sys, tempfile, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xesc
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (NS, atomic_dump_json, contract_field_names, dump_json,
                     est_text_overflow, extract_numbers, fill_contract,
                     load_json, normalize_number, read_case_tolerant,
                     read_paper_text, read_text_tolerant, EMU_PER_INCH)

for _p, _u in NS.items():
    ET.register_namespace(_p, _u)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
A, P, R = NS["a"], NS["p"], NS["r"]
EMU = EMU_PER_INCH
XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NSDECL = f'xmlns:a="{A}" xmlns:r="{R}" xmlns:p="{P}"'
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
ET.register_namespace("", REL_NS)

KIND_LABEL = {"title": "", "outline": "提纲", "background": "背景",
              "gap": "背景 · 问题", "method": "方法", "method_flow": "方法",
              "results": "结果", "results_table": "结果",
              "results_chart": "结果", "figure": "结果 · 原图",
              "discussion": "讨论", "conclusion": "结论",
              "limitations": "局限与展望", "references": "参考文献",
              "source_map": "来源映射", "qa": "致谢"}
DEFAULT_STYLE = {"title_font": "Microsoft YaHei", "body_font": "Microsoft YaHei",
                 "title_color": "1F3864", "body_color": "262626",
                 "accent_color": "2E75B6", "muted_color": "595959",
                 "title_size": 30, "body_size": 20, "min_size": 12,
                 "table_size": 14, "footer": "", "page_numbers": True,
                 "aspect": "16:9"}

def _clean(text):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text))

def _fit(text, box, start_pt, min_pt):
    size, shrunk = float(start_pt), False
    while size > min_pt and est_text_overflow(text, box, size) > 1.0:
        size = max(float(min_pt), size - 2); shrunk = True
    return size, shrunk

def bullets_of(ss):
    out = []
    for b in ss.get("bullets", []) or []:
        if isinstance(b, dict):
            out.append((str(b.get("text", "")), int(b.get("level", 0) or 0),
                        str(b.get("source", ""))))
        else:
            m = re.match(r"^(\s*)-\s+(.*)$", str(b))
            if m:
                out.append((m.group(2), min(2, len(m.group(1)) // 2 + 1), ""))
            else:
                out.append((str(b), 0, ""))
    return [(t, lv, s) for t, lv, s in out if t.strip()]

def _bullet_area_h(bullets, has_visual, y, H):
    """v2.2 layout: content fills the slide body (to H-1.18) instead of
    stacking at the top and leaving the lower half empty - the renderer
    ceiling that capped refined decks at the v1 score. With a visual,
    bullets take only their estimated height so table/chart/flow get
    the rest."""
    bottom = H - 1.18
    if not has_visual:
        return max(1.0, bottom - y)
    est = sum(0.66 if len(t) <= 42 else 1.08 if len(t) <= 84 else 1.5
              for t, _lv, _s in bullets)
    return max(0.7, min(est + 0.18 * max(0, len(bullets) - 1),
                        max(0.7, bottom - y - 2.55)))

def _bullet_font(bullets, has_visual, style):
    n = len(bullets)
    if has_visual:
        return style["body_size"]
    return style["body_size"] + (4 if n <= 2 else 2 if n == 3 else 0)

def write_script_mapping(spec, script_out, mapping_out):
    """Timed speaker script + source-mapping table from the spec."""
    paper = spec.get("paper", {})
    slides = spec.get("slides", [])
    total = sum(int(s.get("timing_sec", 60) or 60) for s in slides)
    script = [f"# 讲稿：{paper.get('title', '')}", "",
              f"总时长约 {total // 60} 分 {total % 60} 秒（{len(slides)} 页）", ""]
    mapping = ["# 论文来源映射表", "",
               "| 页 | 类型 | 标题 | 论文来源 |", "|---|---|---|---|"]
    for i, ss in enumerate(slides, 1):
        sec = int(ss.get("timing_sec", 60) or 60)
        script += [f"## 第 {i} 页 · {ss.get('title', '')}（约 {sec} 秒）", "",
                   ss.get("notes") or "（无讲稿）",
                   f"\n> 来源：{ss.get('source', '—')}", ""]
        mapping.append(f"| {i} | {ss.get('kind', '')} | "
                       f"{str(ss.get('title', '')).replace('|', '/')} | "
                       f"{ss.get('source', '—')} |")
    if script_out:
        os.makedirs(os.path.dirname(os.path.abspath(script_out)), exist_ok=True)
        open(script_out, "w", encoding="utf-8").write("\n".join(script))
    if mapping_out:
        os.makedirs(os.path.dirname(os.path.abspath(mapping_out)), exist_ok=True)
        open(mapping_out, "w", encoding="utf-8").write("\n".join(mapping) + "\n")
    return total

# ================= python-pptx engine (preferred when available) =================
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
                el = rpr.makeelement(qn(tag), {}); rpr.append(el)
            el.set("typeface", font)
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = _rgb(color)
    if bold is not None:
        run.font.bold = bold

def _textbox(slide, x, y, w, h, lines, style, size, color, bold=False,
             align=None, min_pt=None, events=None, spacing=1.15, anchor=None):
    from pptx.util import Inches
    tx = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tx.text_frame; tf.word_wrap = True
    if anchor:
        from pptx.enum.text import MSO_ANCHOR
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    norm = [(ln, 0) if isinstance(ln, str) else ln for ln in lines]
    box = (int(x * EMU), int(y * EMU), int(w * EMU), int(h * EMU))
    fit, shrunk = _fit("\n".join(t for t, _ in norm), box, size,
                       min_pt or style["min_size"])
    if shrunk and events is not None:
        events.append(f"font shrunk {size}->{fit:g}pt: {norm[0][0][:28]!r}")
    for i, (text, level) in enumerate(norm):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.level = min(level, 4); para.line_spacing = spacing
        if align is not None:
            para.alignment = align
        run = para.add_run(); run.text = text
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
        sp.fill.solid(); sp.fill.fore_color.rgb = _rgb(fill)
    else:
        sp.fill.background()
    if line:
        sp.line.color.rgb = _rgb(line); sp.line.width = Pt(1)
    else:
        sp.line.fill.background()
    sp.shadow.inherit = False
    return sp

def _shape_text(sp, lines, style, size, color, bold=False):
    tf = sp.text_frame; tf.word_wrap = True
    for i, text in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = 2
        run = para.add_run(); run.text = text
        _set_run(run, style["body_font"], size, color, bold=bold and i == 0)

def _bullet_cards(slide, bullets, x, y, w, h, style, events, kind=""):
    """Each bullet as a native rounded-rect card with accent bar, cards
    distributed over the full body height (outline: 2-col grid)."""
    from pptx.enum.text import MSO_ANCHOR
    n = len(bullets)
    cols = 2 if kind == "outline" and n >= 4 else 1
    rows = (n + cols - 1) // cols
    gap = 0.18
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - gap * (rows - 1)) / rows
    if rows == 1 and ch > 2.3:  # one takeaway panel, centred, not a void
        y += (h - 2.3) / 2; ch = 2.3
    size = _bullet_font(bullets, h < 3.0, style)
    for i, (t, lv, _src) in enumerate(bullets):
        cx = x + (i % cols) * (cw + gap) + (0.35 if lv else 0)
        cy = y + (i // cols) * (ch + gap)
        card_w = cw - (0.35 if lv else 0)
        sp = _rect(slide, cx, cy, card_w, ch, "EEF3F8", "D6E4F0")
        sp.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        sp.text_frame.margin_left = sp.text_frame.margin_right = 0
        _rect(slide, cx, cy + 0.12, 0.09, max(0.2, ch - 0.24),
              style["accent_color"], shape="RECTANGLE")
        _textbox(slide, cx + 0.38, cy + 0.06, card_w - 0.65,
                 max(0.3, ch - 0.12),
                 [("•  " + t if lv == 0 else "–  " + t, lv)], style,
                 size, style["body_color"], events=events, anchor="ctr")
    events.append(f"bullet cards {n} ({cols} col, fill body height)")

def _add_table(slide, table, x, y, w, max_h, style, events):
    from pptx.util import Inches
    rows = [r for r in [table.get("headers", [])] + table.get("rows", []) if r]
    if not rows:
        return 0
    cols = max(len(r) for r in rows)
    if cols > 8:
        events.append(f"table has {cols} cols (>8): split recommended")
    h = min(max_h, 1.0 * len(rows))
    gf = slide.shapes.add_table(len(rows), cols, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    for r, row in enumerate(rows):
        for c in range(cols):
            cell = gf.table.cell(r, c)
            cell.text = str(row[c]) if c < len(row) else ""
            for para in cell.text_frame.paragraphs:
                para.alignment = 2 if c > 0 else 1
                for run in para.runs:
                    _set_run(run, style["body_font"], 15 if r else 16,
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
                _set_run(run, style["body_font"], 14, style["title_color"],
                         bold=True)
    for axis in (ch.category_axis, ch.value_axis):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = style["body_font"]
    if chart.get("unit"):
        ch.value_axis.has_title = True
        ch.value_axis.axis_title.text_frame.text = chart["unit"]
    events.append(f"native chart {chart.get('type', 'column')} "
                  f"{len(chart.get('series', []))} series (editable data)")
    return h

def _add_flow(slide, flow, x, y, w, style, events, max_h=None):
    n = len(flow)
    if not n:
        return 0
    per_row = n if n <= 6 else (n + 1) // 2
    rows = [flow[i:i + per_row] for i in range(0, n, per_row)]
    gap = 0.34 if n > 4 else 0.42
    box_h = 1.45
    if max_h:
        box_h = max(0.8, min(2.3, (max_h - 0.35 * (len(rows) - 1))
                              / len(rows)))
    total_h = 0
    for r, row in enumerate(rows):
        bw = (w - gap * (len(row) - 1)) / len(row)
        for i, step in enumerate(row):
            bx, by = x + i * (bw + gap), y + r * (box_h + 0.35)
            sp = _rect(slide, bx, by, bw, box_h, "DEEBF7", style["accent_color"])
            lines = [step.get("label", "")]
            if step.get("detail"):
                lines.append(step["detail"])
            _shape_text(sp, lines, style, 14 if n >= 5 else 15,
                        style["title_color"], bold=True)
            if i < len(row) - 1:
                _rect(slide, bx + bw + 0.04, by + box_h / 2 - 0.14,
                      gap - 0.08, 0.28, style["accent_color"], shape="RIGHT_ARROW")
        total_h = r * (box_h + 0.35) + box_h
    events.append(f"native flow {n} steps")
    return total_h

def build_pptx_lib(spec, out, template=None):
    """v1 engine: python-pptx native shapes/table/chart/notes."""
    from pptx import Presentation
    from pptx.util import Inches
    style = {**DEFAULT_STYLE, **spec.get("style", {})}
    paper = spec.get("paper", {})
    prs = Presentation(template) if template else Presentation()
    if not template:
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    while len(prs.slides) > 0:
        r_id = prs.slides._sldIdLst[0].rId
        prs.part.drop_rel(r_id); del prs.slides._sldIdLst[0]
    blank = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    slides_spec = spec.get("slides", [])
    log = {"engine": "python_pptx", "slides": [], "limits": [],
           "slide_size_in": [round(W, 2), round(H, 2)]}
    for idx, ss in enumerate(slides_spec, 1):
        kind = ss.get("kind", "background")
        slide = prs.slides.add_slide(blank)
        events, bullets = [], bullets_of(ss)
        if kind == "title":
            _rect(slide, 0, 0, 0.28, H, style["accent_color"], shape="RECTANGLE")
            _textbox(slide, 1.1, 1.7, W - 2.2, 2.2,
                     [ss.get("title") or paper.get("title", "")], style,
                     40, style["title_color"], bold=True, min_pt=24, events=events)
            _rect(slide, 1.1, 4.55, 1.6, 0.07, style["accent_color"],
                  shape="RECTANGLE")
            sub = [s for s in [ss.get("subtitle"), paper.get("authors"),
                               paper.get("venue")] if s]
            if sub:
                _rect(slide, 1.1, 4.95, W - 2.2, 1.55, "EEF3F8", "D6E4F0")
                _textbox(slide, 1.5, 5.22, W - 3.0, 1.1, sub, style, 20,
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
                bh = _bullet_area_h(bullets, has_visual, y, H)
                _bullet_cards(slide, bullets, 0.7, y, W - 1.4, bh, style,
                              events, kind=kind)
                y += bh + 0.2
            if ss.get("flow"):
                y += _add_flow(slide, ss["flow"], 0.7, y, W - 1.4, style,
                               events, max_h=H - y - 1.18) + 0.15
            if ss.get("table") and ss.get("chart"):
                tw = (W - 1.9) * 0.52
                _add_table(slide, ss["table"], 0.7, y, tw, H - y - 1.2,
                           style, events)
                _add_chart(slide, ss["chart"], 0.85 + tw, y, W - 1.7 - tw,
                           max(1.2, H - y - 1.18), style, events)
            elif ss.get("table"):
                y += _add_table(slide, ss["table"], 0.85, y, W - 1.7,
                                H - y - 1.2, style, events) + 0.1
            elif ss.get("chart"):
                y += _add_chart(slide, ss["chart"], 1.6, y, W - 3.2,
                                max(1.2, H - y - 1.18), style, events) + 0.1
            if ss.get("image"):
                if os.path.exists(ss["image"]):
                    slide.shapes.add_picture(
                        ss["image"], Inches(0.85), Inches(y),
                        width=Inches(W - 1.7),
                        height=Inches(max(1.0, H - y - 1.25)))
                    events.append("figure image fitted: "
                                  + os.path.basename(ss["image"]))
                else:
                    log["limits"].append(f"slide {idx}: figure not found "
                                         f"{ss['image']}")
            if ss.get("caption"):
                _textbox(slide, 0.85, H - 1.08, W - 1.7, 0.4, [ss["caption"]],
                         style, 12, style["muted_color"], events=events)
            src = ss.get("source") or "; ".join(s for _, _, s in bullets if s)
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
            events.append("speaker notes added")
        elif kind != "title":
            log["limits"].append(f"slide {idx}: no speaker notes")
        log["slides"].append({"slide": idx, "kind": kind,
                              "title": ss.get("title", ""),
                              "source": ss.get("source", ""), "events": events})
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    log.update({"output": out, "slide_count": len(slides_spec)})
    return log

# ================= pure-stdlib OOXML engine (fallback, always works) =================
def _q(ns, tag):
    return f"{{{ns}}}{tag}"

def _rpr(font, size_pt, color, bold=False):
    sz = f' sz="{int(size_pt * 100)}"' if size_pt else ""
    b = ' b="1"' if bold else ""
    fill = (f'<a:solidFill><a:srgbClr val="{color.lstrip("#").upper()}"/></a:solidFill>'
            if color else "")
    fonts = (f'<a:latin typeface="{xesc(font)}"/><a:ea typeface="{xesc(font)}"/>'
             f'<a:cs typeface="{xesc(font)}"/>' if font else "")
    return f'<a:rPr lang="zh-CN"{sz}{b} dirty="0">{fill}{fonts}</a:rPr>'

def _para(text, font, size, color, bold=False, level=0, align=None, space_after=6):
    algn = f' algn="{align}"' if align else ""
    return (f'<a:p><a:pPr lvl="{level}"{algn}>'
            f'<a:lnSpc><a:spcPct val="110000"/></a:lnSpc>'
            f'<a:spcAft><a:spcPts val="{space_after}"/></a:spcAft></a:pPr>'
            f'<a:r>{_rpr(font, size, color, bold)}<a:t>{xesc(_clean(text))}</a:t></a:r>'
            f'<a:endParaRPr lang="zh-CN"/></a:p>')

class _Slide:
    """Accumulates native editable shapes for one slide (inches in)."""
    def __init__(self):
        self.shapes, self.sid = [], 2
    def shape(self, name, x, y, w, h, paras, ph=None, ph_idx=None,
              fill=None, line=None, geom="rect", anchor=None):
        sid = self.sid; self.sid += 1
        ph_xml = ""
        if ph:
            idx = f' idx="{ph_idx}"' if ph_idx is not None else ""
            ph_xml = f'<p:ph type="{ph}"{idx}/>'
        fill_xml = (f'<a:solidFill><a:srgbClr val="{fill.lstrip("#").upper()}"/>'
                    f'</a:solidFill>' if fill else '<a:noFill/>')
        line_xml = (f'<a:ln w="12700"><a:solidFill>'
                    f'<a:srgbClr val="{line.lstrip("#").upper()}"/></a:solidFill></a:ln>'
                    if line else '<a:ln><a:noFill/></a:ln>')
        adj = '<a:avLst><a:gd name="adj" fmla="val 8000"/></a:avLst>' \
            if geom == "roundRect" else '<a:avLst/>'
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{xesc(name)}"/>'
            f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr>{ph_xml}</p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{int(x * EMU)}" y="{int(y * EMU)}"/>'
            f'<a:ext cx="{int(w * EMU)}" cy="{int(h * EMU)}"/></a:xfrm>'
            f'<a:prstGeom prst="{geom}">{adj}</a:prstGeom>{fill_xml}{line_xml}</p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"'
            f'{" anchor=\"" + anchor + "\"" if anchor else ""}>'
            f'<a:normAutofit/></a:bodyPr>'
            f'<a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>')
        return sid
    def textbox(self, name, x, y, w, h, lines, style, size, color,
                bold=False, align=None, min_pt=None, events=None, ph=None,
                ph_idx=None, anchor=None):
        norm = [(ln, 0) if isinstance(ln, str) else ln for ln in lines]
        box = (int(x * EMU), int(y * EMU), int(w * EMU), int(h * EMU))
        fit, shrunk = _fit("\n".join(t for t, _ in norm), box, size,
                           min_pt or style["min_size"])
        if shrunk and events is not None:
            events.append(f"font shrunk {size}->{fit:g}pt: {norm[0][0][:28]!r}")
        font = style["title_font"] if bold else style["body_font"]
        paras = [_para(t, font, max(style["min_size"], fit - 2 * lv), color,
                       bold=bold, level=lv, align=align) for t, lv in norm]
        self.shape(name, x, y, w, h, paras, ph=ph, ph_idx=ph_idx,
                   anchor=anchor)
        return fit
    def bullet_cards(self, bullets, x, y, w, h, style, events, kind=""):
        """Mirror of _bullet_cards: native cards filling the body."""
        n = len(bullets)
        cols = 2 if kind == "outline" and n >= 4 else 1
        rows = (n + cols - 1) // cols
        gap = 0.18
        cw = (w - gap * (cols - 1)) / cols
        ch = (h - gap * (rows - 1)) / rows
        if rows == 1 and ch > 2.3:
            y += (h - 2.3) / 2; ch = 2.3
        size = _bullet_font(bullets, h < 3.0, style)
        for i, (t, lv, _src) in enumerate(bullets):
            cx = x + (i % cols) * (cw + gap) + (0.35 if lv else 0)
            cy = y + (i // cols) * (ch + gap)
            card_w = cw - (0.35 if lv else 0)
            self.shape("BulletCard", cx, cy, card_w, ch,
                       [_para("", None, 10, None)], fill="EEF3F8",
                       line="D6E4F0", geom="roundRect")
            self.shape("BulletBar", cx, cy + 0.12, 0.09,
                       max(0.2, ch - 0.24), [_para("", None, 10, None)],
                       fill=style["accent_color"])
            self.textbox("Content" if i == 0 else "BulletText",
                         cx + 0.38, cy + 0.06, card_w - 0.65,
                         max(0.3, ch - 0.12),
                         [("•  " + t if lv == 0 else "–  " + t, lv)],
                         style, size, style["body_color"], events=events,
                         ph="body" if i == 0 else None,
                         ph_idx=1 if i == 0 else None, anchor="ctr")
        events.append(f"bullet cards {n} ({cols} col, fill body height)")

    def table(self, x, y, w, max_h, rows, style, events):
        cols = max(len(r) for r in rows)
        if cols > 8:
            events.append(f"table has {cols} cols (>8): split recommended")
        row_h = min(1.0, max_h / max(1, len(rows)))
        sid = self.sid; self.sid += 1
        col_w = int(w * EMU) // cols
        grid = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(cols))
        accent = style["accent_color"].lstrip("#").upper()
        trs = []
        for ri, row in enumerate(rows):
            cells = []
            for ci in range(cols):
                val = str(row[ci]) if ci < len(row) else ""
                fill = (f'<a:solidFill><a:srgbClr val="{accent}"/></a:solidFill>'
                        if ri == 0 else "")
                para = _para(val, style["body_font"],
                             16 if ri == 0 else style.get("table_size", 14) + 1,
                             "FFFFFF" if ri == 0 else style["body_color"],
                             bold=(ri == 0), align="ctr" if ci else None,
                             space_after=0)
                cells.append(f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{para}</a:txBody>'
                             f'<a:tcPr marL="68580" marR="68580" marT="22860" '
                             f'marB="22860" anchor="ctr">{fill}</a:tcPr></a:tc>')
            trs.append(f'<a:tr h="{int(row_h * EMU)}">{"".join(cells)}</a:tr>')
        self.shapes.append(
            f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="Table"/>'
            f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>'
            f'<p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{int(x * EMU)}" y="{int(y * EMU)}"/>'
            f'<a:ext cx="{int(w * EMU)}" cy="{int(row_h * len(rows) * EMU)}"/></p:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="1" bandRow="1">'
            f'<a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId>'
            f'</a:tblPr><a:tblGrid>{grid}</a:tblGrid>{"".join(trs)}</a:tbl>'
            f'</a:graphicData></a:graphic></p:graphicFrame>')
        events.append(f"native table {len(rows)}x{cols}")
        return row_h * len(rows)
    def flow(self, x, y, w, flow, style, events, max_h=None):
        n = len(flow)
        if not n:
            return 0
        per_row = n if n <= 6 else (n + 1) // 2
        rows = [flow[i:i + per_row] for i in range(0, n, per_row)]
        gap = 0.34 if n > 4 else 0.42
        box_h = 1.45
        if max_h:
            box_h = max(0.8, min(2.3, (max_h - 0.35 * (len(rows) - 1))
                                  / len(rows)))
        total_h = 0
        for r, row in enumerate(rows):
            bw = (w - gap * (len(row) - 1)) / len(row)
            for i, step in enumerate(row):
                bx, by = x + i * (bw + gap), y + r * (box_h + 0.35)
                lines = [step.get("label", "")]
                if step.get("detail"):
                    lines.append(step["detail"])
                paras = [_para(t, style["body_font"],
                               14 if n >= 5 else 15, style["title_color"],
                               bold=(j == 0), align="ctr", space_after=2)
                         for j, t in enumerate(lines) if t]
                self.shape("FlowStep", bx, by, bw, box_h, paras,
                           fill="DEEBF7", line=style["accent_color"],
                           geom="roundRect", anchor="ctr")
                if i < len(row) - 1:
                    self.shape("FlowArrow", bx + bw + 0.04, by + box_h / 2 - 0.14,
                               gap - 0.08, 0.28, [_para("", None, 10, None)],
                               fill=style["accent_color"], geom="rightArrow")
            total_h = r * (box_h + 0.35) + box_h
        events.append(f"native flow {n} steps")
        return total_h
    def chart_bars(self, x, y, w, h, chart, style, events):
        """Chart as native shape bars + verbatim value labels. Deliberately
        NOT hand-written chart XML (namespace/type fragility) and no axis
        ticks (ticks would be numbers absent from the paper)."""
        cats = [str(c) for c in chart.get("categories", [])][:8]
        series = (chart.get("series", []) or [])[:3]
        if not cats or not series:
            return 0
        vals, labels = [], []
        for si, ser in enumerate(series):
            row_v, row_l = [], []
            for ci in range(len(cats)):
                v = ser.get("values", [None] * len(cats))[ci] \
                    if ci < len(ser.get("values", [])) else None
                try:
                    row_v.append(float(v))
                except (TypeError, ValueError):
                    row_v.append(0.0)
                lab = (ser.get("value_labels") or [None] * len(cats))[ci] \
                    if ci < len(ser.get("value_labels") or []) else None
                row_l.append(str(lab) if lab is not None else
                             (("%g" % row_v[-1]) if v is not None else ""))
            vals.append(row_v); labels.append(row_l)
        flat = [v for row in vals for v in row]
        vmax, vmin = max(flat + [0.0]), min(flat + [0.0])
        span = (vmax - vmin) or 1.0
        title_h = 0.35 if chart.get("title") else 0.0
        if chart.get("title"):
            self.textbox("ChartTitle", x, y, w, title_h, [chart["title"]],
                         style, 14, style["title_color"], bold=True,
                         align="ctr", min_pt=11)
        legend_h = 0.3 if len(series) > 1 else 0.0
        if legend_h:
            self.textbox("ChartLegend", x, y + title_h, w, legend_h,
                         ["  ".join(f"■ {s.get('name', '')}" for s in series)],
                         style, 11, style["muted_color"], align="ctr", min_pt=10)
        plot_y = y + title_h + legend_h
        plot_h = max(0.5, h - title_h - legend_h)
        label_w = min(1.5, w * 0.30)
        value_w = 0.85
        bar_area = max(0.5, w - label_w - value_w)
        colors = [style["accent_color"], "ED7D31", "70AD47"]
        group_h = plot_h / len(cats)
        bar_h = min(0.52, group_h / (len(series) + 0.6))
        for ci, cat in enumerate(cats):
            gy = plot_y + ci * group_h
            self.textbox("ChartCat", x, gy, label_w, group_h, [cat], style,
                         12, style["body_color"], align="r", min_pt=10)
            for si in range(len(series)):
                by = gy + 0.04 + si * (bar_h + 0.03)
                frac = (vals[si][ci] - vmin) / span
                bw = max(0.03, bar_area * frac)
                self.shape("ChartBar", x + label_w + 0.08, by, bw, bar_h,
                           [_para("", None, 10, None)], fill=colors[si % 3])
                self.textbox("ChartValue", x + label_w + 0.12 + bw, by - 0.03,
                             value_w, bar_h + 0.08, [labels[si][ci]], style,
                             12, style["body_color"], min_pt=10)
        unit = chart.get("unit") or ""
        events.append(f"native shape-bar chart {len(cats)} categories x "
                      f"{len(series)} series (editable shapes, verbatim "
                      f"value labels{', unit ' + unit if unit else ''})")
        return h
    def pic(self, x, y, w, h, rid, name="Picture"):
        sid = self.sid; self.sid += 1
        self.shapes.append(
            f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="{xesc(name)}"/>'
            f'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{int(x * EMU)}" y="{int(y * EMU)}"/>'
            f'<a:ext cx="{int(w * EMU)}" cy="{int(h * EMU)}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    def xml(self):
        return (XML_DECL + f'<p:sld {NSDECL}><p:cSld><p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + "".join(self.shapes) + '</p:spTree></p:cSld>'
                '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')

def slide_xml_stdlib(ss, style, size_emu, idx, total, paper, image_rid=None):
    W, H = size_emu[0] / EMU, size_emu[1] / EMU
    events, sl = [], _Slide()
    kind = ss.get("kind", "background")
    bullets = bullets_of(ss)
    if kind == "title":
        sl.shape("AccentBar", 0, 0, 0.28, H, [_para("", None, 10, None)],
                 fill=style["accent_color"])
        sl.textbox("Title", 1.1, 1.7, W - 2.2, 2.2,
                   [ss.get("title") or paper.get("title", "")], style, 40,
                   style["title_color"], bold=True, min_pt=24, events=events,
                   ph="ctrTitle")
        sl.shape("TitleRule", 1.1, 4.55, 1.6, 0.07,
                 [_para("", None, 10, None)], fill=style["accent_color"])
        sub = [s for s in [ss.get("subtitle"), paper.get("authors"),
                           paper.get("venue")] if s]
        if sub:
            sl.shape("SubtitlePanel", 1.1, 4.95, W - 2.2, 1.55,
                     [_para("", None, 10, None)], fill="EEF3F8",
                     line="D6E4F0", geom="roundRect")
            sl.textbox("Subtitle", 1.5, 5.22, W - 3.0, 1.1, sub, style, 20,
                       style["muted_color"], events=events, ph="subTitle",
                       ph_idx=1)
    else:
        label = ss.get("section_label") or KIND_LABEL.get(kind, "")
        if label:
            sl.textbox("SectionLabel", 0.7, 0.32, 4.5, 0.4, [label], style,
                       14, style["accent_color"], bold=True)
        sl.textbox("Title", 0.7, 0.72, W - 1.4, 0.95, [ss.get("title", "")],
                   style, style["title_size"], style["title_color"],
                   bold=True, min_pt=20, events=events, ph="title")
        sl.shape("Rule", 0.7, 1.62, W - 1.4, 0.045, [_para("", None, 10, None)],
                 fill=style["accent_color"])
        y = 1.95
        has_visual = bool(ss.get("table") or ss.get("chart") or ss.get("flow")
                          or image_rid)
        if bullets:
            bh = _bullet_area_h(bullets, has_visual, y, H)
            sl.bullet_cards(bullets, 0.7, y, W - 1.4, bh, style, events,
                            kind=kind)
            y += bh + 0.2
        if ss.get("flow"):
            y += sl.flow(0.7, y, W - 1.4, ss["flow"], style, events,
                         max_h=H - y - 1.18) + 0.15
        if ss.get("table") and ss.get("chart"):
            rows = [r for r in [ss["table"].get("headers", [])]
                    + ss["table"].get("rows", []) if r]
            tw = (W - 1.9) * 0.52
            if rows:
                sl.table(0.7, y, tw, H - y - 1.2, rows, style, events)
            sl.chart_bars(0.85 + tw, y, W - 1.7 - tw,
                          max(1.2, H - y - 1.18), ss["chart"], style, events)
        elif ss.get("table"):
            rows = [r for r in [ss["table"].get("headers", [])]
                    + ss["table"].get("rows", []) if r]
            if rows:
                y += sl.table(0.85, y, W - 1.7, H - y - 1.2, rows, style,
                              events) + 0.1
        elif ss.get("chart"):
            y += sl.chart_bars(1.6, y, W - 3.2, max(1.2, H - y - 1.18),
                               ss["chart"], style, events) + 0.1
        if image_rid:
            sl.pic(0.85, y, W - 1.7, max(1.0, H - y - 1.25), image_rid,
                   os.path.basename(ss.get("image", "figure")))
            events.append("figure image fitted: "
                          + os.path.basename(ss.get("image", "figure")))
        if ss.get("caption"):
            sl.textbox("Caption", 0.85, H - 1.08, W - 1.7, 0.4,
                       [ss["caption"]], style, 12, style["muted_color"],
                       events=events)
        src = ss.get("source") or "; ".join(s for _, _, s in bullets if s)
        if src:
            sl.textbox("Source", 0.7, H - 0.68, W - 2.6, 0.35,
                       [f"论文来源：{src}"], style, 11, style["muted_color"])
        footer = style.get("footer") or paper.get("short_title", "")
        if footer:
            sl.textbox("Footer", 0.7, H - 0.38, W - 2.6, 0.3, [footer],
                       style, 10, style["muted_color"], ph="ftr", ph_idx=11)
        if style.get("page_numbers"):
            sl.textbox("PageNumber", W - 1.7, H - 0.42, 1.0, 0.3,
                       [f"{idx} / {total}"], style, 11, style["muted_color"],
                       align="r", ph="sldNum", ph_idx=12)
    return sl.xml(), events

def _theme_xml(style):
    accent = style["accent_color"].lstrip("#").upper()
    title_c = style["title_color"].lstrip("#").upper()
    tf, bf = xesc(style["title_font"]), xesc(style["body_font"])
    def font(name):
        return (f'<a:latin typeface="{name}"/><a:ea typeface="{name}"/>'
                f'<a:cs typeface="{name}"/>')
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    ln = '<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    eff = '<a:effectStyle><a:effectLst/></a:effectStyle>'
    return (XML_DECL + f'<a:theme {NSDECL} name="Academic"><a:themeElements>'
            '<a:clrScheme name="Academic">'
            '<a:dk1><a:srgbClr val="262626"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            f'<a:dk2><a:srgbClr val="{title_c}"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>'
            f'<a:accent1><a:srgbClr val="{accent}"/></a:accent1>'
            '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
            '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>'
            '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
            '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
            '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
            '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
            '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
            f'<a:fontScheme name="Academic"><a:majorFont>{font(tf)}</a:majorFont>'
            f'<a:minorFont>{font(bf)}</a:minorFont></a:fontScheme>'
            f'<a:fmtScheme name="Academic"><a:fillStyleLst>{fill * 3}</a:fillStyleLst>'
            f'<a:lnStyleLst>{ln * 3}</a:lnStyleLst>'
            f'<a:effectStyleLst>{eff * 3}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme>'
            '</a:themeElements></a:theme>')

def _rels_xml(pairs):
    items = "".join(f'<Relationship Id="{rid}" Type="{typ}" Target="{xesc(tgt)}"/>'
                    for rid, typ, tgt in pairs)
    return XML_DECL + f'<Relationships xmlns="{REL_NS}">{items}</Relationships>'

def _notes_master_xml(style):
    sl = _Slide()
    sl.shape("SlideImage", 0.7, 0.5, 6, 3.4, [_para("", None, 12, None)],
             ph="sldImg")
    sl.shape("Notes", 0.7, 4.2, 6, 3,
             [_para("", style["body_font"], 12, style["body_color"])],
             ph="body", ph_idx=1)
    shapes = "".join(sl.shapes)
    return (XML_DECL + f'<p:notesMaster {NSDECL}><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            + shapes + '</p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
            'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
            'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle>'
            '</p:notesMaster>')

def scratch_parts(style, size_emu):
    """Minimal valid pptx package (master+layout+theme+notesMaster)."""
    W, H = size_emu
    master = (XML_DECL + f'<p:sldMaster {NSDECL}><p:cSld><p:spTree>'
              '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
              '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
              '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
              '</p:spTree></p:cSld>'
              '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
              'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
              'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
              '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
              '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="2800" b="1"/></a:lvl1pPr></p:titleStyle>'
              '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>'
              '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle></p:txStyles>'
              '</p:sldMaster>')
    layout_sl = _Slide()
    layout_sl.shape("Title", 0.55, 0.32, W / EMU - 1.1, 0.95,
                    [_para("", None, 28, None)], ph="title")
    layout_sl.shape("Content", 0.65, 1.45, W / EMU - 1.3, H / EMU - 2.2,
                    [_para("", None, 18, None)], ph="body", ph_idx=1)
    layout = (XML_DECL + f'<p:sldLayout {NSDECL} type="obj"><p:cSld name="Title and Content">'
              '<p:spTree>'
              '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
              '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
              '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
              + "".join(layout_sl.shapes)
              + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')
    pres = (XML_DECL + f'<p:presentation {NSDECL}>'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst>'
            '<p:sldIdLst></p:sldIdLst>'
            f'<p:sldSz cx="{W}" cy="{H}"/><p:notesSz cx="6858000" cy="9144000"/>'
            '</p:presentation>')
    ct = (XML_DECL + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Default Extension="jpg" ContentType="image/jpeg"/>'
          '<Default Extension="jpeg" ContentType="image/jpeg"/>'
          '<Default Extension="gif" ContentType="image/gif"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
          '</Types>')
    return {
        "[Content_Types].xml": ct.encode(),
        "_rels/.rels": _rels_xml([("rId1", RT + "officeDocument",
                                   "ppt/presentation.xml")]).encode(),
        "ppt/presentation.xml": pres.encode(),
        "ppt/_rels/presentation.xml.rels": _rels_xml([
            ("rId1", RT + "slideMaster", "slideMasters/slideMaster1.xml"),
            ("rId2", RT + "theme", "theme/theme1.xml"),
            ("rId3", RT + "notesMaster", "notesMasters/notesMaster1.xml")]).encode(),
        "ppt/slideMasters/slideMaster1.xml": master.encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _rels_xml([
            ("rId1", RT + "slideLayout", "../slideLayouts/slideLayout1.xml"),
            ("rId2", RT + "theme", "../theme/theme1.xml")]).encode(),
        "ppt/slideLayouts/slideLayout1.xml": layout.encode(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _rels_xml([
            ("rId1", RT + "slideMaster", "../slideMasters/slideMaster1.xml")]).encode(),
        "ppt/notesMasters/notesMaster1.xml": _notes_master_xml(style).encode(),
        "ppt/notesMasters/_rels/notesMaster1.xml.rels": _rels_xml([
            ("rId1", RT + "theme", "../theme/theme1.xml")]).encode(),
        "ppt/theme/theme1.xml": _theme_xml(style).encode(),
    }

def _layout_map(parts):
    out = {}
    for name in sorted(parts):
        if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", name):
            try:
                root = ET.fromstring(parts[name])
                phs = {ph.get("type", "body") for ph in root.iter(_q(P, "ph"))}
                out[name] = (root.get("type", ""), phs)
            except ET.ParseError:
                out[name] = ("", set())
    return out

def _pick_layout(layouts, kind):
    want = {"ctrTitle", "subTitle"} if kind == "title" else {"title", "body"}
    best, best_score = None, -1
    for name, (ltype, phs) in layouts.items():
        score = len(want & phs)
        if kind == "title" and ltype == "title":
            score += 2
        if score > best_score:
            best, best_score = name, score
    return best

def build_on_parts(parts, spec, log):
    """Replace slides in a pptx package dict with spec slides (stdlib)."""
    style = {**DEFAULT_STYLE, **spec.get("style", {})}
    paper = spec.get("paper", {})
    slides_spec = spec.get("slides", []) or [
        {"kind": "title", "title": "论文汇报"}]
    pres = parts["ppt/presentation.xml"].decode("utf-8", "replace")
    m = re.search(r'<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
    size = (int(m.group(1)), int(m.group(2))) if m else (12192000, 6858000)
    layouts = _layout_map(parts)
    if not layouts:
        raise ValueError("template has no slide layouts")
    for n in [n for n in parts if re.match(
            r"ppt/(slides|notesSlides|charts|embeddings)/", n)]:
        del parts[n]
    rels_root = ET.fromstring(parts["ppt/_rels/presentation.xml.rels"])
    for rel in list(rels_root):
        if rel.get("Type", "").endswith("/slide"):
            rels_root.remove(rel)
    used = {int(re.search(r"\d+", r.get("Id")).group())
            for r in rels_root if re.search(r"\d+", r.get("Id", ""))}
    next_rid = (max(used) + 1) if used else 1
    ct_root = ET.fromstring(parts["[Content_Types].xml"])
    CT = "http://schemas.openxmlformats.org/package/2006/content-types"
    for el in list(ct_root):
        if re.match(r"/ppt/(slides|notesSlides|charts|embeddings)/",
                    el.get("PartName", "")):
            ct_root.remove(el)
    have_ext = {el.get("Extension", "").lower() for el in ct_root
                if el.tag.endswith("Default")}
    for ext, ctype in (("png", "image/png"), ("jpg", "image/jpeg"),
                       ("jpeg", "image/jpeg"), ("gif", "image/gif")):
        if ext not in have_ext:
            el = ET.SubElement(ct_root, _q(CT, "Default"))
            el.set("Extension", ext); el.set("ContentType", ctype)
    # notes master: inject a minimal one if the template lacks it, so
    # speaker notes are native in EVERY stdlib-built deck.
    notes_master = next((n for n in parts if re.fullmatch(
        r"ppt/notesMasters/notesMaster\d+\.xml", n)), None)
    if not notes_master:
        notes_master = "ppt/notesMasters/notesMaster1.xml"
        parts[notes_master] = _notes_master_xml(style).encode()
        theme = next((n for n in parts if re.fullmatch(
            r"ppt/theme/theme\d+\.xml", n)), "ppt/theme/theme1.xml")
        parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = _rels_xml([
            ("rId1", RT + "theme", "../theme/" + os.path.basename(theme))]).encode()
        ov = ET.SubElement(ct_root, _q(CT, "Override"))
        ov.set("PartName", "/" + notes_master)
        ov.set("ContentType", "application/vnd.openxmlformats-officedocument."
                              "presentationml.notesMaster+xml")
        rid = f"rId{next_rid}"; next_rid += 1
        rel = ET.SubElement(rels_root, _q(REL_NS, "Relationship"))
        rel.set("Id", rid); rel.set("Type", RT + "notesMaster")
        rel.set("Target", "notesMasters/notesMaster1.xml")
        if "<p:notesMasterIdLst>" not in pres and "<p:notesMasterIdLst/>" not in pres:
            pres = pres.replace(
                "</p:sldMasterIdLst>",
                f'</p:sldMasterIdLst><p:notesMasterIdLst>'
                f'<p:notesMasterId r:id="{rid}"/></p:notesMasterIdLst>')
        log.setdefault("events", []).append(
            "notes master injected (template had none); notes stay native")
    media_n = 0
    existing_media = {os.path.basename(n) for n in parts
                      if n.startswith("ppt/media/")}
    sld_ids, total = [], len(slides_spec)
    for idx, ss in enumerate(slides_spec, 1):
        layout_part = _pick_layout(layouts, ss.get("kind", ""))
        slide_rels = [("rId1", RT + "slideLayout",
                       "../slideLayouts/" + os.path.basename(layout_part))]
        image_rid = None
        if ss.get("image") and os.path.exists(ss["image"]):
            ext = os.path.splitext(ss["image"])[1].lower().lstrip(".") or "png"
            if ext in ("png", "jpg", "jpeg", "gif", "bmp"):
                while True:
                    media_n += 1
                    mname = f"image{media_n}.{ext}"
                    if mname not in existing_media:
                        break
                existing_media.add(mname)
                parts[f"ppt/media/{mname}"] = open(ss["image"], "rb").read()
                image_rid = f"rId{len(slide_rels) + 1}"
                slide_rels.append((image_rid, RT + "image", f"../media/{mname}"))
            else:
                log["limits"].append(f"slide {idx}: unsupported image "
                                     f"type .{ext}, skipped")
        elif ss.get("image"):
            log["limits"].append(f"slide {idx}: image not found {ss['image']}")
        xml, events = slide_xml_stdlib(ss, style, size, idx, total, paper,
                                       image_rid)
        parts[f"ppt/slides/slide{idx}.xml"] = xml.encode()
        if ss.get("notes"):
            nsl = _Slide()
            nsl.shape("SlideImage", 0.7, 0.5, 6, 3.4,
                      [_para("", None, 12, None)], ph="sldImg")
            paras = [_para(p, style["body_font"], 12, style["body_color"])
                     for p in str(ss["notes"]).split("\n") if p.strip()]
            nsl.shape("Notes", 0.7, 4.2, 6, 3, paras, ph="body", ph_idx=1)
            nxml = (XML_DECL + f'<p:notes {NSDECL}><p:cSld><p:spTree>'
                    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                    + "".join(nsl.shapes)
                    + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/>'
                      '</p:clrMapOvr></p:notes>')
            parts[f"ppt/notesSlides/notesSlide{idx}.xml"] = nxml.encode()
            parts[f"ppt/notesSlides/_rels/notesSlide{idx}.xml.rels"] = _rels_xml([
                ("rId1", RT + "slide", f"../slides/slide{idx}.xml"),
                ("rId2", RT + "notesMaster",
                 "../notesMasters/" + os.path.basename(notes_master))]).encode()
            slide_rels.append((f"rId{len(slide_rels) + 1}", RT + "notesSlide",
                               f"../notesSlides/notesSlide{idx}.xml"))
            ov = ET.SubElement(ct_root, _q(CT, "Override"))
            ov.set("PartName", f"/ppt/notesSlides/notesSlide{idx}.xml")
            ov.set("ContentType", "application/vnd.openxmlformats-officedocument."
                                  "presentationml.notesSlide+xml")
            events.append("speaker notes added")
        elif ss.get("kind") != "title":
            log["limits"].append(f"slide {idx}: no speaker notes")
        parts[f"ppt/slides/_rels/slide{idx}.xml.rels"] = \
            _rels_xml(slide_rels).encode()
        ov = ET.SubElement(ct_root, _q(CT, "Override"))
        ov.set("PartName", f"/ppt/slides/slide{idx}.xml")
        ov.set("ContentType", "application/vnd.openxmlformats-officedocument."
                              "presentationml.slide+xml")
        rid = f"rId{next_rid}"; next_rid += 1
        rel = ET.SubElement(rels_root, _q(REL_NS, "Relationship"))
        rel.set("Id", rid); rel.set("Type", RT + "slide")
        rel.set("Target", f"slides/slide{idx}.xml")
        sld_ids.append(f'<p:sldId id="{255 + idx}" r:id="{rid}"/>')
        log["slides"].append({"slide": idx, "kind": ss.get("kind", ""),
                              "title": ss.get("title", ""),
                              "source": ss.get("source", ""),
                              "layout_part": layout_part, "events": events})
    parts["ppt/_rels/presentation.xml.rels"] = \
        (XML_DECL + ET.tostring(rels_root, encoding="unicode")).encode()
    ct_xml = ET.tostring(ct_root, encoding="unicode")
    ct_xml = ct_xml.replace("ns0:", "").replace(
        'xmlns:ns0="http://schemas.openxmlformats.org/package/2006/content-types"',
        'xmlns="http://schemas.openxmlformats.org/package/2006/content-types"')
    parts["[Content_Types].xml"] = (XML_DECL + ct_xml).encode()
    new_lst = "<p:sldIdLst>" + "".join(sld_ids) + "</p:sldIdLst>"
    if re.search(r"<p:sldIdLst>.*?</p:sldIdLst>", pres, re.S):
        pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", new_lst, pres, flags=re.S)
    elif "<p:sldIdLst/>" in pres:
        pres = pres.replace("<p:sldIdLst/>", new_lst)
    else:
        pres = pres.replace("</p:sldMasterIdLst>",
                            "</p:sldMasterIdLst>" + new_lst)
    parts["ppt/presentation.xml"] = pres.encode()
    if "docProps/app.xml" in parts:
        app = parts["docProps/app.xml"].decode("utf-8", "replace")
        app = re.sub(r"<Slides>\d+</Slides>", f"<Slides>{total}</Slides>", app)
        parts["docProps/app.xml"] = app.encode()
    log["slide_size_in"] = [round(size[0] / EMU, 3), round(size[1] / EMU, 3)]
    return parts

def write_pptx(parts, out):
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    tmp = out + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        for n in sorted(parts, key=lambda n: (n != "[Content_Types].xml", n)):
            zf.writestr(n, parts[n])
    os.replace(tmp, out)
    return out

def read_parts(path):
    with zipfile.ZipFile(path) as zf:
        bad = zf.testzip()
        if bad:
            raise ValueError(f"corrupt member in pptx: {bad}")
        return {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

def build_stdlib(spec, out, template=None):
    style = {**DEFAULT_STYLE, **spec.get("style", {})}
    log = {"engine": "stdlib_ooxml", "slides": [], "limits": []}
    if template and os.path.exists(template):
        parts = read_parts(template)
        if "ppt/presentation.xml" not in parts:
            raise ValueError("template missing ppt/presentation.xml")
        log["template"] = os.path.basename(template)
    else:
        size = (9144000, 6858000) if style.get("aspect") == "4:3" \
            else (12192000, 6858000)
        parts = scratch_parts(style, size)
        log["template"] = None
    build_on_parts(parts, spec, log)
    write_pptx(parts, out)
    log.update({"output": out, "slide_count": len(spec.get("slides", []))})
    return log

def build(spec, out, template=None, script_out=None, mapping_out=None,
          engine="auto"):
    """Engine choice: python-pptx if available (native chart), else the
    pure-stdlib OOXML engine. Any pptx-lib failure falls back to stdlib
    with the reason in limits - a deck is always produced."""
    forced = engine == "stdlib" or os.environ.get("PAPER_PPT_FORCE_STDLIB") \
        or os.environ.get("PAPER_PPT_NO_PPTX")
    log = None
    if not forced:
        try:
            import pptx  # noqa: F401
            log = build_pptx_lib(spec, out, template)
        except ImportError as e:
            log = build_stdlib(spec, out, template)
            # full delivery via stdlib engine: declare, but not a limit
            log.setdefault("warnings", []).insert(
                0, f"python-pptx unavailable ({e}); deck built with "
                   "pure-stdlib OOXML engine (native shapes/table/"
                   "shape-bar chart/notes, still fully editable)")
        except Exception as e:
            log = build_stdlib(spec, out, template)
            log["limits"].insert(0, f"python-pptx build failed "
                                    f"({type(e).__name__}: {e}); rebuilt "
                                    "with pure-stdlib OOXML engine")
    else:
        log = build_stdlib(spec, out, template)
        if engine != "stdlib":
            log.setdefault("warnings", []).insert(
                0, "python-pptx bypassed (PAPER_PPT_FORCE_STDLIB); "
                   "pure-stdlib OOXML engine used")
    total = write_script_mapping(spec, script_out, mapping_out)
    log["total_timing_sec"] = total
    if script_out:
        log["speaker_script"] = script_out
    if mapping_out:
        log["source_mapping"] = mapping_out
    dump_json(log, out + ".build.json")
    return log

# ================= auto-draft spec from extract (content heuristics) =================
def _clean_sent(s):
    s = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", str(s))
    s = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", s)
    s = re.sub(r"(\*\*|__|[*_`])", "", s)
    s = re.sub(r"https?://\S+", "", s)
    s = re.sub(r"\s+", " ", s).strip(" \t-•·|")
    return s

def _truncate(s, maxlen=72):
    """Cut at a clause boundary; never slice through a number token."""
    s = _clean_sent(s)
    if len(s) <= maxlen:
        return s
    cut = max(s.rfind(c, 0, maxlen) for c in "，；、,;：:")
    if cut < maxlen * 0.45:
        cut = maxlen
        while cut > 0 and (s[cut - 1].isdigit() or s[cut - 1] in ".%") and \
                cut < len(s) and (s[cut].isdigit() or s[cut] in ".%"):
            cut -= 1
    return s[:cut].rstrip("，；、,;：: ") + "…"

_KEYWORDS = {
    "background": ("不足", "挑战", "问题", "然而", "但是", "难以", "缺乏",
                   "重要", "需求", "现状", "however", "challenge", "problem",
                   "lack", "important", "need"),
    "method": ("采用", "制备", "合成", "实验", "测试", "表征", "模型",
               "方法", "条件", "using", "prepared", "method", "measured"),
    "results": ("达到", "提升", "高于", "优于", "显著", "最高", "最低",
                "增加", "降低", "表明", "achieved", "higher", "improved",
                "showed", "increased", "decreased"),
    "conclusion": ("结论", "表明", "证明", "具有", "潜力", "应用", "综上",
                   "conclude", "demonstrate", "potential"),
    "discussion": ("可能", "原因", "机制", "局限", "不足", "未来", "展望",
                   "limitation", "future", "mechanism"),
}

def _sent_score(s, kind):
    low = s.lower()
    score = sum(2 for k in _KEYWORDS.get(kind, ()) if k in low)
    if extract_numbers(s):
        score += 3 if kind == "results" else 1
    if 18 <= len(s) <= 110:
        score += 2
    elif len(s) > 220:
        score -= 3
    if re.search(r"^(图|表|Figure|Fig\.|Table)\s*\d", s):
        score -= 4  # caption, not a claim
    return score

def _pick(extract, kinds, kind, n, used, require_number=False):
    """Top sentences of the given section kinds, with source locators.
    Selection is by score, but emission restores paper order: score order
    scrambles the paper's narrative (v2 defect)."""
    cands = []
    for sec in extract.get("sections", []):
        if sec.get("kind") not in kinds:
            continue
        for sent in sec.get("sentences", []):
            s = _clean_sent(sent)
            if len(s) < 12 or s in used or "|" in s:
                continue  # markdown-table mush is data, not a claim sentence
            if re.match(r"^(Table|Tab\.|Figure|Fig\.|表|图)\s*\d", s):
                continue  # caption line, cited via source locator instead
            if require_number and not extract_numbers(s):
                continue
            cands.append((_sent_score(s, kind), len(cands), s,
                          sec.get("heading", "")))
    picked = sorted(cands, key=lambda x: -x[0])[:n]
    picked.sort(key=lambda x: x[1])  # back to document order
    out = []
    for _, _ord, s, heading in picked:
        used.add(s)
        out.append({"text": _truncate(s), "source": _locator(heading),
                    "_full": s})
    return out

def _locator(heading):
    h = _clean_sent(heading or "")
    if not h or h == "(preamble)":
        return "摘要"
    m = re.match(r"^(\d+(?:\.\d+)*)\.?\s*(.*)$", h)
    if m:
        return f"§{m.group(1)} {m.group(2)}".strip()
    return h

def _section_locator(extract, kinds, fallback):
    for kind in kinds:  # kinds are in preference order
        for sec in extract.get("sections", []):
            if sec.get("kind") == kind and sec.get("sentences"):
                return _locator(sec.get("heading", ""))
    return fallback

def _chart_from_table(table):
    headers, rows = table.get("headers", []), table.get("rows", [])
    if len(headers) < 2 or len(rows) < 2:
        return None
    series = []
    for ci in range(1, len(headers)):
        values, labels, ok = [], [], 0
        for row in rows:
            cell = str(row[ci]).strip() if ci < len(row) else ""
            v = normalize_number(cell)
            values.append(v if v is not None else 0.0)
            labels.append(cell)
            ok += 1 if v is not None else 0
        if ok >= 2 and ok >= len(rows) - 1:
            series.append({"name": str(headers[ci]), "values": values,
                           "value_labels": labels})
    if not series:
        return None
    cats = [str(r[0]) if r else "" for r in rows]
    return {"type": "column", "title": str(headers[1]) + " 对比"
            if len(series) == 1 else "数据对比",
            "categories": cats, "series": series[:3],
            "unit": str(headers[1]) if len(series) == 1 else ""}

def _flow_from_method(extract):
    clauses = []
    for sec in extract.get("sections", []):
        if sec.get("kind") != "method":
            continue
        for sent in sec.get("sentences", []):
            for clause in re.split(r"[，；;、,。]", _clean_sent(sent)):
                clause = clause.strip(" 。.")
                if 4 <= len(clause) <= 30 and clause not in clauses:
                    clauses.append(clause)
    # Select by score, emit in document order: a method flow is a process
    # sequence - score order put 老化/焙烧 before 制备 in v2.
    def _flow_score(c):
        return ((2 if extract_numbers(c) else 0)
                + sum(1 for k in ("制备", "合成", "老化", "焙烧", "反应",
                                  "测试", "表征", "评价", "处理", "干燥",
                                  "搅拌", "加热", "prepared", "heated",
                                  "measured") if k in c))
    picked = sorted(range(len(clauses)),
                    key=lambda i: -_flow_score(clauses[i]))[:5]
    steps = []
    for clause in (clauses[i] for i in sorted(picked)):
        nums = extract_numbers(clause)
        if nums and nums[0]["start"] >= 3 and len(clause) > 14:
            cut = nums[0]["start"]
            steps.append({"label": clause[:cut].strip(" ，：:,")[:12],
                          "detail": clause[cut:].strip()})
        else:
            steps.append({"label": _truncate(clause, 14).rstrip("…"),
                          "detail": ""})
    return steps if len(steps) >= 3 else []

def parse_constraints(text):
    c = {}
    m = re.search(r"(?:页脚|footer)\s*[:：]?\s*[「\"']?([^\n\"'」]{2,60})",
                  text or "", re.I)
    if m:
        c["footer"] = m.group(1).strip()
    for font in ("Microsoft YaHei", "微软雅黑", "SimSun", "宋体", "SimHei",
                 "黑体", "KaiTi", "楷体", "FangSong", "仿宋", "Arial",
                 "Calibri", "Times New Roman", "Noto Sans"):
        if font in (text or ""):
            c["font"] = {"微软雅黑": "Microsoft YaHei", "宋体": "SimSun",
                         "黑体": "SimHei", "楷体": "KaiTi",
                         "仿宋": "FangSong"}.get(font, font)
            break
    if re.search(r"4\s*[:：]\s*3", text or ""):
        c["aspect"] = "4:3"
    m = re.search(r"(\d+)\s*页左右|约\s*(\d+)\s*页|(\d+)\s*slides?", text or "")
    if m:
        c["target_slides"] = int(next(g for g in m.groups() if g))
    m = re.search(r"(\d+)\s*分钟|(\d+)\s*min", text or "")
    if m:
        c["talk_minutes"] = int(next(g for g in m.groups() if g))
    return c

def draft_spec(extract, task_text, limits, template_style=None):
    """Deterministic first draft: every bullet is a verbatim paper
    sentence (clause-truncated), every number copied, sources attached.
    The agent may refine spec_used.json and re-run with --spec."""
    constraints = parse_constraints(task_text)
    style = dict(DEFAULT_STYLE)
    if template_style:
        style.update({k: v for k, v in template_style.items() if v})
    if constraints.get("font"):
        style["title_font"] = style["body_font"] = constraints["font"]
    if constraints.get("footer"):
        style["footer"] = constraints["footer"]
    if constraints.get("aspect"):
        style["aspect"] = constraints["aspect"]
    title = _clean_sent(extract.get("title", "")) or "论文汇报"
    authors = _clean_sent(extract.get("authors_guess", ""))
    if not style.get("footer"):
        style["footer"] = _truncate(title, 36).rstrip("…")
    used = set()
    # results first: the headline number sentence must not be consumed by
    # background/conclusion picks from the abstract.
    results_b = _pick(extract, ("results", "abstract"), "results", 4, used,
                      require_number=True) or \
        _pick(extract, ("results",), "results", 4, used)
    bg = _pick(extract, ("background",), "background", 4, used)
    if len(bg) < 3:
        bg += _pick(extract, ("abstract",), "background", 4 - len(bg), used)
    method_b = _pick(extract, ("method",), "method", 3, used)
    if not method_b:
        # No method section classified (unusual heading): fall back to
        # method sentences in the abstract rather than a blank slide.
        method_b = _pick(extract, ("abstract",), "method", 3, used)
    concl_b = _pick(extract, ("conclusion",), "conclusion", 3, used)
    if len(concl_b) < 3:
        concl_b += _pick(extract, ("abstract",), "conclusion",
                         3 - len(concl_b), used)
    discussion_b = _pick(extract, ("discussion",), "discussion", 3, used)
    flow = _flow_from_method(extract)
    table = chart = None
    caption = ""
    if extract.get("markdown_tables"):
        t = extract["markdown_tables"][0]
        rows = [r for r in t.get("rows", []) if any(str(c).strip() for c in r)]
        table = {"headers": t.get("headers", []), "rows": rows[:8]}
        chart = _chart_from_table(table)
        caption = "数据来自原文表格（原生可编辑表格"
        caption += "与图表" if chart else ""
        caption += "，数值逐字复制自原文）。"
    if not bg:
        limits.append("no background/abstract sentences extracted; background "
                      "slide declares 原文未报告 instead of inventing")
        bg = [{"text": "原文未报告可抽取的背景陈述（见来源映射）",
               "source": "全文", "_full": ""}]
    if not results_b:
        limits.append("no results sentences with numbers extracted; results "
                      "slide declares 原文未报告 instead of inventing")
        results_b = [{"text": "原文未报告可抽取的结果数据（见来源映射）",
                      "source": "全文", "_full": ""}]
    if not method_b:
        limits.append("no method/abstract sentences extracted; method "
                      "slide declares 原文未报告 instead of a blank slide")
        method_b = [{"text": "原文未报告可抽取的方法陈述（见来源映射）",
                     "source": "全文", "_full": ""}]
    if not concl_b:
        concl_b = [{"text": "原文未单列结论陈述，结论以结果页数据为准",
                    "source": "全文", "_full": ""}]
    if not discussion_b:
        discussion_b = [
            {"text": "原文未单列讨论/局限章节，相关表述见结果与结论页来源",
             "source": "全文", "_full": ""},
            {"text": "答疑时被问到原文没有的数据，明确回答原文未报告",
             "source": "全文", "_full": ""}]
    def bullets(items):
        return [{"text": b["text"], "source": b["source"]} for b in items]
    def notes(transition, items, source):
        body = "；".join(b["text"].rstrip("…") for b in items if b["text"])
        return (f"{transition}{body}。本页来源：{source}。"
                "被问到原文未报告的数据时明确说明，不现场编造。")
    bg_src = _section_locator(extract, ("background", "abstract"), "摘要、引言")
    m_src = _section_locator(extract, ("method",), "方法")
    r_src = _section_locator(extract, ("results",), "结果")
    caps = [c["label"] for c in extract.get("captions", [])][:3]
    if caps:
        r_src = r_src + "，" + "，".join(caps)
    c_src = _section_locator(extract, ("conclusion",), "结论")
    d_src = _section_locator(extract, ("discussion",), "全文（未单列讨论）")
    headline = next((b["text"] for b in results_b
                     if extract_numbers(b["text"])), "")
    slides = [
        {"kind": "title", "title": title, "subtitle": "论文汇报",
         "notes": f"开场：汇报论文《{title}》，按背景、方法、结果、结论展开，"
                  "每页页脚标注论文来源，数字均逐字来自原文。",
         "timing_sec": 30},
        {"kind": "outline", "title": "提纲", "source": "论文结构（背景-方法-结果-结论）",
         "bullets": ["研究背景与问题", "方法与关键条件", "结果：关键数据",
                     "讨论、局限与结论"],
         "notes": "提纲页：四部分与论文结构一一对应。", "timing_sec": 20},
        {"kind": "background", "title": "研究背景与问题", "source": bg_src,
         "bullets": bullets(bg),
         "notes": notes("先交代背景与问题。", bg, bg_src), "timing_sec": 75},
        {"kind": "method", "title": "方法与关键条件", "source": m_src,
         "bullets": bullets(method_b), "flow": flow,
         "notes": notes("方法部分按流程讲清关键条件。", method_b, m_src),
         "timing_sec": 90},
        {"kind": "results",
         "title": ("结果：" + _truncate(headline, 34).rstrip("…"))
                  if headline else "结果：关键数据",
         "source": r_src, "bullets": bullets(results_b),
         "table": table, "chart": chart, "caption": caption,
         "notes": notes("结果页只讲一个核心结论，数据逐字来自原文。",
                        results_b, r_src),
         "timing_sec": 105},
        {"kind": "limitations", "title": "讨论与局限", "source": d_src,
         "bullets": bullets(discussion_b),
         "notes": notes("局限只陈述原文所写与未报告事项，不替作者推测。",
                        discussion_b, d_src),
         "timing_sec": 60},
        {"kind": "conclusion", "title": "结论", "source": c_src,
         "bullets": bullets(concl_b),
         "notes": notes("最后收束到作者结论。", concl_b, c_src),
         "timing_sec": 60},
        {"kind": "source_map", "title": "论文来源映射", "source": "全文各节",
         "bullets": [f"背景页 ← {bg_src}；方法页 ← {m_src}",
                     f"结果页 ← {r_src}",
                     f"结论页 ← {c_src}；完整映射见 source_mapping.md"],
         "notes": "来源映射页：每个结论都能回到论文对应章节、表格或图，"
                  "便于答疑时定位原文。", "timing_sec": 20},
        {"kind": "qa", "title": "谢谢聆听，欢迎提问", "source": "全文",
         "bullets": ["参考文献与数据出处见原文及来源映射表"],
         "notes": "致谢与答疑。被问到原文没有的数据时，回答原文未报告，"
                  "不现场编造。", "timing_sec": 30},
    ]
    for s in slides:
        for k in ("table", "chart", "flow", "caption"):
            if not s.get(k):
                s.pop(k, None)
    target = constraints.get("target_slides")
    if target and target < len(slides) and target >= 6:
        slides = [s for s in slides if s["kind"] not in ("outline", "qa")]
        limits.append(f"slide count trimmed to {len(slides)} per task "
                      f"target ~{target}")
    if constraints.get("talk_minutes"):
        total_want = constraints["talk_minutes"] * 60
        total_now = sum(s["timing_sec"] for s in slides)
        for s in slides:
            s["timing_sec"] = max(15, round(s["timing_sec"] * total_want
                                           / max(1, total_now)))
    spec = {"paper": {"title": title, "authors": authors,
                      "short_title": _truncate(title, 36).rstrip("…"),
                      "venue": "", "source_file": extract.get("source_file", "")},
            "derived_numbers": [], "style": style, "slides": slides,
            "_headline": headline}
    return spec

# ================= number-gate auto-repair =================
def repair_spec(spec, paper_text, extract):
    """Run the verbatim gate; remove/replace offending content (declared
    in repairs) instead of failing the whole delivery. Gate itself is
    never weakened - repaired spec must pass it clean."""
    from verify_numbers import verify
    repairs = []
    result = verify(paper_text, spec, extract=extract)
    for _round in range(4):
        if not result["errors"]:
            break
        changed = False
        for err in result["errors"]:
            m = re.search(r"number '([^']+)'", err)
            if "no source locator" in err:
                mi = re.search(r"slide(\d+)", err)
                if mi and int(mi.group(1)) <= len(spec.get("slides", [])):
                    spec["slides"][int(mi.group(1)) - 1]["source"] = "全文"
                    repairs.append(f"added missing source locator: {err[:60]}")
                    changed = True
                continue
            if not m:
                continue
            tok = m.group(1)
            # tok is ASCII-normalized; the spec text may carry the same
            # number with a Unicode minus / fullwidth percent glyph.
            if tok.startswith("-"):
                esc = r"[-\u2212\u2013\uff0d]" + \
                    re.escape(tok[1:]).replace("%", "[%％]")
            else:
                esc = re.escape(tok).replace("%", "[%％]")
            pat = re.compile(r"(?<![0-9.])" + esc + r"(?![0-9.])")
            has = lambda t: bool(pat.search(str(t)))
            for ss in spec.get("slides", []):
                before = json.dumps(ss, ensure_ascii=False)
                ss["bullets"] = [b for b in ss.get("bullets", [])
                                 if not has(b.get("text", "")
                                            if isinstance(b, dict)
                                            else str(b))]
                if ss.get("notes") and has(ss["notes"]):
                    ss["notes"] = "。".join(
                        p for p in ss["notes"].split("。") if not has(p))
                if ss.get("title") and has(ss["title"]):
                    ss["title"] = pat.sub("", ss["title"]).strip(" ：:，,")
                if ss.get("caption") and has(ss["caption"]):
                    ss["caption"] = pat.sub("", ss["caption"])
                if ss.get("flow"):
                    ss["flow"] = [f for f in ss["flow"]
                                  if not has(f.get("label", "") + " "
                                             + f.get("detail", ""))]
                if ss.get("table"):
                    ss["table"]["rows"] = [
                        r for r in ss["table"].get("rows", [])
                        if not has(" ".join(str(c) for c in r))]
                if ss.get("chart"):
                    for ser in ss["chart"].get("series", []):
                        keep = [i for i, v in enumerate(ser.get("values", []))
                                if str(v) != tok and str(v) != tok.rstrip("%")]
                        if len(keep) != len(ser.get("values", [])):
                            ser["values"] = [ser["values"][i] for i in keep]
                            if ser.get("value_labels"):
                                ser["value_labels"] = [
                                    ser["value_labels"][i] for i in keep]
                            spec["_chart_cats_trimmed"] = keep
                if json.dumps(ss, ensure_ascii=False) != before:
                    changed = True
            for k in ("title", "authors", "venue"):
                if has(spec.get("paper", {}).get(k, "")):
                    spec["paper"][k] = pat.sub(
                        "", str(spec["paper"][k]))
                    changed = True
            if changed:
                repairs.append(f"removed content with unverifiable number "
                               f"{tok!r} (not verbatim in paper, undeclared)")
        # chart categories must stay aligned after value trimming
        keep = spec.pop("_chart_cats_trimmed", None)
        if keep is not None:
            for ss in spec.get("slides", []):
                if ss.get("chart"):
                    cats = ss["chart"].get("categories", [])
                    ss["chart"]["categories"] = [cats[i] for i in keep
                                                 if i < len(cats)]
        if not changed:
            break
        result = verify(paper_text, spec, extract=extract)
    return result, repairs

# ================= discovery =================
def discover(inp):
    found = {"case": None, "task": None, "papers": [], "pptx": [],
             "images": [], "spec": None, "all": []}
    if inp and os.path.isfile(inp):
        inp = os.path.dirname(inp)
    if not inp or not os.path.isdir(inp):
        return found
    for root, dirs, files in os.walk(inp):
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for f in sorted(files):
            path, low = os.path.join(root, f), f.lower()
            found["all"].append(path)
            if low == "case.json" and not found["case"]:
                found["case"] = path
            elif low in ("task.md", "task.txt", "任务.md") and not found["task"]:
                found["task"] = path
            elif low.endswith(".pptx"):
                found["pptx"].append(path)
            elif low in ("spec.json", "slides.json"):
                found["spec"] = path
            elif low.endswith((".png", ".jpg", ".jpeg", ".gif")):
                if not re.search(r"logo|icon|favicon", low):
                    found["images"].append(path)
            elif low.endswith((".pdf", ".docx", ".txt", ".md", ".markdown")):
                if low not in ("readme.md", "submission.md", "skill.md"):
                    found["papers"].append(path)
    return found

def _case_strings(obj):
    if isinstance(obj, str):
        yield obj
    elif isinstance(obj, dict):
        for v in obj.values():
            yield from _case_strings(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _case_strings(v)

def pick_paper(found, case, task_text):
    if not found["papers"]:
        return None
    hints = set()
    for s in _case_strings(case):
        hints.add(os.path.basename(s))
    def score(p):
        name = os.path.basename(p).lower()
        s = 0
        if os.path.basename(p) in hints:
            s += 10
        if os.path.basename(p) in (task_text or ""):
            s += 6
        s += sum(3 for h in ("paper", "论文", "article", "manuscript",
                             "journal", "文献") if h in name)
        s += {".pdf": 3, ".docx": 2, ".txt": 1, ".md": 1}.get(
            os.path.splitext(name)[1], 0)
        try:
            s += min(3, os.path.getsize(p) // 200000)
        except OSError:
            pass
        return s
    return max(found["papers"], key=score)

def pick_template(found, case, task_text):
    if not found["pptx"]:
        return None
    hints = {os.path.basename(s) for s in _case_strings(case)}
    def score(p):
        name = os.path.basename(p).lower()
        s = sum(3 for h in ("template", "模板", "master", "母版", "theme")
                if h in name)
        if os.path.basename(p) in hints:
            s += 10
        if os.path.basename(p) in (task_text or ""):
            s += 4
        return s
    return max(found["pptx"], key=score)

def template_style(template):
    """Theme fonts/colors of a template, to style the deck like it."""
    if not template or not os.path.exists(template):
        return None
    try:
        from _common import theme_fonts_colors
        with zipfile.ZipFile(template) as zf:
            fonts, colors = theme_fonts_colors(zf)
        def hexok(v):
            return v if v and re.fullmatch(r"[0-9A-Fa-f]{6}", str(v)) else None
        return {"title_font": fonts.get("major"),
                "body_font": fonts.get("minor"),
                "title_color": hexok(colors.get("dk2")),
                "body_color": hexok(colors.get("dk1")),
                "accent_color": hexok(colors.get("accent1"))}
    except Exception:
        return None

# ================= one-command pipeline =================
def base_result(case_id, status, summary, limits):
    return {"case_id": case_id or "unknown", "status": status,
            "pptx": "deck.pptx", "files": ["result.json"],
            "summary": summary,
            "method": "extract->draft-spec->verbatim-number-gate(+repair)"
                      "->build(python-pptx or stdlib OOXML)->verify+audit"
                      " one-command pipeline",
            "paper": {"title": "", "authors": "", "source_file": ""},
            "slides": [], "structure": [], "slide_count": 0,
            "speaker_script": "speaker_script.md",
            "source_mapping": "source_mapping.md",
            "number_verification": {"errors": [], "warnings": [],
                                    "numbers_checked": 0,
                                    "derived_numbers": []},
            "audit": {"errors": [], "warnings": [], "native_tables": 0,
                      "native_charts": 0, "notes_coverage": 0},
            "evidence": [], "limits": list(limits), "warnings": [],
            "engine": "stdlib_ooxml", "template": None, "sources": [],
            "uncertainty": "none"}

def write_result(out_dir, result, fields):
    fill_contract(result, fields)
    atomic_dump_json(result, os.path.join(out_dir, "result.json"))
    return result

def emergency(out_dir, case_id, fields, error):
    os.makedirs(out_dir, exist_ok=True)
    r = base_result(case_id, "partial",
                    "Pipeline could not complete; this contract-complete "
                    "result records the exact error. No paper content was "
                    "fabricated.", [str(error)])
    r["uncertainty"] = str(error)
    return write_result(out_dir, r, fields)

def _degraded_spec(reason):
    return {"paper": {"title": "论文汇报", "authors": "", "short_title": "论文汇报",
                      "venue": "", "source_file": ""},
            "derived_numbers": [], "style": dict(DEFAULT_STYLE),
            "slides": [
                {"kind": "title", "title": "论文汇报",
                 "subtitle": "材料未能读取，详见 result.json 的 limits",
                 "notes": "论文材料未能读取，本页如实声明，不编造论文内容。",
                 "timing_sec": 30},
                {"kind": "limitations", "title": "材料限制说明",
                 "source": "输入材料",
                 "bullets": [{"text": "论文原文未报告（材料未能读取）",
                              "source": "输入材料"},
                             {"text": "请提供可读取的论文 txt/md/docx/pdf 后重跑",
                              "source": "输入材料"}],
                 "notes": f"限制原因：{reason}。不编造论文数据与结论。",
                 "timing_sec": 45},
                {"kind": "qa", "title": "谢谢聆听，欢迎提问", "source": "全文",
                 "bullets": ["限制详情见 result.json 与讲稿文件"],
                 "notes": "致谢与答疑。", "timing_sec": 20}]}

def run_pipeline(inp, out_dir, spec_override=None, engine="auto"):
    os.makedirs(out_dir, exist_ok=True)
    found = discover(inp)
    case, case_err = read_case_tolerant(found["case"])
    case_id = case.get("case_id") or "unknown"
    fields = contract_field_names(case)
    limits, warnings = [], []
    if case_err:
        limits.append(case_err)
    # placeholder FIRST: crash/timeout after this still leaves delivery.
    write_result(out_dir, base_result(
        case_id, "partial",
        "Pipeline started; if this placeholder remains, the run was "
        "interrupted before completion.",
        limits + ["interrupted before completion (placeholder)"]), fields)
    task_text = ""
    if found["task"]:
        try:
            task_text = read_text_tolerant(found["task"])
        except Exception as e:
            limits.append(f"task.md unreadable: {e}")
    else:
        limits.append("task.md not found under input")
    if not found["all"]:
        limits.append(f"input empty or missing: {inp}")
    paper_path = pick_paper(found, case, task_text)
    template = pick_template(found, case, task_text)
    spec_path = spec_override or found["spec"]
    # ---- extract paper (honest degradation, never fabricated) ----
    extract, paper_text, paper_method = None, "", ""
    if paper_path:
        try:
            paper_text, paper_method = read_paper_text(paper_path)
            from extract_paper import extract as _extract
            extract = _extract(paper_path)
            dump_json(extract, os.path.join(out_dir, "extract.json"))
        except Exception as e:
            limits.append(f"paper unreadable ({os.path.basename(paper_path)}: "
                          f"{type(e).__name__}: {e})")
            dump_json({"error": str(e), "source_file":
                       os.path.basename(paper_path)},
                      os.path.join(out_dir, "extract.json"))
    elif len(task_text) > 2000:
        # paper text embedded in task.md itself
        try:
            tmp_paper = os.path.join(out_dir, "_task_as_paper.txt")
            open(tmp_paper, "w", encoding="utf-8").write(task_text)
            from extract_paper import extract as _extract
            extract = _extract(tmp_paper)
            paper_text, paper_method = task_text, "task.md-embedded"
            paper_path = found["task"]
            limits.append("no separate paper file; paper text taken from "
                          "task.md body")
            dump_json(extract, os.path.join(out_dir, "extract.json"))
        except Exception as e:
            limits.append(f"task-embedded paper extract failed: {e}")
    else:
        limits.append("no paper file (pdf/docx/txt/md) found under input")
    # ---- spec: override or auto-draft ----
    spec, spec_src = None, "auto_draft"
    if spec_path and os.path.exists(spec_path):
        try:
            spec = load_json(spec_path)
            spec_src = "spec_override"
            merged = dict(DEFAULT_STYLE)
            merged.update(spec.get("style", {}))
            spec["style"] = merged
        except Exception as e:
            limits.append(f"spec override unreadable ({e}); auto-draft used")
            spec = None
    if spec is None:
        if extract:
            spec = draft_spec(extract, task_text, limits,
                              template_style(template))
        else:
            spec = _degraded_spec("; ".join(limits) or "paper missing")
            spec_src = "degraded_no_paper"
    # figure images from input (only when task asks / images look like figs)
    if extract and found["images"] and spec_src == "auto_draft":
        figs = [p for p in found["images"]
                if os.path.getsize(p) > 20000][:2]
        if figs and re.search(r"图|figure|image|插图|配图", task_text, re.I):
            for p in figs:
                spec["slides"].insert(-2, {
                    "kind": "figure", "title": "结果：论文原图",
                    "source": "原文图", "image": p,
                    "caption": "论文原图（图题与数据见原文）",
                    "notes": "展示论文原图，讲解时回到原文图题与对应结果页"
                             "数据，不口头补充原文没有的数值。",
                    "timing_sec": 45})
    headline = spec.pop("_headline", "")
    # ---- verbatim number gate + auto-repair ----
    verify_r = {"status": "skipped", "errors": [], "warnings": [],
                "numbers_checked": 0, "mapping": []}
    if paper_text:
        try:
            verify_r, repairs = repair_spec(spec, paper_text, extract)
            if repairs:
                limits += [f"number-gate repair: {r}" for r in repairs]
            warnings += verify_r.get("warnings", [])
            if verify_r["errors"]:
                limits.append("number-gate errors remain after repair: "
                              + "; ".join(verify_r["errors"][:4]))
        except Exception as e:
            limits.append(f"number verification failed ({type(e).__name__}: "
                          f"{e}); numbers NOT verified")
    else:
        limits.append("number verification skipped: no readable paper text")
    dump_json(spec, os.path.join(out_dir, "spec_used.json"))
    # ---- build (pptx-lib or stdlib; template failure retries scratch) ----
    out_pptx = os.path.join(out_dir, "deck.pptx")
    script_out = os.path.join(out_dir, "speaker_script.md")
    mapping_out = os.path.join(out_dir, "source_mapping.md")
    try:
        log = build(spec, out_pptx, template, script_out, mapping_out,
                    engine=engine)
    except Exception as e:
        limits.append(f"primary build failed ({type(e).__name__}: {e}); "
                      "retried on built-in minimal master (stdlib)")
        log = build(spec, out_pptx, None, script_out, mapping_out,
                    engine="stdlib")
    limits += [x for x in log.get("limits", []) if x not in limits]
    warnings += log.get("warnings", [])
    # ---- verify built deck + audit, with auto-fix rounds ----
    from audit_pptx import audit as _audit
    audit_r, rounds = None, 0
    for rounds in range(1, 4):
        if paper_text:
            try:
                from verify_numbers import verify as _verify
                dv = _verify(paper_text, spec, deck_path=out_pptx,
                             extract=extract)
                if dv["errors"] and not verify_r["errors"]:
                    # e.g. footer numbers: strip digits from footer, rebuild
                    footer = spec.get("style", {}).get("footer", "")
                    if extract_numbers(footer):
                        spec["style"]["footer"] = re.sub(
                            r"\d[\d.,%]*", "", footer).strip()
                        limits.append("footer numbers removed to pass the "
                                      "verbatim gate on the built deck")
                        log = build(spec, out_pptx, template, script_out,
                                    mapping_out, engine=engine)
                        dv = _verify(paper_text, spec, deck_path=out_pptx,
                                     extract=extract)
                verify_r = dv
                warnings = list(dict.fromkeys(
                    warnings + dv.get("warnings", [])))
            except Exception as e:
                limits.append(f"deck number verification failed: {e}")
        try:
            audit_r = _audit(out_pptx, spec)
        except Exception as e:
            audit_r = {"errors": [f"audit failed: {e}"], "warnings": [],
                       "status": "errors", "slides": 0, "native_tables": 0,
                       "native_charts": 0, "notes_coverage": 0}
            break
        if not audit_r["errors"] or rounds == 3:
            break
        overflow = any("overflow" in e for e in audit_r["errors"])
        if overflow:
            spec["style"]["body_size"] = max(
                14, spec["style"].get("body_size", 20) - 3)
            spec["style"]["title_size"] = max(
                22, spec["style"].get("title_size", 30) - 3)
            try:
                log = build(spec, out_pptx, template, script_out,
                            mapping_out, engine=engine)
            except Exception:
                log = build(spec, out_pptx, None, script_out, mapping_out,
                            engine="stdlib")
            dump_json(spec, os.path.join(out_dir, "spec_used.json"))
        else:
            break
    dump_json(verify_r, os.path.join(out_dir, "verify.json"))
    dump_json(audit_r, os.path.join(out_dir, "audit.json"))
    warnings = list(dict.fromkeys(warnings + audit_r.get("warnings", [])))
    if verify_r.get("errors"):
        msg = ("number-gate errors remain: "
               + "; ".join(verify_r["errors"][:4]))
        if msg not in limits:
            limits.append(msg)
    if audit_r.get("errors"):
        limits.append("audit errors remain after auto-fix: "
                      + "; ".join(audit_r["errors"][:4]))
    try:
        shutil.copyfile(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                     "validate_output.py"),
                        os.path.join(out_dir, "validate_output.py"))
    except Exception:
        pass
    status = "ok" if not limits and not verify_r.get("errors") \
        and not audit_r.get("errors") else "partial"
    paper_info = spec.get("paper", {})
    n_slides = audit_r.get("slides", len(spec.get("slides", [])))
    summary = (f"论文《{paper_info.get('title', '')}》转 {n_slides} 页可编辑"
               f"学术 PPT（背景-方法-结果-结论，spec 来源 {spec_src}，"
               f"引擎 {log.get('engine')}）；原生表格 "
               f"{audit_r.get('native_tables', 0)}、原生图表/形状条形图见 "
               f"audit/build 日志，讲稿备注覆盖 "
               f"{audit_r.get('notes_coverage', 0)}，数字逐字门禁检查 "
               f"{verify_r.get('numbers_checked', 0)} 个、错误 "
               f"{len(verify_r.get('errors', []))} 个"
               + (f"；核心结果（原文逐字）：{headline.rstrip('。')}"
                  if headline else "")
               + "。")
    result = base_result(case_id, status, summary, limits)
    result.update({
        "pptx": "deck.pptx",
        "files": ["deck.pptx", "result.json", "speaker_script.md",
                  "source_mapping.md", "extract.json", "verify.json",
                  "audit.json", "spec_used.json", "validate_output.py"],
        "paper": {"title": paper_info.get("title", ""),
                  "authors": paper_info.get("authors", ""),
                  "source_file": os.path.basename(paper_path)
                  if paper_path else "",
                  "read_method": paper_method},
        "slides": [{"slide": s.get("slide"), "kind": s.get("kind", ""),
                    "title": s.get("title", ""), "source": s.get("source", "")}
                   for s in log.get("slides", [])],
        "structure": [s.get("kind", "") for s in spec.get("slides", [])],
        "slide_count": n_slides,
        "number_verification": {
            "errors": verify_r.get("errors", []),
            "warnings": verify_r.get("warnings", []),
            "numbers_checked": verify_r.get("numbers_checked", 0),
            "derived_numbers": spec.get("derived_numbers", []),
            "mapping": verify_r.get("mapping", [])},
        "audit": {"errors": audit_r.get("errors", []),
                  "warnings": audit_r.get("warnings", []),
                  "native_tables": audit_r.get("native_tables", 0),
                  "native_charts": audit_r.get("native_charts", 0),
                  "notes_coverage": audit_r.get("notes_coverage", 0),
                  "slides": n_slides, "autofix_rounds": rounds},
        "evidence": ["extract.json", "spec_used.json", "verify.json",
                     "audit.json", "deck.pptx.build.json"],
        "warnings": warnings,
        "engine": log.get("engine"),
        "template": os.path.basename(template) if template else None,
        "sources": [os.path.basename(p) for p in
                    ([found["task"]] if found["task"] else [])
                    + ([paper_path] if paper_path else [])
                    + ([template] if template else [])],
        "uncertainty": "; ".join(limits) if limits else "none",
    })
    write_result(out_dir, result, fields)
    return result

# ================= self-test (positive + negatives, no python-pptx needed) =================
def _check_result(out_dir, fields, expect_status=None):
    r = load_json(os.path.join(out_dir, "result.json"))
    assert r.get("case_id"), r
    for f in fields:
        assert f in r and r[f] not in (None, ""), (f, r)
    if expect_status:
        assert r["status"] in expect_status, r["status"]
    return r

def self_test():
    here = os.path.dirname(os.path.abspath(__file__))
    examples = os.path.join(here, "..", "examples")
    fields = ["case_id", "status", "summary", "pptx", "slide_count",
              "speaker_script", "source_mapping", "number_verification",
              "audit", "limits", "files", "custom_field_xyz"]
    case = {"case_id": "selftest-paper-1",
            "output_contract": {"fields": fields}}
    paper_txt = open(os.path.join(examples, "paper_example.txt"),
                     encoding="utf-8").read()
    with tempfile.TemporaryDirectory() as d:
        # 1) spec example via stdlib engine (python-pptx simulated absent)
        spec = load_json(os.path.join(examples, "spec_example.json"))
        out = os.path.join(d, "deck.pptx")
        log = build(spec, out, script_out=os.path.join(d, "script.md"),
                    mapping_out=os.path.join(d, "mapping.md"),
                    engine="stdlib")
        assert log["engine"] == "stdlib_ooxml" and log["slide_count"] >= 8
        from audit_pptx import audit as _audit
        from verify_numbers import verify as _verify
        ar = _audit(out, spec)
        assert ar["status"] == "ok", ar["errors"]
        assert ar["native_tables"] >= 1 and ar["notes_coverage"] >= 0.8, ar
        vr = _verify(paper_txt, spec, deck_path=out)
        assert not vr["errors"], vr["errors"]
        assert "讲稿" in open(os.path.join(d, "script.md"),
                              encoding="utf-8").read()
        print("PASS stdlib build spec_example: audit clean, native table + "
              "shape-bar chart + notes, number gate clean on built deck")
        # 1b) python-pptx engine too, when present
        try:
            import pptx  # noqa: F401
            out2 = os.path.join(d, "deck_pptx.pptx")
            log2 = build(spec, out2, engine="pptx")
            ar2 = _audit(out2, spec)
            assert ar2["native_charts"] >= 1 and not ar2["errors"], ar2
            print("PASS python-pptx build: native chart, audit clean")
        except ImportError:
            print("SKIP python-pptx build (not installed here; stdlib "
                  "engine is the tested path)")
        # 2) pipeline positive: case+task+paper -> ok, contract full
        inp, outd = os.path.join(d, "in1"), os.path.join(d, "out1")
        os.makedirs(inp)
        open(os.path.join(inp, "paper.txt"), "w",
             encoding="utf-8").write(paper_txt)
        open(os.path.join(inp, "task.md"), "w", encoding="utf-8").write(
            "把论文 paper.txt 转成学术汇报 PPT，约 9 页，5 分钟。")
        dump_json(case, os.path.join(inp, "case.json"))
        os.environ["PAPER_PPT_FORCE_STDLIB"] = "1"
        try:
            r = run_pipeline(inp, outd)
        finally:
            del os.environ["PAPER_PPT_FORCE_STDLIB"]
        _check_result(outd, fields, ("partial", "ok"))
        assert os.path.getsize(os.path.join(outd, "deck.pptx")) > 1000
        assert r["slide_count"] >= 8, r
        assert not r["number_verification"]["errors"], r
        assert not r["audit"]["errors"], r
        assert r["audit"]["native_tables"] >= 1, r
        assert "84.6" in r["summary"], r["summary"]
        for f in ("speaker_script.md", "source_mapping.md", "extract.json",
                  "verify.json", "audit.json", "spec_used.json"):
            assert os.path.exists(os.path.join(outd, f)), f
        # auto-draft preserves paper order (method flow is a sequence:
        # 制备 must precede 老化 must precede 焙烧, not score order)
        _spec = load_json(os.path.join(outd, "spec_used.json"))
        _flow = " ".join(f.get("label", "") + f.get("detail", "")
                         for s in _spec["slides"] for f in s.get("flow", []))
        assert _flow.index("制备") < _flow.index("老化") < \
            _flow.index("焙烧"), _flow
        print(f"PASS pipeline positive (no python-pptx): status={r['status']} "
              f"slides={r['slide_count']} engine={r['engine']} "
              f"numbers_checked={r['number_verification']['numbers_checked']}")
        # 3) template + paper -> built on template master
        tpl_spec = {"style": {"title_font": "SimHei", "body_font": "SimSun",
                              "accent_color": "7A1F1F"},
                    "slides": [{"kind": "title", "title": "学院模板样本"}]}
        tpl = os.path.join(d, "学院模板.pptx")
        build(tpl_spec, tpl, engine="stdlib")
        inp3, out3 = os.path.join(d, "in3"), os.path.join(d, "out3")
        os.makedirs(inp3)
        shutil.copyfile(tpl, os.path.join(inp3, "学院模板.pptx"))
        open(os.path.join(inp3, "paper.txt"), "w",
             encoding="utf-8").write(paper_txt)
        open(os.path.join(inp3, "task.md"), "w", encoding="utf-8").write(
            "用学院模板.pptx 模板把论文转成汇报 PPT。")
        dump_json(case, os.path.join(inp3, "case.json"))
        r = run_pipeline(inp3, out3, engine="stdlib")
        _check_result(out3, fields)
        assert r["template"] == "学院模板.pptx" and r["slide_count"] >= 8, r
        assert not r["audit"]["errors"], r
        print("PASS pipeline template+paper: built on template, audit clean")
        # 4) fabricated number in spec override -> gate repair, declared
        bad_spec = json.loads(json.dumps(spec))
        bad_spec["slides"][4]["bullets"].append(
            {"text": "产率达到 99.9%，遥遥领先", "source": "§3"})
        spec_path = os.path.join(d, "bad_spec.json")
        dump_json(bad_spec, spec_path)
        inp4, out4 = os.path.join(d, "in4"), os.path.join(d, "out4")
        os.makedirs(inp4)
        open(os.path.join(inp4, "paper.txt"), "w",
             encoding="utf-8").write(paper_txt)
        open(os.path.join(inp4, "task.md"), "w", encoding="utf-8").write(
            "论文转 PPT。")
        dump_json(case, os.path.join(inp4, "case.json"))
        r = run_pipeline(inp4, out4, spec_override=spec_path, engine="stdlib")
        _check_result(out4, fields, ("partial",))
        assert not r["number_verification"]["errors"], r
        assert any("99.9" in x for x in r["limits"]), r["limits"]
        from _common import deck_texts
        slides_text, _ = deck_texts(os.path.join(out4, "deck.pptx"))
        assert "99.9" not in " ".join(t for s in slides_text for t in s)
        print("PASS fabricated 99.9% repaired out + declared, gate clean")
        # 5) negatives: bad PDF / missing paper / empty input / bad case
        for name, setup in [
            ("bad pdf", lambda i: (
                open(os.path.join(i, "paper.pdf"), "wb").write(b"not a pdf"),
                open(os.path.join(i, "task.md"), "w").write("论文转PPT"),
                dump_json(case, os.path.join(i, "case.json")))),
            ("missing paper", lambda i: (
                open(os.path.join(i, "task.md"), "w").write("论文转PPT"),
                dump_json(case, os.path.join(i, "case.json")))),
            ("bad case.json", lambda i: (
                open(os.path.join(i, "case.json"), "w").write(
                    '{"case_id": "salvaged-7", broken'),
                open(os.path.join(i, "paper.txt"), "w",
                     encoding="utf-8").write(paper_txt),
                open(os.path.join(i, "task.md"), "w").write("论文转PPT"))),
            ("empty input", lambda i: None),
        ]:
            inpN, outN = os.path.join(d, "in_" + name), os.path.join(d, "out_" + name)
            os.makedirs(inpN); setup(inpN)
            r = run_pipeline(inpN, outN, engine="stdlib")  # must not raise
            rr = _check_result(outN, fields if name not in
                               ("bad case.json", "empty input") else [])
            assert rr["status"] == "partial" and rr["limits"], (name, rr)
            assert os.path.exists(os.path.join(outN, "deck.pptx")), name
            assert os.path.exists(os.path.join(outN, "speaker_script.md")), name
            if name == "bad case.json":
                assert rr["case_id"] == "salvaged-7", rr
            print(f"PASS negative {name}: partial + limits, contract-complete "
                  "result + deck + script still delivered")
        # 6) stdlib PDF extraction on a synthetic born-digital PDF
        import zlib as _zlib
        content = ("BT /F1 12 Tf (Synthetic catalyst paper abstract. "
                   "Methanol yield reached 84.6 percent versus 71.2 "
                   "percent for the control group in this study.) Tj ET")
        stream = _zlib.compress(content.encode())
        pdf = (b"%PDF-1.4\n1 0 obj<</Type/Catalog>>endobj\n"
               b"2 0 obj<</Length " + str(len(stream)).encode()
               + b"/Filter/FlateDecode>>stream\n" + stream
               + b"\nendstream endobj\ntrailer<</Root 1 0 R>>\n%%EOF")
        pdf_path = os.path.join(d, "synth.pdf")
        open(pdf_path, "wb").write(pdf)
        from _common import extract_pdf_text_stdlib
        text = extract_pdf_text_stdlib(pdf_path)
        assert "84.6" in text and "Synthetic catalyst" in text, text
        print("PASS stdlib PDF stream extraction (no pdftotext needed)")
    print("self-test OK (stdlib build + pipeline positive/template/repair + "
          "4 negatives + stdlib PDF; python-pptx not required)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("mode", nargs="?", choices=["run", "build"])
    ap.add_argument("--input", default="/input")
    ap.add_argument("--output", default="/app/output")
    ap.add_argument("--spec"); ap.add_argument("--out")
    ap.add_argument("--template"); ap.add_argument("--script-out")
    ap.add_argument("--mapping-out")
    ap.add_argument("--engine", default="auto",
                    choices=["auto", "stdlib", "pptx"])
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if a.mode == "build" or (a.mode is None and a.spec):
        if not a.spec:
            ap.error("--spec required for build")
        out = a.out or "/app/output/deck.pptx"
        out_dir = os.path.dirname(os.path.abspath(out))
        log = build(load_json(a.spec), out, a.template,
                    a.script_out or os.path.join(out_dir, "speaker_script.md"),
                    a.mapping_out or os.path.join(out_dir, "source_mapping.md"),
                    engine=a.engine)
        print(json.dumps(log, ensure_ascii=False, indent=2))
        return 0
    # run (default): never crash without result.json, exit 0 if it exists
    case_id, fields = "unknown", []
    try:
        found = discover(a.input)
        case, _ = read_case_tolerant(found["case"])
        case_id = case.get("case_id") or "unknown"
        fields = contract_field_names(case)
        result = run_pipeline(a.input, a.output, a.spec, engine=a.engine)
    except Exception as e:
        try:
            result = emergency(a.output, case_id, fields,
                               f"{type(e).__name__}: {e}")
        except Exception as e2:
            print(f"FATAL: cannot write result.json: {e2}", file=sys.stderr)
            return 1
    print(json.dumps({"case_id": result.get("case_id"),
                      "status": result.get("status"),
                      "pptx": result.get("pptx"),
                      "slide_count": result.get("slide_count"),
                      "engine": result.get("engine"),
                      "limits": result.get("limits", [])},
                     ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
