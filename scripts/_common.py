"""Shared helpers: OOXML (pptx) stdlib parsing, paper text reading,
number inventory, spec/JSON IO. Stdlib only."""
import json, os, re, subprocess, sys, zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
}
EMU_PER_INCH = 914400
PLACEHOLDER_PATTERNS = [
    r"lorem ipsum", r"click to (add|edit)", r"点击(此处)?(添加|编辑|输入)",
    r"\bxxx+\b", r"\bTODO\b", r"\bTBD\b", r"待补充", r"占位",
    r"\[.*?(title|text|标题|内容).*?\]", r"your (title|text|name) here", r"在此输入",
]
# A numeric token as written in a paper: sign, thousands commas, decimals,
# percent. Scientific notation kept whole. Ranges split into two tokens.
NUMBER_RE = re.compile(
    r"[+\-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?%?"
    r"|[+\-]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?%?")

def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)

def dump_json(obj, path):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    return path

def read_paper_text(path):
    """Return (text, method). txt/md direct; docx via zip+xml; pdf via
    pdftotext if installed. Raises ValueError with an honest limit message."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".txt", ".md", ".markdown", ".text", ""):
        for enc in ("utf-8-sig", "gb18030"):
            try:
                return open(path, encoding=enc).read(), f"text:{enc}"
            except UnicodeDecodeError:
                continue
        raise ValueError(f"cannot decode {path} as utf-8/gb18030")
    if ext == ".docx":
        with zipfile.ZipFile(path) as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
        paras = []
        for p in root.iter(f"{{{NS['w']}}}p"):
            paras.append("".join(t.text or "" for t in p.iter(f"{{{NS['w']}}}t")))
        return "\n".join(paras), "docx:zip-xml"
    if ext == ".pdf":
        try:
            out = subprocess.run(["pdftotext", "-layout", path, "-"],
                                 capture_output=True, text=True, timeout=120)
        except FileNotFoundError:
            raise ValueError("PDF input but pdftotext not installed; "
                             "check environment/resources.yaml, else ask for "
                             "paper text/txt or declare this limit")
        if out.returncode != 0 or not out.stdout.strip():
            raise ValueError(f"pdftotext failed rc={out.returncode}: {out.stderr[:200]}")
        return out.stdout, "pdf:pdftotext"
    raise ValueError(f"unsupported paper format {ext}; use txt/md/docx/pdf")

def extract_numbers(text):
    """All numeric tokens verbatim, in order (with char offsets)."""
    return [{"token": m.group(0), "start": m.start(), "end": m.end()}
            for m in NUMBER_RE.finditer(text or "")]

def normalize_number(token):
    """Numeric value for equivalence checks; None if unparseable."""
    t = str(token).strip().replace(",", "").rstrip("%")
    try:
        return float(t)
    except ValueError:
        return None

def slide_parts(zf):
    names = [n for n in zf.namelist()
             if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", n).group(1)))

def notes_parts(zf):
    names = [n for n in zf.namelist()
             if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", n).group(1)))

def parse_xml(zf, name):
    return ET.fromstring(zf.read(name))

def shape_text(sp):
    # Join paragraphs (incl. table cells) with a space so adjacent cell
    # values never fuse into a fake number ("71.2"+"88.5" -> "71.288.5").
    paras = ["".join(t.text or "" for t in p.iter(f"{{{NS['a']}}}t"))
             for p in sp.iter(f"{{{NS['a']}}}p")]
    return " ".join(paras) if paras else "".join(
        t.text or "" for t in sp.iter(f"{{{NS['a']}}}t"))

def iter_shapes(root):
    for tag, kind in (("sp", "shape"), ("pic", "picture"),
                      ("graphicFrame", "frame"), ("cxnSp", "connector")):
        for el in root.iter(f"{{{NS['p']}}}{tag}"):
            yield kind, el

def placeholder_type(sp):
    ph = sp.find(f".//{{{NS['p']}}}ph")
    return ph.get("type", "body") if ph is not None else None

def shape_box(sp):
    # graphicFrame uses p:xfrm, shapes a:xfrm; both contain a:off/a:ext
    off = sp.find(f".//{{{NS['a']}}}off")
    ext = sp.find(f".//{{{NS['a']}}}ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x", 0)), int(off.get("y", 0)),
            int(ext.get("cx", 0)), int(ext.get("cy", 0)))

def run_fonts_sizes(root):
    out = []
    for r in root.iter(f"{{{NS['a']}}}r"):
        rpr = r.find(f"{{{NS['a']}}}rPr")
        name, size = None, None
        if rpr is not None:
            latin = rpr.find(f"{{{NS['a']}}}latin")
            ea = rpr.find(f"{{{NS['a']}}}ea")
            name = (latin.get("typeface") if latin is not None else None) or \
                   (ea.get("typeface") if ea is not None else None)
            if rpr.get("sz"):
                size = int(rpr.get("sz")) / 100.0
        text = "".join(t.text or "" for t in r.iter(f"{{{NS['a']}}}t"))
        if text.strip():
            out.append((name, size, text))
    return out

def theme_fonts_colors(zf):
    fonts, colors = {}, {}
    for name in zf.namelist():
        if re.fullmatch(r"ppt/theme/theme\d+\.xml", name):
            root = parse_xml(zf, name)
            for tag, key in (("majorFont", "major"), ("minorFont", "minor")):
                el = root.find(f".//{{{NS['a']}}}{tag}/{{{NS['a']}}}latin")
                ea = root.find(f".//{{{NS['a']}}}{tag}/{{{NS['a']}}}ea")
                fonts[key] = (el.get("typeface") if el is not None else None) or \
                             (ea.get("typeface") if ea is not None else None)
            scheme = root.find(f".//{{{NS['a']}}}clrScheme")
            if scheme is not None:
                for child in scheme:
                    srgb = child.find(f"{{{NS['a']}}}srgbClr")
                    sysc = child.find(f"{{{NS['a']}}}sysClr")
                    colors[child.tag.split("}")[1]] = (
                        srgb.get("val") if srgb is not None else
                        sysc.get("lastClr") if sysc is not None else None)
            break
    return fonts, colors

def slide_size(zf):
    root = parse_xml(zf, "ppt/presentation.xml")
    sz = root.find(f".//{{{NS['p']}}}sldSz")
    if sz is None:
        return None
    return int(sz.get("cx")), int(sz.get("cy"))

def est_text_overflow(text, box, font_pt):
    """Heuristic lines-needed / lines-that-fit; >1 = likely overflow."""
    if not box or not (text or "").strip():
        return 0.0
    _, _, cx, cy = box
    w_in, h_in = cx / EMU_PER_INCH, cy / EMU_PER_INCH
    if w_in <= 0 or h_in <= 0:
        return 0.0
    pt = font_pt or 18.0
    char_w = pt * 0.0075
    lines = 0
    for para in text.split("\n"):
        width = sum(2.0 if ord(c) > 0x2E7F else 1.0 for c in para) * char_w
        lines += max(1, -(-int(width * 100) // max(1, int(w_in * 92))))
    line_h = pt * 1.25 / 72.0
    return lines / max(1.0, h_in / line_h)

def placeholder_residue(text):
    low = (text or "").lower()
    return [p for p in PLACEHOLDER_PATTERNS if re.search(p, low)]

def deck_texts(path):
    """Per-slide visible text + notes text, stdlib only."""
    slides, notes = [], []
    with zipfile.ZipFile(path) as zf:
        for name in slide_parts(zf):
            root = parse_xml(zf, name)
            slides.append([shape_text(sp) for _, sp in iter_shapes(root)])
        for name in notes_parts(zf):
            root = parse_xml(zf, name)
            notes.append(" ".join(shape_text(sp) for _, sp in iter_shapes(root)))
    return slides, notes

def fail(msg):
    print(f"ERROR: {msg}", file=sys.stderr)
    return 1
