"""Shared helpers: OOXML (pptx) stdlib parsing, paper text reading
(txt/md/docx/pdf - pdftotext if present, else pure-stdlib PDF stream
extraction), number inventory, spec/JSON IO, and the v2 crash-proof
contract helpers (atomic result.json, tolerant case.json, contract fill).
Stdlib only - nothing here needs python-pptx."""
import json, os, re, subprocess, sys, unicodedata, zipfile, zlib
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
# Sign variants seen in real papers/PDF extraction: ASCII hyphen, U+2212
# minus, en-dash and fullwidth hyphen; percent may be fullwidth too.
# extract_numbers normalizes every token to ASCII form, so the verbatim
# gate compares values-as-written, not dash glyphs.
_SIGN = r"[+\-\u2212\u2013\uff0d]"
NUMBER_RE = re.compile(
    _SIGN + r"?\d{1,3}(?:[,，]\d{3})+(?:[.．]\d+)?[%％]?"
    r"|" + _SIGN + r"?\d+(?:[.．]\d+)?(?:[eE]" + _SIGN + r"?\d+)?[%％]?")

def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)

def dump_json(obj, path):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    return path

def atomic_dump_json(obj, path):
    """Write JSON via tmp+os.replace: a killed run never leaves half a file."""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)
    return path

# ---------------- paper text reading (incl. stdlib PDF fallback) ----------------
def _pdf_unescape(s):
    out, i = [], 0
    while i < len(s):
        c = s[i]
        if c == "\\" and i + 1 < len(s):
            n = s[i + 1]
            out.append({"n": "\n", "r": "\r", "t": "\t", "b": "\b", "f": "\f",
                        "(": "(", ")": ")", "\\": "\\"}.get(n, n))
            i += 2
        else:
            out.append(c); i += 1
    return "".join(out)

def _pdf_string_bytes(raw):
    """Decode a PDF literal/hex string body to text (utf-16be / latin-1)."""
    if raw.startswith(b"<") and raw.endswith(b">") and not raw.startswith(b"<<"):
        hexs = re.sub(rb"\s+", b"", raw[1:-1])
        if len(hexs) % 2:
            hexs += b"0"
        try:
            data = bytes.fromhex(hexs.decode("ascii"))
        except Exception:
            return ""
    else:
        data = raw
    if data.startswith(b"\xfe\xff"):
        return data[2:].decode("utf-16-be", "replace")
    if len(data) >= 4 and data[0:1] == b"\x00" and data[2:3] == b"\x00":
        return data.decode("utf-16-be", "replace")
    return data.decode("latin-1", "replace")

def extract_pdf_text_stdlib(path):
    """Pure-stdlib PDF text: FlateDecode streams + Tj/TJ/'/\" operators.
    Born-digital papers when pdftotext is absent; CJK subset fonts without
    ToUnicode may yield little - caller checks yield and declares the
    limit instead of inventing text."""
    data = open(path, "rb").read()
    if not data.lstrip().startswith(b"%PDF"):
        raise ValueError("not a PDF file (missing %PDF header)")
    chunks = []
    for m in re.finditer(rb"stream\r?\n(.*?)endstream", data, re.S):
        raw = m.group(1)
        try:
            content = zlib.decompress(raw)
        except Exception:
            content = raw
        if b"Tj" not in content and b"TJ" not in content:
            continue
        text_parts, pending = [], []
        token_re = re.compile(
            rb"\((?:\\.|[^\\()])*\)|<[0-9A-Fa-f\s]+>|\b(Tj|TJ|'|\")\b|"
            rb"(-?\d+(?:\.\d+)?)\s+(?:Td|TD)\b|\bT\*\b")
        for tm in token_re.finditer(content):
            tok = tm.group(0)
            if tok.startswith(b"("):
                pending.append(_pdf_string_bytes(
                    _pdf_unescape(tok[1:-1].decode("latin-1")).encode("latin-1")))
            elif tok.startswith(b"<"):
                pending.append(_pdf_string_bytes(tok))
            elif tm.group(1):
                if pending:
                    text_parts.append("".join(pending)); pending = []
                    text_parts.append("\n")
            else:
                if pending:
                    text_parts.append("".join(pending)); pending = []
                text_parts.append("\n")
        if pending:
            text_parts.append("".join(pending))
        page = "".join(text_parts).strip()
        if page:
            chunks.append(page)
    text = "\n".join(chunks)
    text = re.sub(r"[ \t]+", " ", text)
    return re.sub(r"\n{3,}", "\n\n", text)

def read_paper_text(path):
    """Return (text, method). txt/md direct; docx via zip+xml; pdf via
    pdftotext if installed else pure-stdlib extraction. Raises ValueError
    with an honest limit message when nothing readable comes out."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".txt", ".md", ".markdown", ".text", ""):
        for enc in ("utf-8-sig", "gb18030"):
            try:
                return open(path, encoding=enc).read(), f"text:{enc}"
            except UnicodeDecodeError:
                continue
        raise ValueError(f"cannot decode {path} as utf-8/gb18030")
    if ext == ".docx":
        try:
            with zipfile.ZipFile(path) as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
        except Exception as e:
            raise ValueError(f"docx unreadable ({type(e).__name__}: {e})")
        paras = ["".join(t.text or "" for t in p.iter(f"{{{NS['w']}}}t"))
                 for p in root.iter(f"{{{NS['w']}}}p")]
        text = "\n".join(paras)
        if not text.strip():
            raise ValueError("docx contains no extractable text")
        return text, "docx:zip-xml"
    if ext == ".pdf":
        errors = []
        try:
            out = subprocess.run(["pdftotext", "-layout", path, "-"],
                                 capture_output=True, text=True, timeout=120)
            if out.returncode == 0 and len(out.stdout.strip()) >= 200:
                return out.stdout, "pdf:pdftotext"
            errors.append(f"pdftotext rc={out.returncode} "
                          f"chars={len(out.stdout.strip())}")
        except FileNotFoundError:
            errors.append("pdftotext not installed")
        except Exception as e:
            errors.append(f"pdftotext {type(e).__name__}: {e}")
        try:
            text = extract_pdf_text_stdlib(path)
        except Exception as e:
            errors.append(f"stdlib pdf {type(e).__name__}: {e}")
            text = ""
        if len(text.strip()) >= 200:
            return text, "pdf:stdlib-streams"
        raise ValueError("PDF text extraction failed/low-yield ("
                         + "; ".join(errors)
                         + f"; stdlib chars={len(text.strip())}); paper may be "
                           "scanned/image-only or corrupt - declare this limit, "
                           "never invent paper content")
    raise ValueError(f"unsupported paper format {ext}; use txt/md/docx/pdf")

def read_text_tolerant(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")

def extract_numbers(text):
    """Number tokens normalized to ASCII (fullwidth digits/percent and
    dash-glyph signs folded). A sign immediately after a digit is a
    range/arithmetic separator, not a negative sign: '250-300' yields
    250 and 300 (never -300), so retyping a range with a different dash
    (250–300, 0.1~0.5) cannot trip the verbatim gate and get a correct
    bullet auto-deleted. A sign after space/=/(:/CJK stays negative."""
    text = text or ""
    out = []
    for m in NUMBER_RE.finditer(text):
        tok, start = m.group(0), m.start()
        if tok[:1] in "+-\u2212\u2013\uff0d" and start > 0 \
                and text[start - 1].isdigit():
            tok, start = tok[1:], start + 1
        tok = unicodedata.normalize("NFKC", tok)
        tok = tok.replace("\u2212", "-").replace("\u2013", "-")
        out.append({"token": tok, "start": start, "end": m.end()})
    return out

def normalize_number(token):
    t = unicodedata.normalize("NFKC", str(token)).strip()
    t = t.replace("\u2212", "-").replace("\u2013", "-")
    t = t.replace(",", "").rstrip("%")
    try:
        return float(t)
    except ValueError:
        return None

# ---------------- pptx (OOXML) stdlib parsing ----------------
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

# ---------- contract / crash-proof delivery helpers (v2) ----------
def read_case_tolerant(path):
    """Parse case.json tolerantly -> (case_dict, error_or_None).
    Bad JSON: regex-salvage case_id so delivery can still be addressed."""
    if not path or not os.path.exists(path):
        return {}, "case.json not found"
    try:
        raw = open(path, "rb").read()
    except OSError as e:
        return {}, f"case.json unreadable: {e}"
    text = None
    for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            text = raw.decode(enc); break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode("utf-8", "replace")
    try:
        case = json.loads(text)
        if isinstance(case, dict):
            return case, None
        return {"_raw_case": case}, "case.json root is not an object"
    except Exception as e:
        m = re.search(r'"case_id"\s*:\s*"([^"]+)"', text)
        salvaged = {"case_id": m.group(1)} if m else {}
        return salvaged, (f"case.json invalid JSON ({e}); "
                          f"salvaged case_id={salvaged.get('case_id')}")

def contract_field_names(case):
    """Output-contract field names from the many shapes seen in cases."""
    fields = []
    def add(x):
        if isinstance(x, str) and x and x not in fields:
            fields.append(x)
        elif isinstance(x, dict):
            for k in ("name", "field", "key"):
                if x.get(k):
                    add(x[k]); return
            for k in x:
                add(k)
        elif isinstance(x, (list, tuple)):
            for i in x:
                add(i)
    oc = (case or {}).get("output_contract") if isinstance(case, dict) else None
    if isinstance(oc, dict):
        for key in ("fields", "required_fields", "required", "properties",
                    "outputs"):
            if key in oc:
                add(oc[key])
        if not fields:
            add([k for k in oc if k not in ("type", "description", "format")])
    elif oc is not None:
        add(oc)
    for key in ("required_fields", "output_fields"):
        if isinstance(case, dict) and key in case:
            add(case[key])
    return fields

_PLURAL = ("files", "limits", "warnings", "evidence", "sources", "slides",
           "adaptation", "errors", "items", "results", "notes", "images",
           "tables", "changes", "checkpoints", "assumptions", "structure",
           "mapping", "outline")
_DICTISH = ("style", "audit", "inspect", "metadata", "details", "metrics",
            "fonts", "colors", "paper", "verification", "diagnostics")

def fill_contract(result, fields):
    """Every contract field present with a sensible non-empty value;
    unknown keys get a typed placeholder, never a fabricated fact."""
    for f in fields or []:
        if f in result and result[f] not in (None, ""):
            continue
        low = f.lower()
        if low == "case_id":
            result[f] = result.get("case_id") or "unknown"
        elif low in ("status", "result_status"):
            result[f] = result.get("status") or "partial"
        elif any(k in low for k in ("pptx", "deck", "output_file", "file_path")):
            result[f] = result.get("pptx") or "not_reported"
        elif "script" in low:
            result[f] = result.get("speaker_script") or "not_reported"
        elif "mapping" in low and "source" in low:
            result[f] = result.get("source_mapping") or "not_reported"
        elif any(low.endswith(k) or k in low for k in _PLURAL):
            result[f] = result.get(f) or []
        elif any(k in low for k in _DICTISH):
            result[f] = result.get(f) or {}
        elif low.startswith(("is_", "has_", "page_numbers")):
            result[f] = bool(result.get(f))
        elif any(k in low for k in ("count", "number", "total", "pages")):
            result[f] = result.get("slide_count", 0)
        elif "summary" in low or "conclusion" in low:
            result[f] = result.get("summary") or "not_reported"
        elif "method" in low:
            result[f] = result.get("method") or "not_reported"
        else:
            result[f] = "not_reported"
    return result
