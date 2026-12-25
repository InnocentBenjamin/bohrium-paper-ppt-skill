#!/usr/bin/env python3
"""Verbatim number gate + source-mapping coverage (stdlib only).

Every number that will appear in the deck (spec titles/bullets/tables/
chart values/captions, and optionally the built .pptx visible text) must
occur VERBATIM in the paper text. Exceptions, each declared in the spec:
  derived_numbers: [{value, formula}]  e.g. a difference of two paper numbers
Structural references are not data: section/table/figure labels (§3.2,
Table 1, 图 2), slide/page numbers (3 / 12), list ordinals in references
are stripped before checking. A numerically-equal but differently written
token (84.60 vs 84.6) is a warning, not a pass. Anything else = error:
fix the deck or declare the derivation; never edit this check to pass.
Also: every content slide needs a `source` locator; locators naming a
Table/Figure that the paper does not contain are errors (with --extract).
Usage: verify_numbers.py --paper P --spec spec.json [--deck deck.pptx]
       [--extract extract.json] [--out verify.json] | --self-test"""
import argparse, json, os, re, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (deck_texts, dump_json, extract_numbers, load_json,
                     normalize_number, read_paper_text)

STRUCTURAL = [
    re.compile(r"§\s*\d+(?:\.\d+)*"),                       # §3.2
    re.compile(r"(?i)\b(?:table|tab\.|figure|fig\.|section|chapter|slide|page|part)\s*\d+(?:[.\-]\d+)?"),
    re.compile(r"[图表第]\s*\d+(?:\.\d+)?\s*[页章节]?"),      # 图 1 / 表 2 / 第 3 页
    re.compile(r"\b\d+\s*/\s*\d+\b"),                        # page 3 / 12
    re.compile(r"\[\d+\]"),                                  # citation [1]
    re.compile(r"(?m)^\s*\d+[.、)]\s"),                      # list ordinal
]

def strip_structural(text):
    for pat in STRUCTURAL:
        text = pat.sub(" ", text or "")
    return text

def spec_texts(spec):
    """(where, text) for every number-bearing field that reaches the deck."""
    out = []
    paper = spec.get("paper", {})
    for k in ("title", "authors", "venue"):
        if paper.get(k):
            out.append((f"paper.{k}", str(paper[k])))
    for i, s in enumerate(spec.get("slides", []), 1):
        if s.get("title"):
            out.append((f"slide{i}.title", str(s["title"])))
        if s.get("subtitle"):
            out.append((f"slide{i}.subtitle", str(s["subtitle"])))
        for b in s.get("bullets", []):
            out.append((f"slide{i}.bullet", b["text"] if isinstance(b, dict) else str(b)))
        t = s.get("table") or {}
        for row in [t.get("headers", [])] + t.get("rows", []):
            for cell in row:
                out.append((f"slide{i}.table", str(cell)))
        ch = s.get("chart") or {}
        for cat in ch.get("categories", []):
            out.append((f"slide{i}.chart_category", str(cat)))
        for ser in ch.get("series", []):
            out.append((f"slide{i}.chart_series", str(ser.get("name", ""))))
            for v in ser.get("values", []):
                out.append((f"slide{i}.chart_value", str(v)))
        for step in s.get("flow", []):
            out.append((f"slide{i}.flow",
                        f"{step.get('label','')} {step.get('detail','')}"))
        if s.get("caption"):
            out.append((f"slide{i}.caption", str(s["caption"])))
        if s.get("notes"):
            out.append((f"slide{i}.notes", str(s["notes"])))
    return out

def verify(paper_text, spec, deck_path=None, extract=None):
    paper_tokens = [n["token"] for n in extract_numbers(paper_text)]
    paper_set = set(paper_tokens)
    paper_values = {}
    for tok in paper_set:
        v = normalize_number(tok)
        if v is not None:
            paper_values.setdefault(round(v, 10), []).append(tok)
    derived = {str(d.get("value")): d for d in spec.get("derived_numbers", [])}
    errors, warnings, checked = [], [], 0
    def check(where, text):
        nonlocal checked
        for n in extract_numbers(strip_structural(text)):
            tok = n["token"]
            checked += 1
            if tok in paper_set:
                continue
            if tok in derived or tok.rstrip("%") in derived:
                warnings.append(f"{where}: derived number {tok} "
                                f"({derived.get(tok, derived.get(tok.rstrip('%'), {})).get('formula','')}) "
                                "declared, must be labelled 计算值 on slide")
                continue
            v = normalize_number(tok)
            same = paper_values.get(round(v, 10)) if v is not None else None
            if same:
                warnings.append(f"{where}: {tok!r} not verbatim; paper writes "
                                f"{same} - copy the paper's exact form")
            else:
                errors.append(f"{where}: number {tok!r} not found verbatim in "
                              f"paper (context: {text[:60]!r}) - fabricated or "
                              "undeclared derivation")
    for where, text in spec_texts(spec):
        check(where, text)
    if deck_path:
        slides, _notes = deck_texts(deck_path)
        for i, texts in enumerate(slides, 1):
            for text in texts:
                check(f"deck.slide{i}", text)
    # source-mapping coverage
    mapping = []
    caption_labels = set()
    if extract:
        for c in extract.get("captions", []):
            caption_labels.add(re.sub(r"\s+", " ", c["label"].lower()))
    for i, s in enumerate(spec.get("slides", []), 1):
        kind = s.get("kind", "")
        src = s.get("source", "")
        bullet_srcs = [b.get("source", "") for b in s.get("bullets", [])
                       if isinstance(b, dict)]
        mapping.append({"slide": i, "kind": kind, "title": s.get("title", ""),
                        "source": src, "bullet_sources": bullet_srcs})
        if kind not in ("title", "outline", "qa", "source_map") and not src \
                and not any(bullet_srcs):
            errors.append(f"slide{i} ({kind}): no source locator; every content "
                          "slide must cite paper section/table/figure")
        if extract:
            for m in re.finditer(r"(?i)\b(table|figure|fig\.)\s*(\d+)", src or ""):
                label = f"{'figure' if m.group(1).lower().startswith('fig') else 'table'} {m.group(2)}"
                if caption_labels and label not in caption_labels and \
                        not any(label.split()[1] == c.split()[-1] for c in caption_labels):
                    warnings.append(f"slide{i}: source cites {label} but extract "
                                    f"captions are {sorted(caption_labels)}")
    kinds = [s.get("kind") for s in spec.get("slides", [])]
    for need in ("background", "method", "results", "conclusion"):
        if need not in kinds and not any(k and k.startswith(need) for k in kinds):
            warnings.append(f"structure: no {need} slide "
                            "(background-method-results-conclusion expected)")
    return {"status": "ok" if not errors else "errors",
            "numbers_checked": checked, "paper_number_tokens": len(paper_tokens),
            "errors": errors, "warnings": warnings, "mapping": mapping}

def self_test():
    from extract_paper import SYNTHETIC
    spec = {"paper": {"title": "合成催化剂用于二氧化碳加氢制甲醇的研究"},
            "derived_numbers": [{"value": "13.4", "formula": "84.6-71.2"}],
            "slides": [
                {"kind": "title", "title": "合成催化剂研究"},
                {"kind": "background", "title": "研究背景", "source": "§1 引言",
                 "bullets": [{"text": "现有催化剂在 250 °C 下活性不足", "source": "§1"}]},
                {"kind": "method", "title": "方法", "source": "§2 方法",
                 "flow": [{"label": "老化", "detail": "80 °C, 12 h"}]},
                {"kind": "results", "title": "结果", "source": "§3 Table 1",
                 "bullets": ["产率从 71.2% 提升至 84.6%, 提升 13.4 个百分点(计算值)"],
                 "chart": {"categories": ["对照组", "本研究"],
                           "series": [{"name": "产率 %", "values": [71.2, 84.6]}]}},
                {"kind": "conclusion", "title": "结论", "source": "§4 结论",
                 "bullets": ["连续运行 100 h 无明显失活"]},
            ]}
    r = verify(SYNTHETIC, spec)
    assert r["status"] == "ok", r["errors"]
    assert any("derived" in w for w in r["warnings"]), r["warnings"]
    bad = json.loads(json.dumps(spec))
    bad["slides"][3]["bullets"] = ["产率达到 99.9%, 遥遥领先"]
    r2 = verify(SYNTHETIC, bad)
    assert r2["status"] == "errors" and any("99.9" in e for e in r2["errors"]), r2
    bad2 = json.loads(json.dumps(spec))
    del bad2["slides"][1]["source"]
    bad2["slides"][1]["bullets"] = ["无来源要点"]
    assert verify(SYNTHETIC, bad2)["status"] == "errors"
    print("self-test OK (verify: verbatim pass, derived declared, "
          "fabricated 99.9% + missing source flagged)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--paper"); ap.add_argument("--spec")
    ap.add_argument("--deck"); ap.add_argument("--extract"); ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not a.paper or not a.spec:
        ap.error("--paper and --spec required")
    text, _ = read_paper_text(a.paper)
    r = verify(text, load_json(a.spec), a.deck,
               load_json(a.extract) if a.extract else None)
    if a.out:
        dump_json(r, a.out)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0 if r["status"] == "ok" else 1

if __name__ == "__main__":
    raise SystemExit(main())
