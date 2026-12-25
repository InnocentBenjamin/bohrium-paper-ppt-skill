#!/usr/bin/env python3
"""Programmatic self-check of a paper deck (stdlib only): placeholder
residue, empty placeholders, overflow heuristic, full-slide pictures
(not editable), native table/chart/shape counts, speaker-notes coverage,
论文来源 line coverage, background-method-results-conclusion structure,
font consistency vs spec.
Usage: audit_pptx.py DECK.pptx [--spec spec.json] [--out audit.json] | --self-test
Exit 0 = no errors (warnings allowed), 1 = errors found."""
import argparse, json, os, re, sys, tempfile, zipfile
from collections import Counter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (deck_texts, dump_json, est_text_overflow, iter_shapes,
                     notes_parts, parse_xml, placeholder_residue,
                     placeholder_type, run_fonts_sizes, shape_box, shape_text,
                     slide_parts, slide_size, theme_fonts_colors, EMU_PER_INCH)

STRUCTURE = [("background", r"背景|引言|background|introduction"),
             ("method", r"方法|method"),
             ("results", r"结果|result"),
             ("conclusion", r"结论|总结|conclusion")]

def audit(path, spec=None):
    spec = spec or {}
    style = spec.get("style", {})
    allowed = {f for f in (style.get("title_font"), style.get("body_font")) if f}
    errors, warnings, per_slide = [], [], []
    native_tables = native_charts = 0
    with zipfile.ZipFile(path) as zf:
        size = slide_size(zf)
        theme_fonts, _ = theme_fonts_colors(zf)
        if not allowed:
            allowed = {v for v in theme_fonts.values() if v}
        fonts_seen = Counter()
        chart_parts = [n for n in zf.namelist()
                       if re.fullmatch(r"ppt/charts/chart\d+\.xml", n)]
        native_charts = len(chart_parts)
        all_text = []
        for idx, name in enumerate(slide_parts(zf), 1):
            root = parse_xml(zf, name)
            issues, native_text, pictures, full_pic = [], 0, 0, False
            slide_text = []
            for kind, sp in iter_shapes(root):
                text = shape_text(sp)
                slide_text.append(text)
                ph, box = placeholder_type(sp), shape_box(sp)
                if kind == "picture":
                    pictures += 1
                    if size and box and box[2] >= size[0] * 0.92 and box[3] >= size[1] * 0.92:
                        full_pic = True
                if kind == "frame" and sp.find(
                        ".//{http://schemas.openxmlformats.org/drawingml/2006/main}tbl") is not None:
                    native_tables += 1
                if text.strip():
                    native_text += 1
                if ph and ph not in ("dt", "ftr", "sldNum") and not text.strip():
                    issues.append(f"empty placeholder type={ph}")
                for pat in placeholder_residue(text):
                    issues.append(f"placeholder residue /{pat}/ in {text[:40]!r}")
                sizes = [s for _, s, _ in run_fonts_sizes(sp) if s]
                ratio = est_text_overflow(text, box, max(sizes) if sizes else None)
                if ratio > 1.15:
                    issues.append(f"likely text overflow ratio={ratio:.2f} {text[:40]!r}")
                elif ratio > 1.0:
                    warnings.append(f"slide {idx}: borderline overflow ratio={ratio:.2f}")
                if size and box and (box[0] < -9144 or box[1] < -9144 or
                                     box[0] + box[2] > size[0] + 91440 or
                                     box[1] + box[3] > size[1] + 91440):
                    issues.append("shape extends beyond slide bounds")
            for fname, _, _ in run_fonts_sizes(root):
                if fname:
                    fonts_seen[fname] += 1
            if full_pic and native_text == 0:
                issues.append("full-slide picture with no native text (not editable)")
            if idx > 1 and not any("论文来源" in t or "Source" in t for t in slide_text):
                warnings.append(f"slide {idx}: no 论文来源 source line")
            all_text.append(" ".join(slide_text))
            errors += [f"slide {idx}: {i}" for i in issues]
            per_slide.append({"slide": idx, "native_text_shapes": native_text,
                              "pictures": pictures, "issues": issues})
        notes_count = len(notes_parts(zf))
    _slides, notes = deck_texts(path)
    notes_with_text = sum(1 for n in notes if len(n.strip()) > 10)
    n_slides = len(per_slide)
    notes_coverage = round(notes_with_text / n_slides, 2) if n_slides else 0
    if n_slides > 1 and notes_coverage < 0.7:
        warnings.append(f"speaker notes coverage {notes_coverage} (<0.7)")
    joined = " ".join(all_text)
    structure = {k: bool(re.search(p, joined, re.I)) for k, p in STRUCTURE}
    for k, ok in structure.items():
        if not ok:
            warnings.append(f"structure: no {k} slide detected in deck text")
    stray = {f: c for f, c in fonts_seen.items()
             if allowed and f not in allowed and not f.startswith("+")}
    if stray:
        warnings.append(f"fonts outside spec set {sorted(allowed)}: {stray}")
    return {"file": os.path.basename(path), "slides": n_slides,
            "slide_size_in": [round(size[0] / EMU_PER_INCH, 3),
                              round(size[1] / EMU_PER_INCH, 3)] if size else None,
            "native_tables": native_tables, "native_charts": native_charts,
            "notes_slides": notes_count, "notes_coverage": notes_coverage,
            "structure": structure, "theme_fonts": theme_fonts,
            "fonts_seen": dict(fonts_seen), "errors": errors,
            "warnings": warnings, "per_slide": per_slide,
            "status": "ok" if not errors else "errors"}

def self_test():
    # decks built with the stdlib engine: audit must work with no pptx lib
    from build_deck import build
    with tempfile.TemporaryDirectory() as d:
        good = os.path.join(d, "good.pptx")
        spec = {"paper": {"title": "结果 Results"}, "style": {},
                "slides": [
                    {"kind": "title", "title": "结果 Results",
                     "notes": "讲稿：开场介绍。"},
                    {"kind": "results", "title": "结果：产率提升",
                     "source": "§3", "bullets": ["产率 84.6%"],
                     "notes": "讲稿：介绍结果，产率 84.6%。"}]}
        build(spec, good, engine="stdlib")
        assert audit(good, spec)["status"] == "ok", audit(good, spec)
        bad = os.path.join(d, "bad.pptx")
        bad_spec = {"paper": {"title": "x"}, "style": {},
                    "slides": [{"kind": "background",
                                "title": "Click to add title TODO",
                                "source": "§1", "bullets": ["正文"],
                                "notes": "讲稿。"}]}
        build(bad_spec, bad, engine="stdlib")
        r = audit(bad, bad_spec)
        assert r["status"] == "errors" and len(r["errors"]) >= 1, r
    print("self-test OK (audit: clean stdlib deck passes, residue flagged; "
          "python-pptx not needed)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck", nargs="?")
    ap.add_argument("--spec"); ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not a.deck:
        ap.error("deck required")
    spec = json.load(open(a.spec, encoding="utf-8")) if a.spec else None
    r = audit(a.deck, spec)
    if a.out:
        dump_json(r, a.out)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0 if r["status"] == "ok" else 1

if __name__ == "__main__":
    raise SystemExit(main())
