#!/usr/bin/env python3
"""Extract a paper into a source-anchored inventory (stdlib only):
title/authors guess, abstract, sections (background/method/results/
conclusion classification), every number verbatim with its sentence +
section, table/figure captions, markdown tables.
This inventory is the ONLY source the deck may cite; verify_numbers.py
checks the deck against the same paper text.
Usage: extract_paper.py PAPER.txt|md|docx|pdf [--out extract.json] | --self-test"""
import argparse, json, os, re, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import dump_json, extract_numbers, read_paper_text

SECTION_KINDS = [
    ("abstract", r"abstract|摘要"),
    # 前言/序言 are as common as 引言 in Chinese papers; bare 实验 and
    # Experimental (Section/Procedures) are the standard method heading
    # in chemistry/materials papers. Missing them left the auto-drafted
    # method slide blank and the background slide falsely 原文未报告.
    ("background", r"introduction|background|引言|前言|序言|绪论|背景|研究现状|related work|文献综述"),
    ("method", r"method|material|experiment|方法|材料|实验|试验|模型|算法|制备|合成路线"),
    ("results", r"result|结果|表征|性能(测试|评价)|分析与讨论"),
    ("discussion", r"discussion|讨论"),
    ("conclusion", r"conclusion|结论|总结|展望|concluding"),
    ("references", r"references|参考文献"),
    ("acknowledgement", r"acknowledg|致谢"),
]
# Result-bearing headings win over the broad method patterns above, so
# 实验结果 / Experimental Results / 结果与讨论 never become "method".
_RESULTS_FIRST = re.compile(
    r"实验结果|试验结果|结果与讨论|分析与讨论|experimental\s+results|"
    r"results?\s+and\s+discussion", re.I)
# Inline abstract: 摘要：本文… / Abstract: This paper… on one line.
_INLINE_ABSTRACT = re.compile(
    r"^\s*[\[【]?\s*(?:摘要|abstract)\s*[\]】]?\s*[:：—–-]\s*(.+)$", re.I)
_KEYWORDS = re.compile(r"^\s*(?:关键词|keywords?)\s*[:：]", re.I)
# Journal front-matter lines that precede the real title in PDF text.
_HEADER_LINE = re.compile(
    r"doi\s*[:：]|issn|https?://|©|copyright|received\b|accepted\b|"
    r"available online|第\s*\d+\s*[卷期]|vol\.?\s*\d+|volume\s+\d+|"
    r"\b(?:19|20)\d{2}\b\s*[,，][^。！？]{0,30}\b\d+\s*[-–]\s*\d+\b", re.I)
HEADING_RE = re.compile(
    r"^(?:#{1,4}\s*)?(?:\d+(?:\.\d+)*\.?\s+|[一二三四五六七八九十]+[、.]\s*)?"
    r"([A-Za-z][A-Za-z &/\-]{2,60}|[\u4e00-\u9fff]{2,24})\s*$")
CAPTION_RE = re.compile(
    r"^\s*(Table|Tab\.|Figure|Fig\.|表|图)\s*([0-9]+(?:[.\-][0-9]+)?)\s*[.:：]?\s*(.*)$", re.I)

def classify(heading):
    low = heading.lower()
    if _RESULTS_FIRST.search(low):
        return "results"
    for kind, pat in SECTION_KINDS:
        if re.search(pat, low, re.I):
            return kind
    return "other"

def is_heading(line):
    s = line.strip()
    if not s or len(s) > 80:
        return None
    if s.startswith("#"):
        return s.lstrip("#").strip()
    m = HEADING_RE.match(s)
    if not m:
        return None
    head = m.group(1).strip()
    # numbered heading or known section word = heading; bare prose is not
    if re.match(r"^(?:\d+(?:\.\d+)*\.?\s+|[一二三四五六七八九十]+[、.]\s*)", s):
        return s
    if classify(head) != "other":
        return s
    return None

def sentences(text):
    parts = re.split(r"(?<=[。！？])\s*|(?<=[.!?])\s+",
                     text.replace("\n", " "))
    return [p.strip() for p in parts if p.strip()]

def extract(path):
    text, method = read_paper_text(path)
    lines = [ln.rstrip() for ln in text.splitlines()]
    nonempty = [ln.strip() for ln in lines if ln.strip()]
    # Skip journal front-matter (DOI/ISSN/year-volume-pages header lines)
    # so the title slide/footer carry the paper title, not the masthead.
    # Guarded: at most 3 lines, and only while a plausible title remains.
    ti = 0
    while ti < min(3, len(nonempty) - 1) and len(nonempty[ti]) < 120 \
            and _HEADER_LINE.search(nonempty[ti]) \
            and not _INLINE_ABSTRACT.match(nonempty[ti]):
        ti += 1
    title = nonempty[ti].lstrip("#").strip() if nonempty else ""
    authors = ""
    if ti + 1 < len(nonempty) and len(nonempty[ti + 1]) < 160 and \
            not is_heading(nonempty[ti + 1]) \
            and not _HEADER_LINE.search(nonempty[ti + 1]) \
            and not _INLINE_ABSTRACT.match(nonempty[ti + 1]) \
            and not re.search(r"[。！？.!?]\s*$", nonempty[ti + 1]):
        authors = nonempty[ti + 1]
    sections, current = [], {"heading": "(preamble)", "kind": "preamble", "lines": []}
    for ln in lines:
        if _KEYWORDS.match(ln):
            continue  # keyword list is not a claim sentence
        m_abs = _INLINE_ABSTRACT.match(ln)
        if m_abs and len(m_abs.group(1).strip()) >= 20:
            sections.append(current)
            current = {"heading": "摘要", "kind": "abstract",
                       "lines": [m_abs.group(1).strip()]}
            continue
        head = is_heading(ln)
        if head and ln.strip().lstrip("#").strip() != title:
            sections.append(current)
            current = {"heading": head, "kind": classify(head), "lines": []}
        else:
            current["lines"].append(ln)
    sections.append(current)
    out_sections, numbers, captions, tables = [], [], [], []
    for sec in sections:
        body = "\n".join(sec["lines"]).strip()
        if not body and sec["kind"] == "preamble":
            continue
        sents = sentences(body)
        sec_numbers = []
        for sent in sents:
            for n in extract_numbers(sent):
                entry = {"token": n["token"], "section": sec["heading"],
                         "kind": sec["kind"], "context": sent[:220]}
                numbers.append(entry)
                sec_numbers.append(n["token"])
        for ln in sec["lines"]:
            m = CAPTION_RE.match(ln)
            if m:
                captions.append({"label": f"{m.group(1)} {m.group(2)}",
                                 "caption": ln.strip()[:220],
                                 "section": sec["heading"]})
        # markdown tables: consecutive |...| lines
        buf = []
        for ln in sec["lines"] + [""]:
            if ln.strip().startswith("|") and ln.strip().endswith("|"):
                buf.append([c.strip() for c in ln.strip().strip("|").split("|")])
            elif buf:
                rows = [r for r in buf if not all(re.fullmatch(r":?-{2,}:?", c or "-") for c in r)]
                if len(rows) >= 2:
                    tables.append({"section": sec["heading"],
                                   "headers": rows[0], "rows": rows[1:]})
                buf = []
        out_sections.append({
            "heading": sec["heading"], "kind": sec["kind"],
            "chars": len(body), "sentences": sents[:40],
            "numbers": sec_numbers})
    abstract = next((s for s in out_sections if s["kind"] == "abstract"), None)
    kinds_present = sorted({s["kind"] for s in out_sections})
    outline = []
    for kind, label in (("background", "研究背景与问题"), ("method", "方法"),
                        ("results", "结果"), ("discussion", "讨论"),
                        ("conclusion", "结论")):
        secs = [s["heading"] for s in out_sections if s["kind"] == kind]
        outline.append({"kind": kind, "slide_label": label,
                        "paper_sections": secs,
                        "present": bool(secs)})
    return {
        "source_file": os.path.basename(path), "read_method": method,
        "title": title, "authors_guess": authors,
        "abstract_sentences": abstract["sentences"] if abstract else [],
        "sections": out_sections, "kinds_present": kinds_present,
        "numbers": numbers, "number_count": len(numbers),
        "captions": captions, "markdown_tables": tables,
        "suggested_outline": outline,
        "limits": ([] if abstract else ["no abstract section detected"]) +
                  [f"no {o['kind']} section detected; deck must declare, not invent"
                   for o in outline if not o["present"] and o["kind"] != "discussion"],
    }

SYNTHETIC = """合成催化剂用于二氧化碳加氢制甲醇的研究
张三, 李四 (北京化工大学, 合成示例)
Abstract
本文合成了一种铜锌催化剂。实验表明甲醇产率达到 84.6%, 高于对照组的 71.2%。
1 引言
二氧化碳加氢是碳减排的重要路线。现有催化剂在 250 °C 下活性不足, 本研究提出新方案。
2 方法
采用共沉淀法制备催化剂, 在 80 °C 老化 12 h, 随后于 350 °C 焙烧 4 h。
反应在固定床中进行, 压力 3.0 MPa, 空速 6000 mL/(g·h)。
3 结果
Table 1 不同催化剂的甲醇产率
| 催化剂 | 产率 % | 选择性 % |
|---|---|---|
| 对照组 | 71.2 | 88.5 |
| 本研究 | 84.6 | 92.3 |
如图 1 所示, 本研究催化剂产率 84.6%, 选择性 92.3%, 连续运行 100 h 无明显失活。
4 结论
新催化剂将甲醇产率从 71.2% 提升至 84.6%, 具有应用潜力。
参考文献
[1] Synthetic reference, 2026.
"""

def self_test():
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "paper.txt")
        open(p, "w", encoding="utf-8").write(SYNTHETIC)
        r = extract(p)
        assert r["title"].startswith("合成催化剂"), r["title"]
        kinds = {s["kind"] for s in r["sections"]}
        assert {"abstract", "background", "method", "results", "conclusion"} <= kinds, kinds
        tokens = [n["token"] for n in r["numbers"]]
        assert "84.6%" in tokens and "71.2%" in tokens and "3.0" in tokens, tokens
        assert any("84.6" in n["context"] for n in r["numbers"])
        assert r["markdown_tables"] and r["markdown_tables"][0]["rows"][1][1] == "84.6"
        assert any(c["label"].lower().startswith("table") for c in r["captions"]), r["captions"]
        assert all(o["present"] for o in r["suggested_outline"] if o["kind"] != "discussion")
    print("self-test OK (extract: sections/numbers/captions/md-table/outline)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("paper", nargs="?")
    ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not a.paper:
        ap.error("paper required")
    try:
        r = extract(a.paper)
    except (ValueError, OSError) as e:
        print(json.dumps({"status": "failed", "error": str(e)}, ensure_ascii=False))
        return 2
    if a.out:
        dump_json(r, a.out)
    summary = {k: r[k] for k in ("source_file", "title", "kinds_present",
                                 "number_count", "limits")}
    summary["captions"] = [c["label"] for c in r["captions"]]
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
