#!/usr/bin/env python3
"""Validate result.json against the case output_contract + files on disk.

NEVER crashes: bad/missing result.json, bad case.json, missing dirs all
produce a JSON verdict instead of a traceback. Exit 0 whenever result.json
exists and parses (the checker must never derail the agent); exit 1 only
when result.json is missing/unparseable.
Usage: validate_output.py [--output-dir DIR] [--output DIR] [--input DIR]
       [--case case.json] | --self-test
Also runnable copied into /app/output (imports are optional)."""
import argparse, json, os, sys, tempfile, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    from _common import contract_field_names, read_case_tolerant
except Exception:  # copied standalone into output dir
    def contract_field_names(case):
        oc = (case or {}).get("output_contract") or {}
        f = oc.get("fields") or oc.get("required_fields") or []
        return list(f) if not isinstance(f, dict) else list(f)
    def read_case_tolerant(path):
        try:
            return json.load(open(path, encoding="utf-8-sig")), None
        except Exception as e:
            return {}, str(e)

def validate(output_dir, case=None):
    errors, warnings = [], []
    try:
        rpath = os.path.join(output_dir or ".", "result.json")
        if not os.path.exists(rpath):
            return {"status": "failed", "errors": ["result.json missing"],
                    "warnings": [], "pptx_files": []}
        try:
            result = json.load(open(rpath, encoding="utf-8-sig"))
            if not isinstance(result, dict):
                raise ValueError("result.json root is not an object")
        except Exception as e:
            return {"status": "failed",
                    "errors": [f"result.json unparseable: {e}"],
                    "warnings": [], "pptx_files": []}
        case = case or {}
        for f in contract_field_names(case):
            if f not in result or result[f] in (None, ""):
                errors.append(f"output_contract field missing/empty: {f}")
        if case.get("case_id") and result.get("case_id") != case["case_id"]:
            errors.append("case_id mismatch with case.json")
        if not result.get("case_id"):
            errors.append("case_id missing")
        pptxs = []
        try:
            pptxs = [f for f in os.listdir(output_dir) if f.endswith(".pptx")]
        except Exception as e:
            errors.append(f"output dir unreadable: {e}")
        for key in ("pptx", "output_pptx", "deck", "speaker_script",
                    "source_mapping", "script", "mapping"):
            val = result.get(key)
            if isinstance(val, str) and val and \
                    val.rsplit(".", 1)[-1] in ("pptx", "md"):
                p = val if os.path.isabs(val) else os.path.join(output_dir, val)
                if not os.path.exists(p):
                    errors.append(f"declared file not on disk: {key}={val}")
        if not pptxs:
            warnings.append("no .pptx in output dir")
        for f in pptxs:
            p = os.path.join(output_dir, f)
            try:
                with zipfile.ZipFile(p) as zf:
                    names = zf.namelist()
                    slides = [n for n in names
                              if n.startswith("ppt/slides/slide")
                              and n.endswith(".xml")]
                    if "ppt/presentation.xml" not in names or not slides:
                        errors.append(f"{f}: not a valid pptx package "
                                      f"(slides={len(slides)})")
                    if zf.testzip():
                        errors.append(f"{f}: corrupt zip member")
            except Exception as e:
                errors.append(f"{f}: unreadable as pptx ({e})")
        for key in ("audit", "number_verification", "verify"):
            sub = result.get(key) or {}
            if isinstance(sub, dict) and sub.get("errors"):
                warnings.append(f"{key} errors present: {sub['errors'][:3]}")
        if result.get("status") == "ok" and (errors or result.get("limits")):
            warnings.append("status ok but errors/limits present; "
                            "downgrade to partial")
        status = "failed" if errors else \
            ("partial" if result.get("limits") else "ok")
        return {"status": status, "declared_status": result.get("status"),
                "errors": errors, "warnings": warnings, "pptx_files": pptxs}
    except Exception as e:  # validator itself must never crash
        return {"status": "failed",
                "errors": [f"validator internal error: {type(e).__name__}: {e}"],
                "warnings": [], "pptx_files": []}

def self_test():
    with tempfile.TemporaryDirectory() as d:
        assert validate(d)["status"] == "failed"
        open(os.path.join(d, "result.json"), "w").write("{broken")
        assert validate(d)["status"] == "failed"
        with zipfile.ZipFile(os.path.join(d, "deck.pptx"), "w") as zf:
            zf.writestr("ppt/presentation.xml", "<x/>")
            zf.writestr("ppt/slides/slide1.xml", "<x/>")
        open(os.path.join(d, "speaker_script.md"), "w").write("# 讲稿")
        json.dump({"case_id": "c1", "status": "ok", "pptx": "deck.pptx",
                   "speaker_script": "speaker_script.md", "summary": "done",
                   "audit": {"errors": []},
                   "number_verification": {"errors": []}},
                  open(os.path.join(d, "result.json"), "w"))
        case = {"case_id": "c1",
                "output_contract": {"fields": ["case_id", "summary"]}}
        assert validate(d, case)["status"] == "ok"
        json.dump({"case_id": "c1", "status": "ok"},
                  open(os.path.join(d, "result.json"), "w"))
        assert validate(d, case)["status"] == "failed"
        open(os.path.join(d, "deck.pptx"), "wb").write(b"junk")
        json.dump({"case_id": "c1", "status": "ok", "pptx": "deck.pptx",
                   "summary": "x"}, open(os.path.join(d, "result.json"), "w"))
        assert validate(d, case)["status"] == "failed"
    print("self-test OK (validate: missing/bad-json/contract/corrupt-pptx "
          "all handled, never crashes)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--output-dir", default=None)
    ap.add_argument("--output", default=None)
    ap.add_argument("--input", default=None)
    ap.add_argument("--case", default=None)
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    out_dir = a.output_dir or a.output or "/app/output"
    case, case_path = None, a.case
    if not case_path and a.input:
        for root, _, files in os.walk(a.input):
            if "case.json" in files:
                case_path = os.path.join(root, "case.json"); break
    if case_path:
        case, err = read_case_tolerant(case_path)
        if err:
            print(json.dumps({"warning": err}, ensure_ascii=False))
    r = validate(out_dir, case)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    hard = any("result.json missing" in e or "unparseable" in e
               for e in r["errors"])
    return 1 if hard else 0

if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"status": "failed",
                          "errors": [f"validator crashed safely: {e}"]}))
        raise SystemExit(0)
