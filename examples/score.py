"""Score the audit against the planted-error answer key.

Usage: python examples/score.py

Matching is by (location, check). Low-severity findings (magic numbers, hidden rows/cols)
are reported separately as 'low' and are not counted as false positives, except hidden
rows/cols which are in the answer key and are matched like any other finding.
"""
from __future__ import annotations

import json
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "src"))
from deal_model_audit import audit  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))


def loc(f) -> str:
    return f.location if f.location else "(workbook)"


def score() -> dict:
    key = json.load(open(os.path.join(HERE, "answer_key.json")))
    rows = []
    tot = {"tp": 0, "fp": 0, "fn": 0, "low": 0}
    for fname, spec in key.items():
        if fname.startswith("_"):
            continue
        res = audit(os.path.join(HERE, fname))
        planted = {(p["location"], p["check"]) for p in spec["planted"]}
        found = set()
        low = 0
        fp = []
        for f in res.findings:
            k = (loc(f), f.check)
            if k in planted:
                found.add(k)
            elif f.severity == "low" and f.check == "magic_number":
                low += 1
            else:
                fp.append(k)
        tp = len(found)
        fn = len(planted - found)
        rows.append({"file": fname, "planted": len(planted), "tp": tp, "fp": len(fp), "fn": fn,
                     "low_magic_numbers": low, "false_positives": fp, "missed": sorted(planted - found)})
        tot["tp"] += tp; tot["fp"] += len(fp); tot["fn"] += fn; tot["low"] += low
    prec = tot["tp"] / (tot["tp"] + tot["fp"]) if tot["tp"] + tot["fp"] else 1.0
    rec = tot["tp"] / (tot["tp"] + tot["fn"]) if tot["tp"] + tot["fn"] else 1.0
    return {"files": rows, "total": tot, "precision": prec, "recall": rec}


if __name__ == "__main__":
    s = score()
    print("| Model | Planted | Found | Missed | False positives | Low magic numbers |")
    print("| --- | --- | --- | --- | --- | --- |")
    for r in s["files"]:
        print(f"| {r['file']} | {r['planted']} | {r['tp']} | {r['fn']} | {r['fp']} | {r['low_magic_numbers']} |")
    print(f"\nPrecision {s['precision']:.2f}, recall {s['recall']:.2f}")
    for r in s["files"]:
        if r["false_positives"] or r["missed"]:
            print(r["file"], "FP:", r["false_positives"], "missed:", r["missed"])
