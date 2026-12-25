"""Ask Word for the number of every paragraph of the numbering corpus and store the answers.

Run on a machine with Word (see harness.py), from the repository root:

    PYTHONPATH=server/vendor:server:tests python3.11 tests/word/make_golden.py

Writes tests/golden/numbers.json: ``{case: [number per paragraph, in the corpus's order]}``, and for a
case with tracked changes also ``{case + "/accepted": [[text, number] per paragraph after Word accepted
every change]}``. A case
whose file Word refused is written as ``{"refused": "<Word's message>"}`` and fails the unit tests,
so a corpus file Word will not open cannot pass unnoticed.
"""
from __future__ import annotations

import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)

import harness  # noqa: E402
import numbering_corpus  # noqa: E402


def main() -> int:
    if not harness.available():
        print("Word is not available on this machine.", file=sys.stderr)
        return 2
    files = {name: numbering_corpus.build(case) for name, case in numbering_corpus.CASES.items()}
    answers = harness.ask(files)
    golden = {}
    for name, case in numbering_corpus.CASES.items():
        got = answers[name]
        if not got.get("opened"):
            golden[name] = {"refused": got.get("error", "")}
            continue
        # Word lists every paragraph, the corpus's and none else: python-docx's template has an empty body.
        # A table adds its end-of-row mark as a paragraph with no text and no number; it is left out here.
        rows = [p for p in got["paragraphs"]]
        numbers, i = [], 0
        for n, spec in enumerate(case["paras"]):
            want = "" if isinstance(spec, dict) and spec.get("empty") else f"p{n}"
            while i < len(rows) and rows[i]["text"] != want:
                i += 1
            if i == len(rows):
                raise SystemExit(f"{name}: paragraph {n} ({want!r}) not found in Word's answer")
            numbers.append(rows[i]["number"])
            i += 1
        golden[name] = numbers
        if "accepted" in got:
            golden[name + "/accepted"] = [[p["text"], p["number"]] for p in got["accepted"]]
    out = os.path.join(os.path.dirname(HERE), "golden", "numbers.json")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(golden, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    print("written", out, "cases:", len(golden))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
