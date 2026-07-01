"""End-to-end: analyze the sample input and compare to the sample Output sheet."""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

from bank_analyzer.core import analyze

SAMPLE = sys.argv[1] if len(sys.argv) > 1 else "/Users/zainbokhari/Downloads/Book1.xlsx"
OUT = os.path.join(os.path.dirname(__file__), "_sample_output.xlsx")

summary = analyze(SAMPLE, OUT, translate_enabled=True)
print("Summary:", summary)

wb = openpyxl.load_workbook(SAMPLE, data_only=True)
expected = [r[9] for r in list(wb["Output"].iter_rows(values_only=True))[1:]]

wb2 = openpyxl.load_workbook(OUT, data_only=True)
got_rows = list(wb2["Output"].iter_rows(values_only=True))[1:]
got = [r[-1] for r in got_rows]

exact = 0
close = 0
diffs = []
for i, (g, e) in enumerate(zip(got, expected)):
    g = (g or "").strip()
    e = (str(e) if e is not None else "").strip()
    if g.lower() == e.lower():
        exact += 1
    elif g and e and (g.lower() in e.lower() or e.lower() in g.lower()):
        close += 1
    else:
        diffs.append((i + 1, g, e))

n = len(expected)
print(f"\nExact: {exact}/{n} ({exact/n*100:.1f}%)  | close/substring: {close}  | different: {len(diffs)}")
print("\n--- Remaining real differences ---")
for d in diffs:
    print(f"row {d[0]:>3} | got={d[1]!r} | exp={d[2]!r}")
