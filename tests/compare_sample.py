"""Compare extraction against the sample Book1.xlsx Output sheet."""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

from bank_analyzer.core import detect_columns, extract_raw_name, detect_reversals

SAMPLE = sys.argv[1] if len(sys.argv) > 1 else "/Users/zainbokhari/Downloads/Book1.xlsx"

wb = openpyxl.load_workbook(SAMPLE, data_only=True)
inp = [list(r) for r in wb["Input"].iter_rows(values_only=True)]
out = [list(r) for r in wb["Output"].iter_rows(values_only=True)]

headers = inp[0]
in_rows = inp[1:]
expected = [r[9] for r in out[1:]]  # column J

cmap = detect_columns(headers)
reversals = detect_reversals(in_rows, cmap)

exact = 0
mismatches = []
for i, row in enumerate(in_rows):
    ttype = row[cmap.ttype]
    desc = row[cmap.desc]
    raw = extract_raw_name(ttype, desc)
    if i in reversals:
        raw = f"{raw} (Reversal)"
    exp = expected[i] if i < len(expected) else None
    if exp is None:
        continue
    # Compare on a normalized, case-insensitive basis (translation tested separately).
    if raw and exp and (raw.lower() in str(exp).lower() or str(exp).lower() in raw.lower()):
        exact += 1
    else:
        mismatches.append((i + 1, ttype, repr(raw), repr(exp), str(desc)[:90]))

print(f"Rows: {len(in_rows)}  | extraction-overlap matches: {exact}  | mismatches: {len(mismatches)}")
print(f"Reversals detected by opposite-direction rule: {sorted(x+1 for x in reversals)}")
print("\n--- First 40 mismatches (type | got | expected | desc) ---")
for m in mismatches[:40]:
    print(f"row {m[0]:>3} | {m[1]} | got={m[2]} | exp={m[3]}")
    print(f"        desc: {m[4]}")
