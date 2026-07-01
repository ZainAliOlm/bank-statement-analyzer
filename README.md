# Bank Statement Analyzer

Upload an Excel or PDF bank statement and get an Excel file back with an extra
**Beneficiary / Sender Name** column. For every transaction the program figures
out who the money was sent to or received from (from the description column),
and:

- labels **bank charges / fees** as `Bank Charges`
- labels **salary / payroll files** as `Salary Payable`
- marks **reversals** as `… (Reversal)` (a reference number that appears once as
  a debit and once as a credit of the same amount)
- **translates Arabic to English** automatically (uses the internet)

---

## Quick start (no coding)

You need Python 3 installed once: <https://www.python.org/downloads/>
(on Windows, tick **“Add Python to PATH”** during install).

### Mac
1. Double-click **`run_mac.command`**.
   - If macOS blocks it the first time: right-click → **Open** → **Open**.
2. The first launch sets things up (needs internet). After that it opens instantly.

### Windows
1. Double-click **`run_windows.bat`**.
2. The first launch sets things up (needs internet). After that it opens instantly.

Then in the window: **Browse…** for your statement → **Analyze ▶**. The result
is saved next to your file as `yourfile_analyzed.xlsx`.

---

## Want a true double-click app (no Python at all)?

Build a self-contained app/exe that you can copy to any matching computer.

- **Mac:** run `bash build_mac.sh` → produces `dist/Bank Statement Analyzer.app`
- **Windows:** double-click `build_windows.bat` → produces `dist\Bank Statement Analyzer.exe`

> A Windows `.exe` must be built on a Windows machine, and a Mac `.app` on a Mac
> (this is a limitation of how each operating system packages programs).

---

## Command line (optional)

```bash
python cli.py "MyStatement.xlsx"
python cli.py "MyStatement.pdf" "Result.xlsx" --no-translate
```

---

## How names are detected

The program reads the transaction-type and description columns and handles the
common Saudi-bank statement formats:

| Situation in the statement | Name column result |
| --- | --- |
| Fee / commission transaction type | `Bank Charges` |
| Salary / payroll file transaction type | `Salary Payable` |
| Outgoing transfer (`رقم … , <name> …`) | the beneficiary (translated) |
| Fast transfer (`REF…,REF…,<name>,SWIFT,IBAN…`) | the beneficiary |
| International transfer (`TO:<name>`) | the beneficiary |
| Incoming transfer (`FROM <name>`) | the sender |
| Card / ATM (`FROM MADA …`) | the merchant / location |
| Point of sale (`MCHNAME:<merchant>`) | the merchant |
| Reference seen as debit **and** credit of equal amount | `… (Reversal)` |

Column headers are detected automatically in **Arabic or English**, so you don't
have to rearrange your file.

### A note on translation accuracy
Arabic names are transliterated by an online translator, so spelling can vary
slightly from a human's preferred spelling (e.g. *Hazazi* vs *Hazzazi*) — both
are correct readings of the same name. Fixed labels (`Bank Charges`,
`Salary Payable`) are never translated.

---

## Files

| File | What it is |
| --- | --- |
| `run_mac.command` / `run_windows.bat` | One-click launchers |
| `app.py` | The desktop app (window) |
| `cli.py` | Command-line version |
| `bank_analyzer/core.py` | Reading, name extraction, reversal detection, Excel output |
| `bank_analyzer/translate.py` | Cached Arabic→English translation |
| `build_mac.sh` / `build_windows.bat` | Build a standalone app/exe |
| `requirements.txt` | Python dependencies |
