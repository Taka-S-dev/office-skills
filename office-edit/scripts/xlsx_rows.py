#!/usr/bin/env python3
"""Insert or delete rows or columns in a workbook through Excel, so everything that points at
the moved cells follows: formulas on every sheet, merged ranges, tables, conditional formats,
input rules, charts and defined names. openpyxl's insert_rows moves only the values.

Needs Windows with Excel installed. Macros in the book do not run while it is open here.

Usage:
    xlsx_rows.py book.xlsx insert "売上!6"              # one empty row above row 6
    xlsx_rows.py book.xlsx insert "売上!6" --count 3
    xlsx_rows.py book.xlsx insert "売上!C"              # a column before C
    xlsx_rows.py book.xlsx delete "売上!6:8"            # rows 6 to 8
    xlsx_rows.py book.xlsx insert "売上!6" --extend     # also widen totals that end just above
    xlsx_rows.py book.xlsx insert "売上!6" --out new.xlsx

New rows take the formatting of the row above (new columns: of the column to the left).

The trap this checks for: rows added directly under a list, above its total, are outside
=SUM(D2:D5) because the range ends at the row above them; Excel widens a range only when the
new rows land inside it. Such formulas are listed. With --extend they are widened to cover the
new rows, and each change is printed.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

sys.path.insert(0, str(Path(__file__).parent))
import _office  # noqa: E402

RANGE = re.compile(r"(?<![A-Za-z0-9_.])(?:(?P<sheet>'[^']+'|[^\s'!(),=+\-*/&^<>:;{}]+)!)?"
                   r"(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?(?![A-Za-z0-9_(])")

_PS = r"""
$ErrorActionPreference = 'Stop'
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$x.AutomationSecurity = 3
try {
  $wb = $x.Workbooks.Open($env:XR_BOOK, 0, $false)
  if ($wb.ReadOnly) { throw 'the book opened read-only: it is open in Excel or another program' }
  $ws = $wb.Worksheets.Item($env:XR_SHEET)
  # Assigned inside the branches: a Range passed out of an if-expression is unrolled into its cells
  if ($env:XR_AXIS -eq 'row') { $target = $ws.Range($env:XR_SPAN).EntireRow } else { $target = $ws.Range($env:XR_SPAN).EntireColumn }
  # shift down / right; formatting from the row above / column to the left
  if ($env:XR_OP -eq 'insert') { [void]$target.Insert(-4121, 0) } else { [void]$target.Delete() }
  foreach ($e in (ConvertFrom-Json $env:XR_EXTEND)) {
    $c = $wb.Worksheets.Item($e.sheet).Range($e.cell)
    if ($c.Formula -eq $e.expect) { $c.Formula = $e.formula; "EXTENDED $($e.sheet)!$($e.cell) $($c.Formula)" }
    else { "SKIPPED $($e.sheet)!$($e.cell) $($c.Formula)" }
  }
  $wb.Save()
  "OK"
} catch { "ERROR $($_.Exception.Message)" }
finally {
  if ($wb) { $wb.Close($false) }
  $x.Quit()
  # Release every reference: an Excel with one left alive stays hidden, holding the book open
  # one by one: @($range) would unroll a Range into its cells
  if ($null -ne $target) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($target) }
  if ($null -ne $c) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($c) }
  if ($null -ne $ws) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($ws) }
  if ($null -ne $wb) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wb) }
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($x)
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
"""


def col_num(s: str) -> int:
    n = 0
    for ch in s.replace("$", ""):
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def parse_target(spec: str) -> tuple[str | None, str, int, int]:
    """'売上!6' / '売上!6:8' / '売上!C' / '売上!C:D' -> (sheet, axis, first, last)."""
    sheet, _, where = spec.rpartition("!")
    sheet = sheet.strip("'") or None
    a, _, b = where.strip().upper().partition(":")
    b = b or a
    if a.isdigit() and b.isdigit():
        first, last, axis = int(a), int(b), "row"
    elif a.isalpha() and b.isalpha():
        first, last, axis = col_num(a), col_num(b), "col"
    else:
        raise SystemExit(f"[xlsx_rows] bad target {spec!r}: use Sheet!6, Sheet!6:8, Sheet!C or Sheet!C:D")
    if first < 1 or last < first:
        raise SystemExit(f"[xlsx_rows] bad target {spec!r}")
    return sheet, axis, first, last


def boundary_formulas(path: Path, sheet: str, axis: str, at: int, count: int) -> list[dict]:
    """Formulas with a range on `sheet` that ends right before `at` (so new rows/columns at `at`
    fall outside it). Returns where each formula will sit after the insert and its widened text."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    out = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                changed = False

                def widen(m):
                    nonlocal changed
                    ref_sheet = (m.group("sheet") or "").strip("'")
                    if (ref_sheet or ws.title) != sheet or not m.group("c2"):
                        return m.group(0)
                    if axis == "row":
                        lo, hi = int(m.group("r1").lstrip("$")), int(m.group("r2").lstrip("$"))
                        if hi == at - 1 and lo < hi:
                            changed = True
                            sign = "$" if m.group("r2").startswith("$") else ""
                            return m.group(0)[: m.start("r2") - m.start()] + f"{sign}{hi + count}"
                    else:
                        lo, hi = col_num(m.group("c1")), col_num(m.group("c2"))
                        if hi == at - 1 and lo < hi:
                            changed = True
                            sign = "$" if m.group("c2").startswith("$") else ""
                            g = m.group(0)
                            s, e = m.start("c2") - m.start(), m.end("c2") - m.start()
                            return g[:s] + sign + col_letters(hi + count) + g[e:]
                    return m.group(0)

                # the formula as Excel will show it after the move, then with the range widened
                expect = RANGE.sub(lambda m: shift(m, sheet, ws.title, axis, at, count), v)
                widened = RANGE.sub(widen, expect)
                if not changed:
                    continue
                r, col = c.row, c.column
                if ws.title == sheet:
                    if axis == "row" and r >= at:
                        r += count
                    if axis == "col" and col >= at:
                        col += count
                out.append({"sheet": ws.title, "cell": f"{col_letters(col)}{r}", "was": v,
                            "expect": expect, "formula": widened})
    wb.close()
    return out


def shift(m, sheet: str, here: str, axis: str, at: int, count: int) -> str:
    """A cell or range reference as it reads after `count` rows/columns are inserted at `at`."""
    if ((m.group("sheet") or "").strip("'") or here) != sheet:
        return m.group(0)
    g, base = m.group(0), m.start()
    parts = []
    last = 0
    for name in (("r1", "r2") if axis == "row" else ("c1", "c2")):
        if m.group(name) is None:
            continue
        s, e = m.start(name) - base, m.end(name) - base
        tok = g[s:e]
        dollar = "$" if tok.startswith("$") else ""
        n = int(tok.lstrip("$")) if axis == "row" else col_num(tok)
        if n >= at:
            n += count
        parts.append(g[last:s] + dollar + (str(n) if axis == "row" else col_letters(n)))
        last = e
    return "".join(parts) + g[last:]


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("op", choices=["insert", "delete"])
    ap.add_argument("target", help="Sheet!6, Sheet!6:8, Sheet!C or Sheet!C:D")
    ap.add_argument("--count", type=int, default=None, help="rows/columns to insert (default: the target's size)")
    ap.add_argument("--extend", action="store_true",
                    help="widen ranges that end just before the inserted rows so they include them")
    ap.add_argument("--out", type=Path, help="write here instead of changing the file in place")
    ap.add_argument("--no-backup", action="store_true")
    ap.add_argument("--dry-run", action="store_true", help="list the formulas the insert would leave out")
    a = ap.parse_args(argv)

    if not a.file.exists():
        sys.exit(f"[xlsx_rows] file not found: {a.file}")
    if a.file.suffix.lower() not in (".xlsx", ".xlsm"):
        sys.exit("[xlsx_rows] only .xlsx and .xlsm are supported")
    sheet, axis, first, last = parse_target(a.target)
    import openpyxl
    wb = openpyxl.load_workbook(a.file, read_only=True)
    names = wb.sheetnames
    wb.close()   # read-only mode keeps the file open, and Excel then waits on a hidden "file in use"
    if sheet is None:
        sheet = names[0]
    if sheet not in names:
        sys.exit(f"[xlsx_rows] sheet not found: {sheet}. Sheets: {names}")
    count = a.count or (last - first + 1)
    if a.op == "insert":
        last = first + count - 1
    span = f"{first}:{last}" if axis == "row" else f"{col_letters(first)}:{col_letters(last)}"
    unit = "row" if axis == "row" else "column"

    found = boundary_formulas(a.file, sheet, axis, first, count) if a.op == "insert" else []
    for f in found:
        print(f"  {'will widen' if a.extend else 'left out'}: {f['sheet']}!{f['cell']} {f['was']}"
              + (f" -> {f['formula']}" if a.extend else ""))
    if found and not a.extend:
        print(f"[xlsx_rows] {len(found)} formula(s) end just above the new {unit}s and will not include them. "
              "If the new rows belong to that list, run again with --extend")
    if a.dry_run:
        print(f"[xlsx_rows] dry run: would {a.op} {unit}(s) {sheet}!{span}")
        return 0
    if not _office.available():
        sys.exit("[xlsx_rows] needs Excel on Windows. Without it, add rows at the bottom of the list with "
                 "xlsx_set.py and update the totals' ranges by hand")

    target = a.out or a.file
    if a.out:
        shutil.copyfile(a.file, a.out)
    elif not a.no_backup:
        bak = a.file.with_suffix(a.file.suffix + ".bak")
        shutil.copyfile(a.file, bak)
        print(f"[xlsx_rows] backup: {bak}")
    extend = [{"sheet": f["sheet"], "cell": f["cell"], "expect": f["expect"], "formula": f["formula"]}
              for f in found] if a.extend else []
    out, timed_out = _office.run(_PS, "EXCEL", {
        "XR_BOOK": str(target.resolve()), "XR_SHEET": sheet, "XR_AXIS": axis, "XR_SPAN": span,
        "XR_OP": a.op, "XR_EXTEND": json.dumps(extend, ensure_ascii=False) if extend else "[]"})
    lines = [ln.strip() for ln in out.splitlines() if ln.strip()]
    if timed_out or "OK" not in lines:
        why = "Excel did not finish in time (a dialog may be waiting)" if timed_out else \
            next((ln for ln in lines if ln.startswith("ERROR")), out.strip()[-300:] or "no output")
        sys.exit(f"[xlsx_rows] nothing changed: {why}. If the book is open in Excel, close it and run again")
    for ln in lines:
        if ln.startswith("EXTENDED "):
            print(f"  widened: {ln[9:]}")
        elif ln.startswith("SKIPPED "):
            print(f"  not widened (the formula is not what was expected, check it): {ln[8:]}")
    did = "inserted" if a.op == "insert" else "deleted"
    print(f"[xlsx_rows] {did} {count if a.op == 'insert' else last - first + 1} {unit}(s) at {sheet}!{span}; "
          f"Excel moved the formulas, merged ranges, tables and charts that refer to them. Wrote {target}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
