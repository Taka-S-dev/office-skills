#!/usr/bin/env python3
"""End-to-end smoke test for office-read and office-edit.

Generates sample files, runs every script in its main modes, and checks the output
contains what it should. Run after changing anything:

    python tests/smoke_test.py

Exit code 0 = all good. Needs: openpyxl python-docx python-pptx pypdf.
Excel COM / LibreOffice are optional; recalc and topdf are skipped when neither exists.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import json
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
READ = ROOT / "office-read" / "scripts" / "office2md.py"
EDIT = ROOT / "office-edit" / "scripts"
PY = sys.executable

fails: list[str] = []


def run(*args, expect_ok=True) -> str:
    r = subprocess.run([PY, *map(str, args)], capture_output=True, text=True, encoding="utf-8")
    out = (r.stdout or "") + (r.stderr or "")
    if expect_ok and r.returncode != 0:
        fails.append(f"exit {r.returncode}: {' '.join(map(str, args))}\n{out[-800:]}")
    return out


def check(name: str, cond: bool, detail: str = ""):
    status = "ok  " if cond else "FAIL"
    print(f"  [{status}] {name}")
    if not cond:
        fails.append(f"{name}: {detail[-500:]}")


def skill_frontmatter() -> None:
    """Each SKILL.md opens with YAML a skill loader can parse: a description written on one line
    that holds ": " is read as a nested key, and the loader refuses the whole skill."""
    try:
        import yaml
    except ImportError:
        print("  [skip] PyYAML not installed: SKILL.md frontmatter not parsed")
        return
    for name in ("office-read", "office-edit"):
        text = (ROOT / name / "SKILL.md").read_text(encoding="utf-8")
        parts = text.split("---\n", 2)
        try:
            meta = yaml.safe_load(parts[1]) if len(parts) == 3 and parts[0] == "" else None
        except yaml.YAMLError as e:
            meta, err = None, str(e)
        else:
            err = "no frontmatter between --- lines"
        desc = meta.get("description") if isinstance(meta, dict) else None
        check(f"{name}/SKILL.md frontmatter parses, name matches the folder, description up to 1024 chars",
              isinstance(desc, str) and 0 < len(desc) <= 1024 and meta.get("name") == name,
              err if meta is None else str(meta)[:300])


_POWERPOINT_NOTE = []


def have_powerpoint() -> bool:
    """PowerPoint is installed and free to use. When the user has it open, the PowerPoint
    checks are skipped: PowerPoint runs one copy at a time, so a test would be handed the user's
    copy and could close it with the presentations open in it."""
    if os.name != "nt":
        return False
    sys.path.insert(0, str(EDIT))
    import _office
    if _office.user_has("POWERPNT"):
        if not _POWERPOINT_NOTE:
            _POWERPOINT_NOTE.append(1)
            print("  [note] PowerPoint is open on this PC: the checks that run PowerPoint are skipped")
        return False
    return subprocess.run(
        ["powershell", "-NoProfile", "-Command", "try{$a=New-Object -ComObject PowerPoint.Application; $a.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($a); [GC]::Collect(); [GC]::WaitForPendingFinalizers(); 'y'}catch{'n'}"],
        capture_output=True, text=True).stdout.strip() == "y"


def problems_only(report: str) -> str:
    """A pptx_check report without its "To look at" lines, and without the slide headings they
    leave empty: for checks written before those lines existed."""
    head, *blocks = report.split("\n## ")
    out = [head]
    for block in blocks:
        lines = [x for x in block.splitlines() if not x.startswith("- To look at:")]
        if any(x.startswith("- ") for x in lines[1:]):
            out.append("\n".join(lines))
    return "\n## ".join(out)


def have_excel() -> bool:
    return os.name == "nt" and subprocess.run(
        ["powershell", "-NoProfile", "-Command", "try{$a=New-Object -ComObject Excel.Application; $a.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($a); [GC]::Collect(); [GC]::WaitForPendingFinalizers(); 'y'}catch{'n'}"],
        capture_output=True, text=True).stdout.strip() == "y"


def excel_reads(path: Path, cells: list[str]) -> str:
    """Open the book in Excel (which refuses a damaged file when it may not ask) and print
    formula and value of each cell, after Excel's own recalculation."""
    ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8; $x=New-Object -ComObject Excel.Application;"
          "$x.DisplayAlerts=$false; try { $wb=$x.Workbooks.Open($env:BOOK,0,$true) } catch { 'OPEN FAILED'; $x.Quit(); exit };"
          "$ws=$wb.Worksheets.Item(1); foreach ($a in $env:CELLS.Split(',')) { $c=$ws.Range($a); \"$a $($c.Formula) = $($c.Value2)\" };"
          "\"tables=$($ws.ListObjects.Count) header=$($ws.ListObjects.Item(1).HeaderRowRange.Cells.Item(1,3).Value2)\";"
          "$wb.Close($false); $x.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($x); [GC]::Collect(); [GC]::WaitForPendingFinalizers()")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True,
                       encoding="utf-8", errors="replace", env={**os.environ, "BOOK": str(path), "CELLS": ",".join(cells)})
    return (r.stdout or "") + (r.stderr or "")


def xlsx_cells(d: Path) -> None:
    """xlsx_set changes only the cells it is given: drawings, SmartArt and charts stay, a formula
    filled down keeps working when its first cell changes, a table follows its header, and Excel
    opens the result without repairing it."""
    setter = EDIT / "xlsx_set.py"
    for name in ("diagram.xlsx", "objects.xlsx"):
        src, work = d / name, d / ("set_" + name)
        o = run(setter, src, "--set", "Z99=1", "--out", work)
        before, after = zipfile.ZipFile(src).namelist(), zipfile.ZipFile(work).namelist()
        check(f"xlsx_set keeps every other part of {name} (shapes, SmartArt, charts)", before == after,
              o + str(set(before) ^ set(after)))
    book = d / "set_shared.xlsx"
    shutil.copyfile(d / "shared.xlsx", book)
    o = run(setter, book, "--no-backup", "--set", "C2==B2*1.08", "--set", "C1=税込価格", "--set", "A5=追加",
            "--set", "F1=x", "--set", "B3=250", expect_ok=False)
    z = zipfile.ZipFile(book)
    sheet = z.read("xl/worksheets/sheet1.xml").decode()
    check("xlsx_set: the cells a filled-down formula reached get their own copy when its first cell changes",
          "<f>B3*1.1</f>" in sheet and "<f>B4*1.1</f>" in sheet and "<f>B2*1.08</f>" in sheet and 'si="0"' not in sheet, o + sheet)
    check("xlsx_set: a table header renames the column, a merged cell's hidden part is refused, the calc chain goes",
          'name="税込価格"' in z.read("xl/tables/table1.xml").decode()
          and "NOT WRITTEN: 明細!F1 is inside a merged range" in o and "just below table 明細表" in o
          and "xl/calcChain.xml" not in z.namelist() and "calcChain" not in z.read("[Content_Types].xml").decode(), o)
    if have_excel():
        office_guard()
        xlsx_rows(d)
        o = excel_reads(book, ["C2", "C3", "C6"])
        check("xlsx_set: Excel opens the edited book without repair and recalculates it",
              "OPEN FAILED" not in o and "C2 =B2*1.08 = 108" in o and "C3 =B3*1.1 = 275" in o
              and "tables=1 header=税込価格" in o, o)


def docx_edits(d: Path) -> None:
    """docx_replace: a replacement holding the old text ends, a picture between two runs of a
    match stays, footnotes and text boxes are searched (a text box Word also stores in its older
    form counts once), and --track writes changes Word lists as revisions."""
    import docx
    from docx.shared import Mm
    rep = EDIT / "docx_replace.py"
    base = d / "edit_base.docx"
    bd = docx.Document()
    bd.add_paragraph("1. 概要")
    bd.add_paragraph("これは概要の段落です。")
    bd.save(base)
    work = d / "loop.docx"
    shutil.copyfile(base, work)
    try:
        r = subprocess.run([PY, str(rep), str(work), "--replace", "概要=概要と背景", "--no-backup"],
                           capture_output=True, text=True, encoding="utf-8", timeout=60)
        o = r.stdout + r.stderr
    except subprocess.TimeoutExpired:
        o = "timed out"
    check("docx_replace: a replacement that contains the old text is made once and ends",
          "2  '概要' -> '概要と背景'" in o and "概要と背景と背景" not in run(READ, work), o)

    pic = docx.Document()
    p = pic.add_paragraph()
    p.add_run("前")
    p.add_run().add_picture(str(d / "red.png"), width=Mm(10))
    p.add_run("後")
    pic.save(d / "pic.docx")
    o = run(rep, d / "pic.docx", "--replace", "前後=前と後", "--no-backup")
    body = zipfile.ZipFile(d / "pic.docx").read("word/document.xml").decode()
    check("docx_replace: a picture inside the matched text stays", "<w:drawing>" in body and "前と後" in body, o)

    o = run(rep, d / "spec.docx", "--replace", "旧版=新版", "--dry-run")
    check("docx_replace: footnotes are searched", "1  '旧版' -> '新版'  [notes=1]" in o, o)

    box = d / "box.docx"
    bd = docx.Document()
    bd.add_paragraph("本文の審査")
    bd.save(box)
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    alt = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
           '<mc:Choice Requires="wps"><w:txbxContent><w:p><w:r><w:t>審査は窓口</w:t></w:r></w:p></w:txbxContent></mc:Choice>'
           '<mc:Fallback><w:txbxContent><w:p><w:r><w:t>審査は窓口</w:t></w:r></w:p></w:txbxContent></mc:Fallback></mc:AlternateContent>')
    files = {n: zipfile.ZipFile(box).read(n) for n in zipfile.ZipFile(box).namelist()}
    xml = files["word/document.xml"].decode()
    files["word/document.xml"] = xml.replace("<w:t>本文の審査</w:t></w:r>", f"<w:t>本文の審査</w:t></w:r>{alt}".replace("<w:txbxContent>", f"<w:txbxContent {W}>"), 1).encode()
    with zipfile.ZipFile(box, "w") as z:
        for n, b in files.items():
            z.writestr(n, b)
    o = run(rep, box, "--replace", "審査=確認", "--no-backup")
    body = zipfile.ZipFile(box).read("word/document.xml").decode()
    check("docx_replace: a text box is its own paragraph, and its older-format copy is edited but counted once",
          "2  '審査' -> '確認'  [body=2]" in o and body.count("確認は窓口") == 2 and "審査" not in body, o)

    tr = d / "tracked.docx"
    o = run(rep, base, "--replace", "概要=要約", "--track", "--author", "検証者", "--out", tr)
    o2 = run(ROOT / "office-read" / "scripts" / "office_review.py", tr)
    check("docx_replace --track: each replacement is a deletion and an insertion by the given author",
          "Tracked changes: 4" in o2 and "| delete | 検証者 |" in o2 and "| insert | 検証者 |" in o2, o + o2)
    o = run(READ, tr, "--accept-changes")
    check("docx_replace --track: accepting the changes gives the replaced text", "1. 要約" in o and "概要" not in o, o)
    o = run(rep, d / "review.docx", "--replace", "変更前=変更後", "--dry-run")
    check("docx_replace: a document that already has tracked changes is pointed out", "--track" in o, o)
    if os.name == "nt" and subprocess.run(
            ["powershell", "-NoProfile", "-Command", "try{$a=New-Object -ComObject Word.Application; $a.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($a); [GC]::Collect(); [GC]::WaitForPendingFinalizers(); 'y'}catch{'n'}"],
            capture_output=True, text=True).stdout.strip() == "y":
        ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8; $w=New-Object -ComObject Word.Application; $w.DisplayAlerts=0;"
              "try { $x=$w.Documents.Open($env:DOC,$false,$true) } catch { 'OPEN FAILED'; $w.Quit(); exit };"
              "\"revisions=$($x.Revisions.Count)\"; $x.Close($false); $w.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($w); [GC]::Collect(); [GC]::WaitForPendingFinalizers()")
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", env={**os.environ, "DOC": str(tr)})
        check("docx_replace --track: Word opens the file and lists the revisions", "revisions=4" in r.stdout, r.stdout + r.stderr)


def pptx_data(d: Path) -> None:
    """pptx_edit chart replaces a chart's categories and series from CSV; table fills a table,
    adding rows that copy the last one, and keeps line breaks inside a cell."""
    edit = EDIT / "pptx_edit.py"
    (d / "chart.csv").write_text('月,売上,利益\n4月,"1,200",30\n5月,1500,45\n6月,1700,\n', encoding="utf-8")
    (d / "rows.csv").write_text('りんご,100\nみかん,200\nもも,"二行\nある"\n', encoding="cp932")
    out = d / "data.pptx"
    o = run(edit, d / "layout.pptx", "--out", out, "chart", "4", "--shape", "4", "--data", d / "chart.csv")
    o += run(edit, out, "chart", "4", "--shape", "4", "--show")
    check("pptx_edit chart: new categories, a second series and a blank value", ",売上,利益\n4月,1200,30\n5月,1500,45\n6月,1700,\n" in o, o)
    o = run(edit, d / "sample.pptx", "--out", d / "table.pptx", "table", "2", "--shape", "3", "--data", d / "rows.csv", "--keep-header")
    from pptx import Presentation
    t = [sh for sh in Presentation(d / "table.pptx").slides[1].shapes if sh.has_table][0].table
    cells = [[c.text for c in r.cells] for r in t.rows]
    check("pptx_edit table: header kept, rows added in the last row's format, a line break stays in its cell",
          cells == [["x", "y"], ["りんご", "100"], ["みかん", "200"], ["もも", "二行\nある"]], o + str(cells))
    o = run(edit, d / "sample.pptx", "chart", "2", "--shape", "3", "--show", expect_ok=False)
    check("pptx_edit chart on a table says it is not a chart", "is not a chart" in o, o)
    if have_powerpoint():
        ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8; $pp=New-Object -ComObject PowerPoint.Application;"
              "foreach ($f in $env:DECKS.Split('|')) { try { $p=$pp.Presentations.Open($f,-1,0,0) } catch { 'OPEN FAILED'; continue };"
              "foreach ($s in $p.Slides) { foreach ($sh in $s.Shapes) {"
              "if ($sh.HasChart) { \"series=$($sh.Chart.SeriesCollection().Count) points=$($sh.Chart.SeriesCollection(1).Points().Count)\" }"
              "if ($sh.HasTable) { \"rows=$($sh.Table.Rows.Count)\" } } }; $p.Close() }; $pp.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pp); [GC]::Collect(); [GC]::WaitForPendingFinalizers()")
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", env={**os.environ, "DECKS": f"{out}|{d / 'table.pptx'}"})
        check("pptx_edit chart / table: PowerPoint opens both decks and sees the new data",
              "OPEN FAILED" not in r.stdout and "series=2 points=3" in r.stdout and "rows=4" in r.stdout, r.stdout + r.stderr)


def office_guard() -> None:
    """A hidden Office dialog nobody can answer: the call returns soon after its limit and
    leaves no Office or PowerShell process behind."""
    import time
    sys.path.insert(0, str(EDIT))
    import _office
    t = time.time()
    # Application.Wait holds Excel inside a COM call for ten minutes, as a dialog nobody can see does
    out, timed_out = _office.run("$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false;"
                                 "'started'; [void]$x.Wait((Get-Date).AddMinutes(10)); 'never'; $x.Quit()",
                                 "EXCEL", {}, limit=15)
    took = time.time() - t
    time.sleep(3)
    left = subprocess.run(["powershell", "-NoProfile", "-Command",
                           f"@(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object {{ $_.StartTime -ge "
                           f"(Get-Date).AddSeconds(-{int(took) + 10}) }}).Count"], capture_output=True, text=True).stdout.strip()
    check("Office time limit: a hidden dialog ends the call at the limit, shows how far it got, leaves nothing running",
          timed_out and took < 60 and "started" in out and "never" not in out and left == "0", f"{took:.0f}s {out!r} left={left}")


def office_left_hidden(d: Path) -> None:
    """An Office a call started and left running hidden is ended when the call ends; before,
    only a call that ran out of time cleaned up, and a hidden PowerPoint left after a render
    took the next file the user double-clicked, which seemed to close at once. A hidden ping
    stands in for Office here. The scripts are told whether the user has the program open
    (PowerPoint runs one copy, and the user's must not be quit)."""
    import time
    sys.path.insert(0, str(EDIT))
    sys.path.insert(0, str(ROOT / "office-read" / "scripts"))
    import _office
    import office_com
    left = lambda: subprocess.run(["powershell", "-NoProfile", "-Command", "@(Get-Process PING -ErrorAction "
                                   "SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 }).Count"],
                                  capture_output=True, text=True).stdout.strip()
    script = "Start-Process ping -ArgumentList '-n','60','127.0.0.1' -WindowStyle Hidden; \"has=$env:OFFICE_USER_HAS_IT\""
    out, timed_out = _office.run(script, "PING", {}, limit=60, grace=1)
    after_edit = left()
    out2 = office_com.run_script(script, "PING", {}, limit=60, grace=1)
    after_read = left()
    shown, _ = _office.run("\"has=$env:OFFICE_USER_HAS_IT\"", "explorer", {}, limit=60, grace=0)
    check("office-edit and office-read end a hidden program their call started and left running",
          "has=0" in out and not timed_out and after_edit == "0" and "has=0" in out2 and after_read == "0",
          f"{out!r} {after_edit} {out2!r} {after_read}")
    check("the scripts are told when the user has the program open with a window", "has=1" in shown, shown)
    if have_powerpoint():
        t0 = time.time()
        run(EDIT / "pptx_check.py", d / "sample.pptx", "--render", d / "hidden_render")
        hidden = subprocess.run(["powershell", "-NoProfile", "-Command",
                                 f"@(Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object {{ $_.MainWindowHandle "
                                 f"-eq 0 -and $_.StartTime -ge (Get-Date).AddSeconds(-{int(time.time() - t0) + 5}) }}).Count"],
                                capture_output=True, text=True).stdout.strip()
        check("pptx_check --render leaves no hidden PowerPoint running", hidden == "0", hidden)


def xlsx_rows(d: Path) -> None:
    """xlsx_rows: Excel inserts and deletes rows, a total that ends just above new rows is
    listed (and widened with --extend), and the table and merged range move with the cells."""
    rows = EDIT / "xlsx_rows.py"
    o = run(rows, d / "shared.xlsx", "insert", "明細!5", "--dry-run")
    check("xlsx_rows --dry-run lists the total that new rows would be left out of", "left out: 明細!C7 =SUM(C2:C4)" in o, o)
    book = d / "rows.xlsx"
    o = run(rows, d / "shared.xlsx", "insert", "明細!5", "--count", "2", "--extend", "--out", book)
    o += run(rows, book, "delete", "明細!3", "--no-backup")
    o2 = excel_reads(book, ["C4", "C7", "A7"])
    check("xlsx_rows: rows inserted and deleted through Excel, the total widened over the new rows",
          "widened: 明細!C8 =SUM(C2:C6)" in o and "C7 =SUM(C2:C5) = 440" in o2 and "A7 合計 = 合計" in o2
          and "tables=1" in o2, o + o2)


def pptx_power_open(paths: list[Path]) -> str:
    """'OK main=N interactive=M' or 'FAILED' per deck, from PowerPoint itself."""
    ps = ("$pp=New-Object -ComObject PowerPoint.Application; foreach ($f in $env:DECKS.Split('|')) {"
          "try { $p=$pp.Presentations.Open($f,-1,0,0); $s=$p.Slides.Item(1);"
          " \"OK main=$($s.TimeLine.MainSequence.Count) interactive=$($s.TimeLine.InteractiveSequences.Count)\"; $p.Close() }"
          " catch { 'FAILED' } }; $pp.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pp);"
          " [GC]::Collect(); [GC]::WaitForPendingFinalizers()")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, encoding="utf-8",
                       errors="replace", env={**os.environ, "DECKS": "|".join(map(str, paths))})
    return r.stdout + r.stderr


def pptx_replace_more(d: Path) -> None:
    """pptx_replace reaches SmartArt (its data and the drawing PowerPoint shows, even split into
    different runs) and chart titles, counting each SmartArt hit once."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches
    rep = EDIT / "pptx_replace.py"
    out = d / "objects_replaced.pptx"
    o = run(rep, d / "objects.pptx", "--replace", "受付=窓口", "--out", out)
    z = zipfile.ZipFile(out)
    data, drawing = z.read("ppt/diagrams/data1.xml").decode(), z.read("ppt/diagrams/drawing1.xml").decode()
    check("pptx_replace: SmartArt text changes in its data and in the drawing shown, counted once",
          "1  '受付' -> '窓口'  [incl. smartart=1]" in o and "窓口" in data and "受付" not in data
          and "窓口" in drawing and "受" not in drawing.replace("受付", ""), o)
    cp = Presentation()
    s = cp.slides.add_slide(cp.slide_layouts[5])
    cd = CategoryChartData(); cd.categories = ["上期", "下期"]; cd.add_series("売上", (1, 2))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(6), Inches(4), cd).chart
    ch.has_title = True
    ch.chart_title.text_frame.text = "株式会社A の売上"
    cp.save(d / "chart_title.pptx")
    o = run(rep, d / "chart_title.pptx", "--replace", "株式会社A=株式会社B", "--no-backup")
    t = Presentation(d / "chart_title.pptx").slides[0].shapes[1].chart.chart_title.text_frame.text
    check("pptx_replace: a chart's title is replaced", t == "株式会社B の売上" and "[incl. chart=1]" in o, o + t)


def pptx_estimate(d: Path) -> None:
    """Without PowerPoint the text height is estimated from per-font character widths, the
    template's spacing and indents, word wrapping and Japanese line-break rules. Where PowerPoint
    is installed, the estimate is compared with its measurement: it must never be much lower
    (that is an overflow missed)."""
    sys.path.insert(0, str(EDIT))
    import pptx_check as pc
    from pptx import Presentation
    from pptx.util import Pt
    # Japanese punctuation stays with the character before it; an English word is not split
    units = pc._units([(c, 10.0, "Calibri", "游ゴシック") for c in "「あい」う。"])
    words = pc._units([(c, 10.0, "Calibri", None) for c in "aa bbbbbbbb"])
    check("estimate: a closing mark stays with the character before it, an opening one with the next, a word is whole",
          len(units) == 3 and len(words) == 3 and words[2][0] > words[0][0] * 3, str(units) + str(words))
    two = pc.wrap_lines([(c, 10.0, "Calibri", None) for c in "aaaa"], 19.0, 0, True)[0]   # 18.6 pt wide
    check("estimate: a line that nearly fills is taken to wrap", two == 2, str(two))
    check("estimate: widths by font (Calibri narrower than Meiryo), an empty theme font is Office's default",
          pc.char_em("a", "Calibri", None) < pc.char_em("a", "メイリオ", None)
          and pc.char_em("あ", None, None) == pc.FONT_WIDTHS["游ゴシック"][5], "")
    prs = Presentation()
    texts = ["当社の売上は前年比で増加しました。新規顧客の獲得とサービス改善が寄与しています。" * 2,
             "Revenue grew 12% year on year, driven by new customers and better service. " * 3,
             "一行目の要点\n  下の段の説明が少し長めに続きます。英語 mixed text も入ります\n二つ目の要点"]
    for k, t in enumerate(texts):
        for size in (14, 24):
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "題"
            body = s.placeholders[1].text_frame
            lines = t.split("\n")
            body.text = lines[0].strip()
            for ln in lines[1:]:
                para = body.add_paragraph()
                para.text = ln.strip()
                para.level = 1 if ln.startswith("  ") else 0
            for para in body.paragraphs:
                for r in para.runs:
                    r.font.size = Pt(size)
    path = d / "estimate.pptx"
    prs.save(path)
    ratios = []
    if have_powerpoint():
        m, why = pc.measure_powerpoint(path, None, None)
        for n, s in enumerate(Presentation(path).slides, 1):
            for it in pc.collect(s, n):
                if it.kind == "text" and it.text != "題" and m and (n, it.id) in m[0]:
                    pc.estimate(it)
                    ratios.append(round(it.need_h / float(m[0][(n, it.id)]["th"]), 2))
        check("estimate vs PowerPoint: never more than 5% short, at most 30% over", ratios and min(ratios) >= 0.95
              and max(ratios) <= 1.3, str(ratios))


def deck_footers(d: Path) -> None:
    """A slide added to a deck whose slides show a footer and page number gets them too (a
    title slide follows the deck's title slides), also after the template's sample slides are
    cleared."""
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[0]).shapes.title.text = "表紙"
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "本文"
    for lp in s.slide_layout.placeholders:
        typ = lp._element.find(".//p:ph", {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}).get("type")
        if typ in ("ftr", "sldNum"):
            s.shapes.clone_placeholder(lp)
            ph = s.shapes[-1]
            if typ == "ftr":
                ph.text_frame.text = "社外秘"
            else:
                p = ph.text_frame.paragraphs[0]._p
                p.append(p.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}fld",
                                       {"id": "{7CD4818E-01C3-4B39-BE88-B4D765653016}", "type": "slidenum"}))
    src = d / "footers.pptx"
    prs.save(src)

    def kinds(slide):
        return sorted(ph.get("type") for ph in slide._element.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}ph")
                      if ph.get("type") in ("ftr", "sldNum", "dt"))
    dk = deck_mod.Deck(src)
    n = dk.add_slide(title="追加", body="本文")
    t = dk.add_slide(title="二つ目の表紙", subtitle="副題")
    ftr = [sh for sh in dk.slide(n).placeholders if sh.placeholder_format.type is not None and "FOOTER" in str(sh.placeholder_format.type)]
    fresh = deck_mod.Deck(src, clear=True)
    m = fresh.add_slide(title="作り直し", body="本文")
    check("deck add_slide: a new slide gets the footer and page number the deck's slides show; a title slide does not",
          kinds(dk.slide(n)) == ["ftr", "sldNum"] and ftr and ftr[0].text_frame.text == "社外秘"
          and kinds(dk.slide(t)) == [] and kinds(fresh.slide(m)) == ["ftr", "sldNum"],
          f"{kinds(dk.slide(n))} {kinds(dk.slide(t))} {kinds(fresh.slide(m))}")


def deck_markup(d: Path) -> None:
    """Outline and deck text read **bold**, *italic*, [links](https://...) and numbered items
    as formatting; A*B stays as written, and pptx_edit text only reads markup when asked."""
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    (d / "markup.md").write_text("## 要点\n- **重要**: 期限は*今週*中\n- 詳細は [社内](https://example.com/a) を参照\n"
                                 "1. 手順一\n2. 手順二\n  - 補足 A*B\n", encoding="utf-8")
    out = d / "markup.pptx"
    deck_mod.build(d / "template.pptx" if (d / "template.pptx").exists() else d / "sample.pptx", d / "markup.md", out)
    paras = Presentation(out).slides[0].placeholders[1].text_frame.paragraphs
    runs = [[(r.text, r.font.bold, r.font.italic, r.hyperlink.address) for r in p.runs] for p in paras]
    nums = ["buAutoNum" in p._p.xml for p in paras]
    check("deck: **bold**, *italic*, links and numbered items become formatting; A*B stays",
          runs[0] == [("重要", True, None, None), (": 期限は", None, None, None), ("今週", None, True, None), ("中", None, None, None)]
          and runs[1][1] == ("社内", None, None, "https://example.com/a") and nums == [False, False, True, True, False]
          and paras[2].text == "手順一" and paras[4].text == "補足 A*B", str(runs) + str(nums))
    plain = d / "plain.pptx"
    run(EDIT / "pptx_edit.py", out, "--out", plain, "text", "1", "--shape", "ph:1", "--text", "**そのまま** 1. も")
    marked = d / "marked.pptx"
    run(EDIT / "pptx_edit.py", out, "--out", marked, "text", "1", "--shape", "ph:1", "--text", "**太字**", "--markup")
    check("pptx_edit text keeps asterisks unless --markup is given",
          Presentation(plain).slides[0].placeholders[1].text_frame.text == "**そのまま** 1. も"
          and Presentation(marked).slides[0].placeholders[1].text_frame.paragraphs[0].runs[0].font.bold is True, "")
    if have_powerpoint():
        o = pptx_power_open([out, marked])
        check("PowerPoint opens decks with links and numbering written by deck", o.count("OK") == 2, o)


def deck_groups(d: Path) -> None:
    """inspect lists the shapes inside a group; place moves one of them to a box given on the
    slide, also in a group drawn at half size, and the group's frame grows to hold it while
    the other shape stays where it was on the slide."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Cm
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    g = s.shapes.add_group_shape()
    a = g.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(10), Cm(4), Cm(4), Cm(2)); a.name = "部品A"; a.text_frame.text = "A"
    b = g.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(16), Cm(4), Cm(4), Cm(2)); b.name = "部品B"; b.text_frame.text = "B"
    g.name = "部品群"
    # the same group drawn at half size: its shapes keep their own coordinates, the frame scales
    x = g._element.grpSpPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    x.find(A + "ext").set("cx", str(int(x.find(A + "chExt").get("cx")) // 2))
    x.find(A + "ext").set("cy", str(int(x.find(A + "chExt").get("cy")) // 2))
    src = d / "groups.pptx"
    prs.save(src)
    dk = deck_mod.Deck(src)
    import io, contextlib
    with contextlib.redirect_stdout(io.StringIO()):
        text = dk.inspect()
    a_before = deck_mod._slide_box(dk.shape(1, "部品A")._element, deck_mod._groups_of(dk.shape(1, "部品A")._element))
    dk.place(1, "部品B", left=2, top=12)
    bb = deck_mod._slide_box(dk.shape(1, "部品B")._element, deck_mod._groups_of(dk.shape(1, "部品B")._element))
    a_after = deck_mod._slide_box(dk.shape(1, "部品A")._element, deck_mod._groups_of(dk.shape(1, "部品A")._element))
    gl, gt, gw, gh = deck_mod._slide_box(dk.shape(1, "部品群")._element, [])
    check("deck inspect shows a group's shapes; place moves a shape inside a scaled group to the slide box asked for",
          "[group]" in text and "  - " in text and "'B'" in text
          and abs(bb[0] / 360000 - 2) < 0.01 and abs(bb[1] / 360000 - 12) < 0.01
          and all(abs(p - q) < 2 for p, q in zip(a_before, a_after))
          and gl <= bb[0] and gt <= a_after[1] and gl + gw >= a_after[0] + a_after[2] and gt + gh >= bb[1] + bb[3],
          f"{text}\nB {bb} A {a_before}->{a_after} group {(gl, gt, gw, gh)}")


def deck_charts(d: Path) -> None:
    """An outline table marked <!-- chart: kind --> becomes an editable chart; add_chart makes one
    from rows, and an unknown kind is named with the choices."""
    from pptx import Presentation
    from pptx.enum.chart import XL_CHART_TYPE
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    (d / "charts.md").write_text(
        "## 推移\n- 前年比 12% 増\n<!-- chart: column -->\n| 月 | 売上 | 利益 |\n|---|---|---|\n| 4月 | 1,200 | 300 |\n| 5月 | 1,500 | 420 |\n\n"
        "## 構成\n<!-- chart: pie -->\n| 地域 | 売上 |\n|---|---|\n| 東 | 45 |\n| 西 | 55 |\n", encoding="utf-8")
    out = d / "charts.pptx"
    import io, contextlib
    with contextlib.redirect_stdout(io.StringIO()):
        deck_mod.build(d / "sample.pptx", d / "charts.md", out)
    prs = Presentation(out)
    c1 = [sh for sh in prs.slides[0].shapes if sh.has_chart][0].chart
    c2 = [sh for sh in prs.slides[1].shapes if sh.has_chart][0].chart
    check("deck build: a table marked as a chart becomes a chart beside the text, with its series and categories",
          c1.chart_type == XL_CHART_TYPE.COLUMN_CLUSTERED and [s.name for s in c1.series] == ["売上", "利益"]
          and list(c1.plots[0].categories) == ["4月", "5月"] and list(c1.series[0].values) == [1200.0, 1500.0]
          and c1.has_legend and c2.chart_type == XL_CHART_TYPE.PIE and c2.plots[0].has_data_labels
          and not any(sh.has_table for s in prs.slides for sh in s.shapes), "")
    dk = deck_mod.Deck(out)
    try:
        dk.add_chart(1, [["", "a"], ["x", 1]], kind="radar")
        msg = ""
    except deck_mod.EditError as e:
        msg = str(e)
    check("deck add_chart names the kinds it knows", "choose from column, bar" in msg, msg)
    if have_powerpoint():
        o = pptx_power_open([out])
        check("PowerPoint opens a deck with charts made by deck", "OK" in o, o)


def deck_keep_design(d: Path) -> None:
    """insert_from(keep_design=True) brings the other deck's master, only the layouts used and
    its theme, with ids no other master or layout has; copying from the same deck again reuses
    them; no part name appears twice in the file."""
    import collections
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import io, contextlib
    out = d / "kept.pptx"
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(d / "layout.pptx")
        dk.insert_from(d / "sample.pptx", slides="1-2", keep_design=True)
        dk.insert_from(d / "sample.pptx", slides="1", keep_design=True)
        dk.insert_from(d / "anim.pptx", slides="1")
        dk.duplicate(4)
        dk.save(out, backup=False)
    names = zipfile.ZipFile(out).namelist()
    prs = Presentation(out)
    masters = list(prs.slide_masters)
    ids = [e.get("id") for e in prs.part._element.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}sldMasterId")]
    for m in masters:
        ids += [e.get("id") for e in m._element.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}sldLayoutId")]
    kept = [s for s in prs.slides if s.slide_layout.slide_master is masters[-1]]
    check("deck insert_from keep_design: the other deck's master and the 2 layouts used come along once, ids unique",
          len(masters) == 2 and len(list(masters[1].slide_layouts)) == 2 and len(kept) == 3
          and len(ids) == len(set(ids)) and not [n for n, c in collections.Counter(names).items() if c > 1],
          f"masters {len(masters)} layouts {[len(list(m.slide_layouts)) for m in masters]} kept {len(kept)} ids {ids}")
    with contextlib.redirect_stdout(io.StringIO()):
        dk2 = deck_mod.Deck(d / "sample.pptx")
        got = dk2.insert_from(d / "layout.pptx", slides="1")
    check("deck insert_from takes the speaker notes along",
          dk2.slide(got[0]).notes_slide.notes_text_frame.text == "発表メモ", "")
    if have_powerpoint():
        o = pptx_power_open([out])
        check("PowerPoint opens a deck with a second design copied in", "OK" in o, o)


def deck_paste_shapes(d: Path) -> None:
    """paste_shapes copies a drawn figure from another deck's slide into a box on a slide: the
    placeholders stay behind, ids are unique, the connector still joins its two boxes, the
    picture and the web link come along, everything sits in the box, text is scaled with it, and
    theme colours stay theme colours; a placeholder or an unknown shape is refused."""
    import io, contextlib
    from pptx import Presentation
    from pptx.enum.dml import MSO_THEME_COLOR
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.util import Cm, Pt
    from PIL import Image
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    img = d / "paste.png"
    Image.new("RGB", (40, 20), (200, 30, 30)).save(img)
    src = Presentation()                                  # 4:3, another size than the target
    sl = src.slides.add_slide(src.slide_layouts[5])       # title only: the title must not come along
    sl.shapes.title.text = "図の見出し"
    a = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(2), Cm(4), Cm(6), Cm(3))
    a.fill.solid()
    a.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
    run_ = a.text_frame.paragraphs[0].add_run()
    run_.text, run_.font.size = "開始", Pt(20)
    run_.hyperlink.address = "https://example.com/flow"
    b = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(14), Cm(4), Cm(6), Cm(3))
    line = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
    line.begin_connect(a, 3)
    line.end_connect(b, 1)
    sl.shapes.add_picture(str(img), Cm(2), Cm(9), Cm(4), Cm(2))
    src_path = d / "figure_src.pptx"
    src.save(src_path)

    out = d / "pasted.pptx"
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(d / "layout.pptx")
        n = dk.add_slide(title="図を貼る", layout="title_only")
        got = dk.paste_shapes(n, src_path, box=[3, 5, 9, 6])
        again = dk.paste_shapes(n, src_path, shapes="Picture 5", box=[20, 5, 4, 2])
        dk.save(out, backup=False)
    prs = Presentation(out)
    s = prs.slides[n - 1]
    by_id = {sh.shape_id: sh for sh in s.shapes}
    all_ids = [int(e.get("id")) for e in s._element.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")]
    new = [by_id[i] for i in got]
    check("deck paste_shapes: 4 drawn shapes come, the title placeholder does not, ids unique",
          len(got) == 4 and not any(sh.is_placeholder for sh in new) and len(all_ids) == len(set(all_ids))
          and len(again) == 1, f"{got} {again} {all_ids}")
    cxn = next(sh for sh in new if sh.shape_type == 9)    # MSO_SHAPE_TYPE.LINE
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    st, en = cxn._element.find(f".//{A}stCxn"), cxn._element.find(f".//{A}endCxn")
    check("deck paste_shapes: the connector still joins the two pasted boxes",
          st is not None and en is not None and {int(st.get("id")), int(en.get("id"))} == set(got[:2]),
          f"{None if st is None else st.get('id')} {None if en is None else en.get('id')} {got}")
    pics = [sh for sh in s.shapes if sh.shape_type == 13]
    check("deck paste_shapes: pictures come with their image, the web link with it",
          len(pics) == 2 and all(p.image.blob[:4] == b"\x89PNG" for p in pics)
          and any(r.is_external and r.target_ref == "https://example.com/flow" for r in s.part.rels.values()),
          f"{len(pics)}")
    l, t, r_, b_ = (min(sh.left for sh in new), min(sh.top for sh in new),
                    max(sh.left + sh.width for sh in new), max(sh.top + sh.height for sh in new))
    box = (Cm(3), Cm(5), Cm(12), Cm(11))
    first = new[0]
    sz = first.text_frame.paragraphs[0].runs[0].font.size.pt
    check("deck paste_shapes: the figure fits the box, centred, text and its margins scaled, theme colour kept",
          l >= box[0] - 2 and t >= box[1] - 2 and r_ <= box[2] + 2 and b_ <= box[3] + 2
          and (abs(l - box[0]) < 2 or abs(t - box[1]) < 2) and 8 <= sz < 20
          and first.fill.fore_color.theme_color == MSO_THEME_COLOR.ACCENT_1
          and first.text_frame.margin_left < Cm(0.25),           # margins shrink with the text
          f"{(l, t, r_, b_)} {box} {sz} {first.text_frame.margin_left}")
    errors = []
    for bad in ("Title 1", "no such shape"):
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                dk.paste_shapes(n, src_path, shapes=bad)
        except deck_mod.EditError as e:
            errors.append(str(e))
    check("deck paste_shapes refuses a placeholder and an unknown shape, saying which",
          len(errors) == 2 and "placeholder" in errors[0] and "no shape 'no such shape'" in errors[1], str(errors))
    if have_powerpoint():
        o = pptx_power_open([out])
        check("PowerPoint opens a deck with shapes pasted in", "OK" in o, o)


def deck_story(d: Path) -> None:
    """pptx_story finds what an edit typically breaks: a slide added on a topic another slide
    covers, ①②④ titles, an agenda out of step with the slides, a term used before the slide that
    explains it; the summary repeating the body is not reported; add_slide says when the title is
    taken."""
    import io, contextlib
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import pptx_story
    out = d / "story.pptx"
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        dk = deck_mod.Deck(d / "layout.pptx", clear=True)
        dk.add_slide(title="業務改善の提案", subtitle="集計作業の自動化")
        dk.add_slide(title="目次", body="背景\n導入手順\n費用\n体制")
        dk.add_slide(title="① 背景", body="手作業の集計に毎月 20 時間かかっている\nKPI の確認が月末に間に合わない")
        dk.add_slide(title="② 費用", body="初期費用は 120 万円、月額は 5 万円を見込む\n3 年で投資を回収できる見込み")
        dk.add_slide(title="④ 導入手順", body="現行の集計表を棚卸しして項目をそろえる\n取り込み用の様式を決めて部署に配る\n"
                                                 "自動集計を 1 か月並行して動かし結果を照合する")
        dk.add_slide(title="導入の進め方", body="現行の集計表を棚卸しして項目をそろえる\n取り込み用の様式を決めて部署に配る\n"
                                                 "自動集計を 1 か月並行して動かし結果を照合する\n"
                                                 "KPI（重要業績評価指標）を月次で確認する")
        dk.add_slide(title="まとめ", body="初期費用は 120 万円、月額は 5 万円を見込む\n集計の手間をなくし、月末に間に合わせる")
        dk.add_slide(title="② 費用", body="費用の内訳")
        dk.save(out, backup=False)
    check("deck add_slide says when another slide already has the title",
          "slide 4 already has the title '② 費用'" in buf.getvalue(), buf.getvalue()[-400:])
    dk.delete("8")
    dk.save(out, backup=False)
    rep = pptx_story.story(Presentation(out))
    kinds = [f["kind"] for f in rep["findings"]]
    msgs = "\n".join(f["message"] for f in rep["findings"])
    check("pptx_story: the slide added on a covered topic is paired with the original, the summary is not",
          any(f["kind"] == "duplicate" and f["slides"] == [5, 6] for f in rep["findings"])
          and not any(7 in f["slides"] for f in rep["findings"] if f["kind"] == "duplicate"), msgs)
    check("pptx_story: ①②④ titles are reported with the missing 3",
          any(f["kind"] == "numbering" and "3 missing" in f["message"] for f in rep["findings"]), msgs)
    check("pptx_story: the agenda's missing item and its order against the slides are reported",
          "lists '体制'" in msgs and "lists '導入手順' (slide 5) before '費用' (slide 4)" in msgs, msgs)
    check("pptx_story: a term used before the slide that explains it is reported",
          "'KPI' is used on slide 3 before slide 6 explains it" in msgs, msgs)
    check("pptx_story: nothing else is reported", sorted(kinds) == ["agenda", "agenda", "duplicate", "numbering", "term"],
          msgs)
    o = run(EDIT / "pptx_story.py", out, expect_ok=False)
    check("pptx_story CLI prints the story map and the findings", "## Story" in o and "| 6 |" in o
          and "### Duplicate (1)" in o and "Left out of the duplicate check" in o, o[-600:])
    lines = [{"lines": ["社外秘 株式会社サンプル", f"項目 {k}"]} for k in range(6)]
    check("pptx_story leaves out lines on most slides, command lines and status lines",
          "社外秘株式会社サンプル" in pptx_story._boilerplate(lines)
          and pptx_story._looks_like_code("openssl req -new -key server.key -out server.csr")
          and not pptx_story._looks_like_code("git add で記録する変更を選ぶ")
          and not pptx_story._defines("結合テスト: 70%", "結合テスト")
          and not pptx_story._defines("Acme: acme.example.com/pricing", "Acme")
          and pptx_story._defines("コミット: ある時点の変更を、説明を付けて記録したもの", "コミット"), "")
    out_line = "Peer certificate: CN=localhost"
    shown = [{"n": k, "kind": "content", "part": "", "title": f"slide {k}", "top": [],
              "lines": ["subject=CN=localhost"] if k == 1 else ["x", "y"] if k < 4 else [out_line],
              "code": ["subject=CN=localhost"] if k == 1 else [out_line] if k == 4 else []} for k in range(1, 5)]
    check("pptx_story does not take a command's output (CN=localhost) for a term being explained",
          not pptx_story.terms(shown), str(pptx_story.terms(shown)))
    o = run(ROOT / "tests" / "story_bench.py", expect_ok=False)
    check("pptx_story on the benchmark decks: recall, noise and clean-deck findings within the bar",
          o.strip().endswith("PASS"), o[-600:])
    o = run(EDIT / "pptx_review.py", out)
    check("pptx_review prints the deck's purpose, the titles read alone and the signals",
          "**Looks like" in o and "## Titles read alone" in o and "## Signals" in o
          and "references/story-review.md" in o, o[-600:])
    o = run(EDIT / "pptx_review.py", out, "--type", "proposal")
    check("pptx_review --type proposal checks for the answer up front and the ask",
          "conclusion is not up front" in o and "do not ask for anything" in o, o[-600:])
    check("pptx_review's method is shipped with the skill",
          (ROOT / "office-edit" / "references" / "story-review.md").exists(), "")
    o = run(ROOT / "tests" / "review_bench.py", expect_ok=False)
    check("pptx_review on the benchmark titles and decks: titles, signals and deck type within the bar",
          o.strip().endswith("PASS"), o[-600:])


def deck_autofit(d: Path) -> None:
    """build shrinks text that does not fit its placeholder (never below 12 pt) and says when that
    is not enough; --no-fit leaves it."""
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import pptx_check as pc
    import io, contextlib
    item = "- 要点: 当社の売上は前年比で増加しました。新規顧客の獲得とサービス改善が寄与しています。\n"
    (d / "long.md").write_text("## 少し長い\n" + item * 9 + "\n## 長すぎる\n" + item * 30, encoding="utf-8")
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        dk = deck_mod.build(d / "sample.pptx", d / "long.md", d / "long.pptx")
        raw = deck_mod.build(d / "sample.pptx", d / "long.md", d / "long_raw.pptx", fit=False)
    o = buf.getvalue()

    def state(deck, n):
        it = [i for i in pc.collect(deck.slide(n), n) if i.kind == "text" and i.text.startswith("要点")][0]
        pc.estimate(it)
        size = next(r.font.size.pt for p in it._shape.text_frame.paragraphs for r in p.runs if r.font.size) \
            if any(r.font.size for p in it._shape.text_frame.paragraphs for r in p.runs) else None
        return it.need_h <= it.room_h + 0.5, size
    fits1, size1 = state(dk, 1)
    fits2, size2 = state(dk, 2)
    raw_fits, raw_size = state(raw, 1)
    check("deck build fits long text by smaller type, stops at 12 pt and says so; fit=False leaves it",
          fits1 and size1 and 12 <= size1 < 28 and not fits2 and size2 == 12 and "still too long at 12 pt" in o
          and not raw_fits and raw_size is None, o[-600:] + f" {size1} {size2} {raw_size}")


def pptx_rotation(d: Path) -> None:
    """A shape turned 90 degrees is judged by the area it covers once turned: a long bar near the
    bottom, turned upright, runs off the slide; the same bar lying flat does not."""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Cm
    prs = Presentation()
    for rot in (0, 90):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(5), Cm(16), Cm(12), Cm(1))
        bar.name = "帯"
        bar.text_frame.text = "見出しの帯"
        bar.rotation = rot
    prs.save(d / "rotated.pptx")
    o = run(EDIT / "pptx_check.py", d / "rotated.pptx", "--engine", "estimate", expect_ok=False)
    o = problems_only(o)
    s1 = o.split("## Slide 1")[1].split("## Slide")[0] if "## Slide 1" in o else ""
    check("pptx_check: a turned shape is judged by where it is drawn", "## Slide 2" in o and "帯" in o.split("## Slide 2")[1]
          and "帯" not in s1, o)
    if have_powerpoint():
        o = run(EDIT / "pptx_check.py", d / "rotated.pptx", "--engine", "office", expect_ok=False)
        check("pptx_check with PowerPoint: a turned text is not taken as overflowing (PowerPoint reports it as drawn)",
              "Off the slide" in o and "Text does not fit" not in o and "measured by PowerPoint" in o, o)


def pptx_font_learning(d: Path) -> None:
    """Fonts the width table lacks are measured once in PowerPoint and remembered, so the next
    estimate uses them; without PowerPoint the remembered widths are still read."""
    sys.path.insert(0, str(EDIT))
    import pptx_check as pc
    from pptx import Presentation
    from pptx.util import Pt, Cm
    cache = d / "font-cache.json"
    os.environ["OFFICE_EDIT_FONT_CACHE"] = str(cache)
    pc._learned.data = None
    try:
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Cm(2), Cm(2), Cm(9), Cm(3))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text, r.font.size, r.font.name = "Revenue grew 12%", Pt(16), "Bahnschrift"
        path = d / "font_unknown.pptx"
        prs.save(path)
        check("fonts_in lists the typefaces a deck names", "Bahnschrift" in pc.fonts_in(Presentation(path)), "")
        cache.write_text('{"社内フォント": [0.6, 0.7, 0.6, 0.3, 1.0, 1.0, 1.0, 0.5]}', encoding="utf-8")
        pc._learned.data = None
        check("remembered widths are used for a font the table lacks", pc.char_em("a", "社内フォント", None) == 0.6, "")
        if have_powerpoint():
            got = pc.learn_fonts(Presentation(path))
            pc._learned.data = None
            again = pc.learn_fonts(Presentation(path))
            check("a font the table lacks is measured in PowerPoint once, then remembered",
                  got == ["Bahnschrift"] and again == [] and "bahnschrift" in cache.read_text(encoding="utf-8")
                  and pc.char_em("a", "Bahnschrift", None) != pc._UNKNOWN[0], str(got) + str(again))
    finally:
        os.environ["OFFICE_EDIT_FONT_CACHE"] = str(d / "font-widths.json")
        pc._learned.data = None


def pptx_consistency(d: Path) -> None:
    """--consistency lists what differs between slides of one layout (a moved title, another body
    size), fonts and colours outside the theme and edges that almost line up; a tidy deck has none."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Cm, Pt
    prs = Presentation()
    for k in range(4):
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = f"題{k}"
        s.placeholders[1].text = "本文の要点"
    prs.save(d / "tidy.pptx")
    s3, s4 = prs.slides[2], prs.slides[3]
    s3.shapes.title.top = s3.shapes.title.top + Cm(1)
    for r in s4.placeholders[1].text_frame.paragraphs[0].runs:
        r.font.size, r.font.name = Pt(20), "Meiryo"
        r.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    a = s4.shapes.add_textbox(Cm(2.0), Cm(14), Cm(6), Cm(1)); a.name = "注記A"; a.text_frame.text = "注記"
    b = s4.shapes.add_textbox(Cm(2.2), Cm(16), Cm(6), Cm(1)); b.name = "注記B"; b.text_frame.text = "注記"
    prs.save(d / "untidy.pptx")
    o = run(EDIT / "pptx_check.py", d / "untidy.pptx", "--engine", "estimate", "--consistency", expect_ok=False)
    tidy = run(EDIT / "pptx_check.py", d / "tidy.pptx", "--engine", "estimate", "--consistency", expect_ok=False)
    check("pptx_check --consistency: moved title, odd body size, foreign font and colour, near-miss edges",
          'Title placed differently from the other "Title and Content" slides: slide(s) 3' in o
          and "20 pt on slide(s) 4" in o and "Font outside the theme: Meiryo on slide(s) 4" in o
          and "#FF0000 on slide(s) 4" in o and "'注記A' and '注記B' left edges differ by 0.20 cm" in o
          and "Consistency" not in tidy, o + tidy)


def deck_comments(d: Path) -> None:
    """deck.comment adds review comments PowerPoint lists in its Comments pane, by author and at a
    shape, also to a deck that had none; office_review reads them back."""
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import io, contextlib
    out = d / "commented.pptx"
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(d / "sample.pptx")
        dk.comment(1, "数字の出典を書いてください", shape="title", author="検証者")
        dk.comment(1, "二つ目", author="別の人")
        dk.comment(2, "表の単位は?", at=[5, 5], author="検証者")
        dk.save(out, backup=False)
    o = run(ROOT / "office-read" / "scripts" / "office_review.py", out)
    check("deck comment: comments by author on slides, read back by office_review",
          "Comments: 3" in o and "| 1 | 検証者 |" in o and "| 1 | 別の人 |" in o and "表の単位は?" in o, o)
    if have_powerpoint():
        ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8; $pp=New-Object -ComObject PowerPoint.Application;"
              "try { $p=$pp.Presentations.Open($env:DECK,-1,0,0); foreach ($s in $p.Slides) { foreach ($c in $s.Comments) {"
              " \"$($s.SlideIndex) $($c.Author) $([int]$c.Left)\" } }; $p.Close() } catch { 'OPEN FAILED' };"
              " $pp.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pp); [GC]::Collect(); [GC]::WaitForPendingFinalizers()")
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", env={**os.environ, "DECK": str(out)})
        check("PowerPoint lists the comments deck added", "1 検証者" in r.stdout and "1 別の人" in r.stdout
              and re.search(r"2 検証者 14[12]", r.stdout) and "OPEN FAILED" not in r.stdout, r.stdout + r.stderr)


def slide_ranges(d: Path) -> None:
    """A range that runs backwards, a slide the deck lacks, or a list naming nothing is refused by
    every script that takes one, and nothing is written; read as an empty set, 3-1 used to mean
    'all slides' and a replace changed slide 1."""
    from pptx import Presentation
    from pypdf import PdfWriter
    p = Presentation()
    for t in ("Alpha", "Beta", "Gamma"):
        p.slides.add_slide(p.slide_layouts[1]).shapes.title.text = t
    src = d / "ranges.pptx"
    p.save(src)
    out = d / "ranges_out.pptx"
    o = run(EDIT / "pptx_replace.py", src, "--slides", "3-1", "--replace", "Alpha=CHANGED", "--out", out,
            expect_ok=False)
    check("pptx_replace refuses a backwards range and writes nothing", "runs backwards" in o and not out.exists(), o)
    o = run(EDIT / "pptx_replace.py", src, "--slides", "5", "--replace", "Alpha=CHANGED", "--out", out,
            expect_ok=False)
    check("pptx_replace refuses a slide the deck lacks", "do not exist" in o and not out.exists(), o)
    run(EDIT / "pptx_replace.py", src, "--slides", "2-3", "--replace", "Alpha=CHANGED", "--out", out)
    check("pptx_replace with 2-3 leaves slide 1 alone", Presentation(out).slides[0].shapes.title.text == "Alpha", "")
    o = run(EDIT / "pptx_check.py", src, "--slides", "3-1", "--engine", "estimate", expect_ok=False)
    check("pptx_check refuses a backwards range instead of checking every slide", "runs backwards" in o, o[-300:])
    o = run(EDIT / "pptx_edit.py", src, "--out", d / "ranges_del.pptx", "delete", "3-1", expect_ok=False)
    check("pptx_edit delete refuses a backwards range instead of deleting nothing", "runs backwards" in o, o[-300:])
    w = PdfWriter()
    for _ in range(3):
        w.add_blank_page(width=200, height=200)
    pdf = d / "ranges.pdf"
    with open(pdf, "wb") as f:
        w.write(f)
    o = run(EDIT / "pdf_tool.py", "extract", pdf, "--pages", "3-1", "--out", d / "ranges_x.pdf", expect_ok=False)
    check("pdf_tool refuses a backwards page range", "runs backwards" in o and not (d / "ranges_x.pdf").exists(), o)


def deck_relink(d: Path) -> None:
    """New text takes the old text's look but not its link: a linked title rewritten as a new link
    has only the new one, rewritten as plain text has none, a table cell likewise, and the old
    link's relationship goes once nothing refers to it."""
    import io, contextlib
    from pptx import Presentation
    from pptx.util import Pt
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[5])
    s.shapes.title.text = "Old"
    run_ = s.shapes.title.text_frame.paragraphs[0].runs[0]
    run_.hyperlink.address = "https://old.example/"
    run_.font.size = Pt(30)
    tbl = s.shapes.add_table(2, 1, 0, 0, Pt(200), Pt(60)).table
    tbl.cell(1, 0).text = "cell"
    cell_run = tbl.cell(1, 0).text_frame.paragraphs[0].runs[0]
    cell_run.hyperlink.address = "https://old-cell.example/"
    src = d / "relink.pptx"
    p.save(src)

    def links(dk):
        part = dk.slide(1).part
        return sorted(part.rels[e.get(R)].target_ref for e in dk.slide(1)._element.iter(
            "{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick"))

    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(src)
        dk.text(1, "title", "[New](https://new.example/)")
    kept_size = dk.slide(1).shapes.title.text_frame.paragraphs[0].runs[0].font.size
    check("deck text: a relinked title has only the new link and keeps the old size",
          links(dk) == ["https://new.example/", "https://old-cell.example/"] and kept_size == Pt(30), str(links(dk)))
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(src)
        dk.text(1, "title", "Plain words")
        dk.table(1, str(next(sh.shape_id for sh in dk.slide(1).shapes if sh.has_table)), [["head"], ["new cell"]])
    hyper = [r for r in dk.slide(1).part.rels.values() if r.reltype.endswith("/hyperlink")]
    check("deck text and table: plain text over linked text has no link, the old relationships go",
          links(dk) == [] and not hyper, f"{links(dk)} {[r.target_ref for r in hyper]}")


def deck_sections_follow(d: Path) -> None:
    """Sections follow the slides: a deleted slide leaves its section, a duplicate or a new slide
    joins the section it sits in, a moved slide the one it lands in, a fresh start from a template
    drops the template's sections, and pptx_check reports sections naming slides that are gone."""
    import io, contextlib
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    p = Presentation()
    for t in ("Alpha", "Beta", "Gamma"):
        p.slides.add_slide(p.slide_layouts[1]).shapes.title.text = t
    src = d / "secfollow.pptx"
    p.save(src)
    quiet = contextlib.redirect_stdout(io.StringIO())

    def in_line(prs):
        """Read from the XML itself: every slide in exactly one section, no section naming a slide
        that is gone (not through pptx_check, which this test also covers)."""
        p14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
        listed = [x.get("id") for x in prs.part._element.iter(p14 + "sldId")]
        return sorted(listed) == sorted(el.get("id") for el in prs.slides._sldIdLst)

    def fresh():
        dk = deck_mod.Deck(src)
        dk.sections([("First", 1), ("Second", 3)])
        return dk

    with quiet:
        dk = fresh(); dk.delete("3")
    check("deck delete: the deleted slide leaves its section, the emptied section stays",
          dk.sections() == [("First", 1), ("Second", None)] and in_line(dk.prs), str(dk.sections()))
    with quiet:
        dk = fresh(); dk.duplicate(1)
    check("deck duplicate: the copy joins its original's section",
          dk.sections() == [("First", 1), ("Second", 4)] and in_line(dk.prs), str(dk.sections()))
    with quiet:
        dk = fresh(); dk.move(1, 3)
    check("deck move: a moved slide joins the section it lands in",
          dk.sections() == [("First", 1), ("Second", 2)] and in_line(dk.prs), str(dk.sections()))
    with quiet:
        dk = fresh(); dk.add_slide(title="Delta")
    check("deck add_slide: a new slide at the end joins the last section",
          dk.sections() == [("First", 1), ("Second", 3)] and in_line(dk.prs), str(dk.sections()))
    with quiet:
        dk = fresh(); dk.save(d / "secfollow_s.pptx", backup=False)
        dk = deck_mod.Deck(d / "secfollow_s.pptx", clear=True); dk.add_slide(title="New")
    no_list = not list(dk.prs.part._element.iter("{http://schemas.microsoft.com/office/powerpoint/2010/main}sectionLst"))
    check("deck clear=True drops the template's sections", dk.sections() == [] and no_list, str(dk.sections()))
    with quiet:
        fresh().save(d / "secfollow_cli.pptx", backup=False)
    run(EDIT / "pptx_edit.py", d / "secfollow_cli.pptx", "--no-backup", "delete", "3")
    check("pptx_edit delete brings the sections in line too", in_line(Presentation(d / "secfollow_cli.pptx")), "")
    raw = Presentation(d / "secfollow_s.pptx")          # sections, then a slide removed without them
    lst = raw.slides._sldIdLst
    el = list(lst)[2]
    lst.remove(el)
    raw.part.drop_rel(el.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"))
    raw.save(d / "secfollow_bad.pptx")
    o = run(EDIT / "pptx_check.py", d / "secfollow_bad.pptx", "--engine", "estimate", expect_ok=False)
    check("pptx_check reports sections that name slides the deck no longer has",
          "## The deck" in o and "no longer has" in o, o[-400:])
    if have_powerpoint():
        o = pptx_power_open([d / "secfollow_cli.pptx"])
        check("PowerPoint opens a deck whose sections followed a delete", "OK" in o, o)


def pptx_structure(path: Path) -> list[str]:
    """What makes a saved deck broken or untidy inside, read from the file itself and not through
    the scripts under test: every slide id unique and every slide reference resolving, every r:id
    in a slide and its notes pointing at a relationship that exists, shape ids unique per slide,
    each notes page pointing back at its own slide, sections naming each slide exactly once, no
    web link nothing uses, no part name twice in the zip, no slide file in the zip that the deck
    does not list, and no connector or animation naming a shape the slide does not have."""
    import collections
    from pptx import Presentation
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    out = []
    names = zipfile.ZipFile(path).namelist()
    out += [f"part {n} twice in the zip" for n, c in collections.Counter(names).items() if c > 1]
    prs = Presentation(path)
    files = [n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    if len(set(files)) != len(prs.slides):
        out.append(f"{len(set(files))} slide files in the zip for {len(prs.slides)} slides")
    ids = [el.get("id") for el in prs.slides._sldIdLst]
    if len(ids) != len(set(ids)):
        out.append(f"slide ids repeat: {ids}")
    for el in prs.slides._sldIdLst:
        if el.get(R + "id") not in prs.part.rels:
            out.append(f"slide id {el.get('id')} points at no relationship")
    targets = [prs.part.rels[el.get(R + "id")].target_ref for el in prs.slides._sldIdLst
               if el.get(R + "id") in prs.part.rels]
    if len(targets) != len(set(targets)):
        out.append(f"two slides point at one slide file: {sorted(targets)}")
    for n, s in enumerate(prs.slides, start=1):
        parts = [(f"slide {n}", s.part)]
        if s.has_notes_slide:
            parts.append((f"notes of slide {n}", s.notes_slide.part))
            back = [r.target_part for r in s.notes_slide.part.rels.values() if r.reltype.endswith("/slide")]
            if back != [s.part]:
                out.append(f"notes of slide {n} point at another slide")
        for label, part in parts:
            for el in part._element.iter():
                for k, v in el.attrib.items():
                    if k.startswith(R) and v not in part.rels:
                        out.append(f"{label}: {k[len(R):]}={v} has no relationship")
            used = {v for el in part._element.iter() for k, v in el.attrib.items() if k.startswith(R)}
            for rid, rel in part.rels.items():
                if rel.reltype.endswith("/hyperlink") and rid not in used:
                    out.append(f"{label}: web link {rel.target_ref} that nothing uses")
        shape_ids = [c.get("id") for c in s._element.iter(P + "cNvPr")]
        if len(shape_ids) != len(set(shape_ids)):
            out.append(f"slide {n}: shape ids repeat")
        named = [e.get("id") for e in s._element.iter(A + "stCxn", A + "endCxn")]
        named += [e.get("spid") for e in s._element.iter() if e.get("spid") is not None]
        if set(named) - set(shape_ids):
            out.append(f"slide {n}: a connector or animation names shape(s) {sorted(set(named) - set(shape_ids))}")
    listed = [x.get("id") for x in prs.part._element.iter(P14 + "sldId")]
    if list(prs.part._element.iter(P14 + "sectionLst")) and sorted(listed) != sorted(ids):
        out.append(f"sections list {sorted(listed)} but the slides are {sorted(ids)}")
    return out


def deck_combined_edits(d: Path) -> None:
    """Edits in many combinations, each saved and checked for what breaks a deck inside: the
    kind of fault that a test of one edit at a time does not see (a reversed range, a link left
    behind, a section naming a deleted slide were all found this way)."""
    import io, contextlib, random
    from pptx import Presentation
    from pptx.util import Pt
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    base = Presentation()
    for k in range(6):
        s = base.slides.add_slide(base.slide_layouts[1])
        s.shapes.title.text = f"Slide {k + 1}"
        s.placeholders[1].text = f"body {k + 1}"
        s.notes_slide.notes_text_frame.text = f"note {k + 1}"
    base.slides[0].shapes.title.text_frame.paragraphs[0].runs[0].hyperlink.address = "https://one.example/"
    tbl = base.slides[2].shapes.add_table(2, 2, Pt(40), Pt(300), Pt(300), Pt(60)).table
    tbl.cell(1, 1).text = "cell"
    tbl.cell(1, 1).text_frame.paragraphs[0].runs[0].hyperlink.address = "https://cell.example/"
    src = d / "combo_base.pptx"
    base.save(src)
    other = Presentation()
    for t in ("From A", "From B"):
        other.slides.add_slide(other.slide_layouts[1]).shapes.title.text = t
    other_path = d / "combo_other.pptx"
    other.save(other_path)

    def step(dk, rnd):
        count = len(dk.prs.slides)
        op = rnd.choice(["delete", "duplicate", "move", "add", "insert", "text", "link", "table", "paste",
                         "sections", "notes", "slidelink", "connector"])
        n = rnd.randint(1, count)
        if op == "delete" and count > 2:
            dk.delete(str(n))
        elif op == "duplicate":
            dk.duplicate(n)
        elif op == "move" and count > 1:
            dk.move(n, rnd.randint(1, count))
        elif op == "add":
            dk.add_slide(title="Added", body="added body", at=rnd.randint(1, count + 1))
        elif op == "insert":
            dk.insert_from(other_path, slides=str(rnd.randint(1, 2)), at=rnd.randint(1, count + 1))
        elif op == "text":
            dk.text(n, "title", "Plain title")
        elif op == "link":
            dk.text(n, "title", f"[Linked {n}](https://new{n}.example/)")
        elif op == "table":
            frames = [sh for sh in dk.slide(n).shapes if sh.has_table]
            if frames:
                dk.table(n, str(frames[0].shape_id), [["h", "h2"], ["x", "y"]])
        elif op == "paste":
            dk.paste_shapes(n, src, from_slide=3, box=[2, 2, 10, 6])
        elif op == "sections" and count >= 2:
            dk.sections([("First", 1), ("Rest", rnd.randint(2, count))])
        elif op == "notes":
            dk.notes(n, "new note")
        elif op == "slidelink":             # a link to another slide, which a later delete may remove
            dk.add_text(n, "see there", [1, 1, 4, 1])
            box = dk.slide(n).shapes[-1]
            box.click_action.target_slide = dk.slide(rnd.randint(1, count))
        elif op == "connector":             # two boxes joined, then one removed
            from pptx.enum.shapes import MSO_CONNECTOR
            a, b = dk.add_text(n, "A", [1, 10, 2, 1]), dk.add_text(n, "B", [6, 10, 2, 1])
            line = dk.slide(n).shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 1, 1)
            line.begin_connect(dk.shape(n, a), 3)
            line.end_connect(dk.shape(n, b), 1)
            dk.remove(n, rnd.choice([a, b]))
            dk.add_text(n, "new", [1, 12, 2, 1])
        return op

    with contextlib.redirect_stdout(io.StringIO()):      # the plain case behind the first finding
        dk = deck_mod.Deck(src)
        dk.delete("2")
        dk.add_slide(title="After a delete")
        dk.save(d / "combo_named.pptx", backup=False)
    names = zipfile.ZipFile(d / "combo_named.pptx").namelist()
    check("deck: a slide added after a delete gets a file name of its own (no part twice in the zip)",
          len(names) == len(set(names)) and not pptx_structure(d / "combo_named.pptx"),
          str(pptx_structure(d / "combo_named.pptx")))
    problems, ops_run = [], 0
    for seed in range(25):
        rnd = random.Random(seed)
        with contextlib.redirect_stdout(io.StringIO()):
            dk = deck_mod.Deck(src)
            dk.sections([("A", 1), ("B", 3), ("C", 5)])
            done = []
            for _ in range(8):
                done.append(step(dk, rnd))
                ops_run += 1
            out = d / f"combo_{seed}.pptx"
            dk.save(out, backup=False)
        found = pptx_structure(out)
        if found:
            problems.append(f"seed {seed} {done}: {found[:3]}")
    check(f"deck: {ops_run} edits in 25 random sequences leave no broken or dangling structure",
          not problems, "\n".join(problems[:4]))
    if have_powerpoint():
        o = pptx_power_open([d / "combo_0.pptx", d / "combo_7.pptx", d / "combo_19.pptx"])
        check("PowerPoint opens decks made by random edit sequences", o.count("OK") == 3, o)


def deck_references(d: Path) -> None:
    """What points at a slide or a shape follows it when it goes: a link to a deleted slide is
    removed (left, the slide stayed in the file and a slide added later took its file name), a
    connector lets go of a removed shape (left, a new shape given that id took the line), a hover
    link to another deck's slide goes like a click link; and a save that would leave the deck
    broken inside is refused, writing nothing."""
    import io, contextlib
    from pptx import Presentation
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    from pptx_edit import EditError
    p = Presentation()
    for t in ("Alpha", "Beta", "Gamma"):
        p.slides.add_slide(p.slide_layouts[1]).shapes.title.text = t
    src = d / "refs.pptx"
    p.save(src)
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        dk = deck_mod.Deck(src)
        dk.slide(1).shapes.title.click_action.target_slide = dk.slide(3)
        dk.delete("3")
        dk.add_slide(title="New", body="new")
        dk.save(d / "refs_del.pptx", backup=False)
    got = Presentation(d / "refs_del.pptx")
    check("deck delete: a link to the deleted slide goes, its text stays; a slide added after has a file of its own",
          [s.shapes.title.text for s in got.slides] == ["Alpha", "Beta", "New"]
          and got.slides[0].shapes.title.click_action.target_slide is None
          and not pptx_structure(d / "refs_del.pptx") and "1 link(s) to it removed" in buf.getvalue(),
          str(pptx_structure(d / "refs_del.pptx")) + buf.getvalue())
    lp = Presentation(src)
    lp.slides[0].shapes.title.click_action.target_slide = lp.slides[1]
    lp.save(d / "refs_linked.pptx")
    o = run(EDIT / "pptx_edit.py", d / "refs_linked.pptx", "--out", d / "refs_cli.pptx", "delete", "2")
    check("pptx_edit delete of a slide another links to leaves no deleted slide in the file",
          not pptx_structure(d / "refs_cli.pptx") and "link(s) to it removed" in o, o)

    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(src)
        a = dk.add_text(1, "A", [2, 10, 2, 1])
        line = dk.slide(1).shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 1, 1)
        line.begin_connect(dk.shape(1, a), 3)
        c = dk.add_text(1, "C", [12, 10, 2, 1])          # the highest id: the next new shape gets it
        line.end_connect(dk.shape(1, c), 1)
        dk.remove(1, c)
        new = dk.add_text(1, "Unrelated", [12, 14, 2, 1])
        dk.save(d / "refs_cxn.pptx", backup=False)
    ends = [e.get("id") for e in line._element.iter("{%s}stCxn" % deck_mod._NS["a"], "{%s}endCxn" % deck_mod._NS["a"])]
    check("deck remove: the connector lets go of the removed shape, and a new shape with its id does not get it",
          ends == [str(a)] and new == c and not pptx_structure(d / "refs_cxn.pptx"), f"{ends} new={new} c={c}")

    hp = Presentation(src)
    rid = hp.slides[0].part.relate_to(hp.slides[1].part, RT.SLIDE)
    rpr = hp.slides[0].shapes.title.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr()
    hover = OxmlElement("a:hlinkMouseOver")
    hover.set("{%s}id" % deck_mod._NS["r"], rid)
    hover.set("action", "ppaction://hlinksldjump")
    rpr.append(hover)
    hp.save(d / "refs_hover.pptx")
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(src)
        dk.insert_from(d / "refs_hover.pptx", slides="1")
        dk.save(d / "refs_hover_out.pptx", backup=False)
    check("deck insert_from: a hover link to the other deck's slide goes like a click link",
          not pptx_structure(d / "refs_hover_out.pptx"), str(pptx_structure(d / "refs_hover_out.pptx")))

    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(src)
        end = OxmlElement("a:stCxn")
        end.set("id", "999")
        end.set("idx", "0")
        dk.slide(1).shapes._spTree.append(end)       # broken by hand, as a script of one's own might
        try:
            dk.save(d / "refs_broken.pptx", backup=False)
            msg = ""
        except EditError as e:
            msg = str(e)
    check("deck save refuses a deck broken inside by the edits and writes nothing",
          "not written" in msg and "shape 999" in msg and not (d / "refs_broken.pptx").exists(), msg)


def deck_nothing_dropped(d: Path) -> None:
    """Content given to a slide is placed or refused, never left out: body text for a layout
    with no place for it, a value for a cell a merge covers, a second picture or table on one
    outline slide. Bullets nest by indent as Markdown does, two spaces a level or four."""
    import io, contextlib
    from pptx import Presentation
    from pptx.util import Cm
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    from pptx_edit import EditError

    def refused(fn) -> str:
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                fn()
        except EditError as e:
            return str(e)
        return ""

    dk = deck_mod.Deck(d / "sample.pptx")
    count = len(dk.prs.slides)
    msg = refused(lambda: dk.add_slide(title="T", body="Important", layout="Title Only"))
    check("deck add_slide refuses body text the layout has no place for, adding no slide",
          "no place for the body" in msg and len(dk.prs.slides) == count, msg)
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[5])
    t = s.shapes.add_table(2, 2, Cm(2), Cm(4), Cm(10), Cm(3)).table
    t.cell(1, 0).merge(t.cell(1, 1))
    p.save(d / "merged.pptx")
    dk = deck_mod.Deck(d / "merged.pptx")
    frame = next(sh for sh in dk.slide(1).shapes if sh.has_table)
    msg = refused(lambda: dk.table(1, frame.shape_id, [["H1", "H2"], ["Kept", "Lost"]]))
    check("deck table refuses a value for a cell a merge covers, changing nothing",
          "row 2, column 2" in msg and frame.table.cell(0, 0).text == "", msg)
    with contextlib.redirect_stdout(io.StringIO()):
        dk.table(1, frame.shape_id, [["H1", "H2"], ["Kept", ""]])
    frame = dk.shape(1, frame.shape_id)        # the failed call put back a copy of the deck
    check("deck table fills a merged row when the covered cell is left empty", frame.table.cell(1, 0).text == "Kept", "")
    msg = refused(lambda: deck_mod.parse_outline("## Pics\n![a](a.png)\n![b](b.png)\n", d))
    msg2 = refused(lambda: deck_mod.parse_outline("## Tables\n| a | b |\n|---|---|\n| 1 | 2 |\n\ntext\n\n| c | d |\n", d))
    check("deck build refuses a second picture or a second table on one slide, naming the slide",
          "'Pics' has a second picture" in msg and "'Tables' has a second table" in msg2, msg + msg2)
    levels = {}
    for name, md in (("two", "- L0\n  - L1\n    - L2\n      - L3\n        - L4\n"),
                     ("four", "- L0\n    - L1\n        - L2\n    - L1b\n- L0b\n"),
                     ("numbered", "1. L0\n   - L1\n2. L0b\n")):
        body = deck_mod.parse_outline("## H\n" + md, d)[0]["body"]
        levels[name] = [(len(x) - len(x.lstrip())) // 2 for x in body]
    check("deck build: bullets nest by indent, two spaces a level, four, or three under a number",
          levels == {"two": [0, 1, 2, 3, 4], "four": [0, 1, 2, 1, 0], "numbered": [0, 1, 0]}, str(levels))
    p = Presentation()
    p.save(d / "tbox.pptx")
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        dk = deck_mod.Deck(d / "tbox.pptx")
        dk.add_slide(title="T")
        dk.add_table(1, [["A", "B"]] + [["x", "y"]] * 7, box=[2, 4, 12, 6])
        dk.add_table(1, [["A", "B"]] + [["x", "y"]] * 7, box=[2, 11, 12, 1])
    tables = [sh for sh in dk.slide(1).shapes if sh.has_table]
    check("deck add_table: the box's height picks the type size the rows fit at; a box too low is said, with what to do",
          tables[0].height <= Cm(6) and "runs below it" in buf.getvalue() and "split the rows" in buf.getvalue()
          and buf.getvalue().count("runs below it") == 1, buf.getvalue())


def pptx_check_scope(d: Path) -> None:
    """pptx_check finds a line running out sideways from a box that does not wrap, and a table
    whose cells' text makes it grow past its frame, estimated as well as measured; a short line
    and a table that fits are not reported; and the status says how sizes were found and which
    shapes it could not check (a chart's labels). Before, both overflows passed as OK."""
    import io, contextlib
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    p = Presentation()
    p.save(d / "scope_base.pptx")
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(d / "scope_base.pptx")
        dk.add_slide(title="Wide")
        sid = dk.add_text(1, "MMMMMMMMMMMMMMMMMMMM", [2, 5, 1, 2], size=18)
        dk.shape(1, sid).text_frame.word_wrap = False
        short = dk.add_text(1, "ok", [2, 9, 3, 2], size=18)
        dk.shape(1, short).text_frame.word_wrap = False
        dk.add_slide(title="Table")
        dk.add_table(2, [["Header"], ["LONG TEXT " * 150]], box=[2, 4, 8, 2])
        dk.add_slide(title="Fits")
        dk.add_table(3, [["a", "b"], ["1", "2"]], box=[2, 4, 8, 2])
        dk.add_chart(3, [["", "S"], ["x", 1], ["y", 2]], box=[12, 4, 10, 8])
        dk.save(d / "scope.pptx", backup=False)
    engines = ["estimate"] + (["office"] if have_powerpoint() else [])
    for engine in engines:
        o = run(EDIT / "pptx_check.py", d / "scope.pptx", "--engine", engine, expect_ok=False)
        slides = {k: v for k, v in (part.split("\n", 1) for part in o.split("## Slide ")[1:])}
        check(f"pptx_check ({engine}): a line wider than its unwrapped box and a table grown past its frame are "
              "reported; what fits is not",
              "Text wider than its box" in slides.get("1", "") and "(id %d)" % short not in slides.get("1", "")
              # PowerPoint grows the frame on opening, so measured, the grown table runs off the slide
              and ("Table grows past its frame" in slides.get("2", "") or "Off the slide: \"Table 2\"" in slides.get("2", ""))
              and "3" not in slides, o)
    o = run(EDIT / "pptx_check.py", d / "scope.pptx", "--engine", "estimate", expect_ok=False)
    check("pptx_check status says sizes were estimated and names what was not checked",
          "estimated from font widths" in o and "1 shape(s) not checked" in o
          and "## Not checked" in o and "chart: its labels are not measured" in o, o)


def picture_swap_look(d: Path) -> None:
    """Swapping a picture keeps how it is shown: its crop, rotation, flip, outline, alt text and
    id (so animations and connectors stay on it); before, all of these went back to nothing.
    office_diff then reports the new image and the moved box, where it said no differences."""
    import io, contextlib
    from pptx import Presentation
    from pptx.util import Cm, Pt
    from PIL import Image
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    Image.new("RGB", (200, 100), "red").save(d / "swap_a.png")
    Image.new("RGB", (200, 100), "blue").save(d / "swap_b.png")
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    pic = s.shapes.add_picture(str(d / "swap_a.png"), Cm(2), Cm(5), Cm(8), Cm(4))
    pic.crop_left, pic.rotation = 0.2, 30
    pic.line.width = Pt(3)
    pic._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm").set("flipH", "1")
    pic._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr").set("descr", "赤い図")
    p.save(d / "swap.pptx")
    with contextlib.redirect_stdout(io.StringIO()) as buf:
        dk = deck_mod.Deck(d / "swap.pptx")
        dk.picture(1, d / "swap_b.png", replace=pic.shape_id, alt="青い図")
        dk.save(d / "swap_out.pptx", backup=False)
    got = Presentation(d / "swap_out.pptx").slides[0].shapes
    new = got[0]
    xfrm = new._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
    descr = new._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr").get("descr")
    check("deck picture replace keeps crop, rotation, flip, outline and id, and takes the new alt text",
          len(got) == 1 and new.shape_id == pic.shape_id and abs(new.crop_left - 0.2) < 0.001 and new.rotation == 30
          and xfrm.get("flipH") == "1" and new.line.width == Pt(3) and descr == "青い図"
          and new.image.blob == (d / "swap_b.png").read_bytes(), buf.getvalue())
    o = run(ROOT / "office-read" / "scripts" / "office_diff.py", d / "swap.pptx", d / "swap_out.pptx", expect_ok=False)
    check("office_diff reports a swapped picture though no text changed",
          "in how they look" in o and "picture (image file)" in o and "No differences" not in o, o)


def story_hidden(d: Path) -> None:
    """Hidden (backup) slides are marked in the story map, kept out of the order and numbering
    checks of the talk as shown, and compared for duplicates with a note; the review reads the
    shown slides. Before, a hidden copy of a step broke the numbering and read like a duplicate
    to remove, with nothing to say it was hidden."""
    from pptx import Presentation
    p = Presentation()
    for t, b in (("はじめに", "今日は売上の改善策を説明します"),
                 ("手順1 データを集める", "売上データを月ごとに集計する\n顧客ごとの購入回数を出す"),
                 ("予備: 手順1 データを集める", "売上データを月ごとに集計する\n顧客ごとの購入回数を出す"),
                 ("手順2 分析する", "購入回数で顧客を分ける\n離れた顧客を見つける"), ("まとめ", "データを集めて分析する")):
        s = p.slides.add_slide(p.slide_layouts[1])
        s.shapes.title.text, s.placeholders[1].text = t, b
    p.slides[2]._element.set("show", "0")
    p.save(d / "hidden.pptx")
    o = run(EDIT / "pptx_story.py", d / "hidden.pptx", expect_ok=False)
    o_all = run(EDIT / "pptx_story.py", d / "hidden.pptx", "--with-hidden", expect_ok=False)
    check("pptx_story marks a hidden slide, leaves it out of the numbering, notes it on the duplicate",
          "| 3 |  | content, hidden |" in o and "### Numbering" not in o and "### Duplicate (1)" in o
          and "hidden: a backup slide may repeat" in o and "### Numbering" in o_all, o)
    o = run(EDIT / "pptx_review.py", d / "hidden.pptx", expect_ok=False)
    check("pptx_review reads the shown slides and says which are hidden",
          "Hidden slide(s) 3: left out" in o and "3. 予備" not in o and "4. 手順2" in o, o)


def _invariant_deck(d: Path) -> Path:
    """A deck with a bit of everything the invariants below edit: titles and bullets with mixed
    formatting, a table, a chart with a money series and a percentage series, notes, a picture."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Cm
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[1])
    s.shapes.title.text = "Status"
    tf = s.placeholders[1].text_frame
    tf.text = "Approved"
    tf.paragraphs[0].runs[0].font.bold = True
    q = tf.add_paragraph()
    q.text, q.level = "Not approved yet", 1
    s.notes_slide.notes_text_frame.text = "say it slowly"
    s = p.slides.add_slide(p.slide_layouts[5])
    s.shapes.title.text = "Numbers"
    t = s.shapes.add_table(3, 2, Cm(2), Cm(4), Cm(10), Cm(3)).table
    for r, row in enumerate([["Item", "Value"], ["A", "1"], ["B", "2"]]):
        for c, v in enumerate(row):
            t.cell(r, c).text = v
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2"]
    cd.add_series("Sales", [1000, 2000], number_format="#,##0")
    cd.add_series("Margin", [0.125, 0.25], number_format="0.0%")
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(13), Cm(4), Cm(10), Cm(8), cd)
    s.shapes.add_picture(str(d / "red.png"), Cm(2), Cm(9), Cm(4), Cm(2))
    p.slides.add_slide(p.slide_layouts[1]).shapes.title.text = "End"
    out = d / "inv.pptx"
    p.save(out)
    return out


def edit_invariants(d: Path) -> None:
    """Rules every edit keeps, checked across operations rather than one bug at a time: the same
    values written back change neither content nor look (a chart's percentage series stayed a
    percentage only after this was tested); an edit that fails leaves the deck exactly as it
    was, a JSON run of steps included; text set from Python reads back as given; fit never makes
    an overflow worse; content is placed or refused, never dropped."""
    import io, contextlib
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import pptx_check as pc
    import pptx_edit as pe
    from pptx_edit import EditError
    src = _invariant_deck(d)
    quiet = contextlib.redirect_stdout

    def state(k) -> dict:
        """The deck's files and their contents (the zip's own timestamps left out)."""
        z = zipfile.ZipFile(io.BytesIO(k._snapshot()))
        return {n: z.read(n) for n in z.namelist()}

    # 1. the same values written back: no difference in what the slides say or how they look
    with quiet(io.StringIO()):
        dk = deck_mod.Deck(src)
        dk.text(1, "title", "Status", markup=False)
        tbl = next(sh for sh in dk.slide(2).shapes if sh.has_table)
        dk.table(2, tbl.shape_id, [[c.text for c in r.cells] for r in tbl.table.rows])
        ch = next(sh for sh in dk.slide(2).shapes if sh.has_chart)
        dk.chart(2, ch.shape_id, [["", "Sales", "Margin"], ["Q1", 1000, 0.125], ["Q2", 2000, 0.25]])
        dk.notes(1, "say it slowly")
        dk.save(d / "inv_same.pptx", backup=False)
    o = run(ROOT / "office-read" / "scripts" / "office_diff.py", src, d / "inv_same.pptx", expect_ok=False)
    C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    codes = lambda path: [c.text for s in Presentation(path).slides for sh in s.shapes if sh.has_chart
                          for c in sh.chart._chartSpace.iter(f"{C}formatCode")]
    check("the same title, table, chart data and notes written back change nothing, the chart's 0.0% series included",
          "No differences found." in o and codes(d / "inv_same.pptx") == codes(src) == ["#,##0", "0.0%"],
          o + str(codes(d / "inv_same.pptx")))

    # 2. an edit that fails leaves the deck as it was
    failing = {
        "text of only spaces": lambda k: k.text(1, "title", "   "),
        "a slide with a missing picture": lambda k: k.add_slide(title="X", body="Y", picture=str(d / "missing.png")),
        "body on a layout without a place for it": lambda k: k.add_slide(title="X", body="Y", layout="Title Only"),
        "a chart row with an extra value": lambda k: k.chart(2, ch.shape_id, [["", "Sales"], ["Q1", 1, 2]]),
        "a missing shape": lambda k: k.place(1, "nope", left=1),
        "a missing picture swapped in": lambda k: k.picture(2, d / "missing.png", replace="Picture 6"),
        "a deck that is not there": lambda k: k.insert_from(d / "missing.pptx"),
        "every slide deleted": lambda k: k.delete("1-3"),
        "a move past the end": lambda k: k.move(1, 9),
        "an unknown chart kind": lambda k: k.add_chart(1, [["", "S"], ["a", 1]], kind="radar3d"),
    }
    changed, not_refused = [], []
    with quiet(io.StringIO()):
        dk = deck_mod.Deck(src)
        before = state(dk)
        for name, call in failing.items():
            try:
                call(dk)
                not_refused.append(name)
            except (EditError, FileNotFoundError, KeyError, ValueError):
                pass
            if state(dk) != before:
                changed.append(name)
        try:
            deck_mod.apply(dk, [{"op": "text", "slide": 1, "shape": "title", "text": "Changed"},
                                {"op": "delete", "slides": "3"},
                                {"op": "text", "slide": 9, "shape": "title", "text": "no such slide"}])
        except EditError:
            pass
        if state(dk) != before:
            changed.append("a JSON run whose third step fails")
    check("an edit that fails leaves the deck exactly as it was, a JSON run of steps included",
          not changed and not not_refused, f"changed: {changed}; not refused: {not_refused}")

    # 3. text set from Python reads back as it was given
    strings = ["C:\\new\\notes.txt", "a*b* **c** [x](https://example.com)", "  indented\n\nafter a blank line",
               "tab\there and a trailing space ", "1. not a numbered item", "改行\nのある日本語"]
    wrong = []
    with quiet(io.StringIO()):
        dk = deck_mod.Deck(src)
        for s in strings:
            dk.text(1, "ph:1", s, plain=True)
            got = dk.shape(1, "ph:1").text_frame.text
            if got != s:
                wrong.append((s, got))
        dk.text(1, "title", "C:\\new\\x", markup=False)
        if dk.slide(1).shapes.title.text_frame.text != "C:\\new\\x":
            wrong.append(("markup=False", dk.slide(1).shapes.title.text_frame.text))
    check("text set from Python reads back as given: backslashes, asterisks, blank lines, leading spaces",
          not wrong, str(wrong))

    # 4. fit never leaves an overflow worse than it found it, and leaves a fitting box alone
    from pptx.util import Cm, Pt
    from pptx.oxml.xmlchemy import OxmlElement
    worse = []
    for name, size, height, scale in (("fits", 18, 3, None), ("overflows", 40, 1, None),
                                      ("shrinks to fit already", 48, 1, "25000"), ("overflows though shrunk", 60, 1, "70000")):
        p = Presentation()
        s = p.slides.add_slide(p.slide_layouts[6])
        box = s.shapes.add_textbox(Cm(2), Cm(4), Cm(12), Cm(height))
        box.text = "Large text that may not fit"
        box.text_frame.word_wrap = True
        box.text_frame.paragraphs[0].runs[0].font.size = Pt(size)
        if scale:
            body = box.text_frame._txBody.find("{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr")
            norm = OxmlElement("a:normAutofit")
            norm.set("fontScale", scale)
            body.append(norm)

        def over():
            it = next(i for i in pc.collect(s, 1) if i.id == box.shape_id)
            pc.estimate(it)
            return it.need_h - it.room_h
        xml, before = box._element.xml, over()
        with quiet(io.StringIO()):
            pe.fit_by_estimate(p, 1, box, 10)
        after = over()
        if after > max(before, 0) + 0.5 or (before <= 0 and box._element.xml != xml):
            worse.append(f"{name}: {before:.0f} -> {after:.0f} pt over")
    check("fit never makes an overflow worse and leaves a box that fits as it was", not worse, str(worse))

    # 5. looking does not change: inspect, the layout check, the story and the review read the deck
    with quiet(io.StringIO()):
        dk = deck_mod.Deck(src)
        before = state(dk)
        dk.inspect()
        dk.check(engine="estimate", quiet=True)
        dk.story()
        dk.free_area(1)
    check("inspect, check, story and free_area leave the deck as it was", state(dk) == before, "")


def edit_inputs(d: Path) -> None:
    """Smaller cases from the same review: a picture under a "#" heading lands on the title
    slide; a chart's CSV keeps a name with a comma in one field; a slide of another size is
    centred even when its scale stays 1; a picture with an SVG version shows the new image; the
    table estimate is not thrown by a merge in other columns."""
    import io, contextlib, csv
    from pptx import Presentation
    from pptx.util import Cm, Pt
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from PIL import Image
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import pptx_check as pc
    quiet = contextlib.redirect_stdout

    (d / "cover.md").write_text("# Cover\n![Evidence](red.png)\n\n## Next\n- point\n", encoding="utf-8")
    with quiet(io.StringIO()):
        dk = deck_mod.build(d / "sample.pptx", d / "cover.md", d / "cover.pptx", fit=False)
    pics = [sh for sh in Presentation(d / "cover.pptx").slides[0].shapes if sh.shape_type == 13]
    check("deck build puts a picture under a # heading on its title slide", len(pics) == 1, "")

    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    cd = CategoryChartData()
    cd.categories = ["Tokyo, Japan"]
    cd.add_series("Sales, net", [123])
    frame = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(2), Cm(4), Cm(10), Cm(6), cd)
    p.save(d / "csvchart.pptx")
    o = run(EDIT / "pptx_edit.py", d / "csvchart.pptx", "chart", "1", "--shape", str(frame.shape_id), "--show")
    rows = list(csv.reader(io.StringIO(o.strip())))
    check("pptx_edit chart --show writes CSV that reads back: a comma stays inside its field",
          rows == [["", "Sales, net"], ["Tokyo, Japan", "123"]], o)

    sq = Presentation()
    sq.slide_width = sq.slide_height = Cm(10)
    sq.slides.add_slide(sq.slide_layouts[6]).shapes.add_textbox(Cm(1), Cm(1), Cm(3), Cm(1)).text = "SOURCE"
    sq.save(d / "square.pptx")
    wide = Presentation()
    wide.slide_width, wide.slide_height = Cm(20), Cm(10)
    wide.slides.add_slide(wide.slide_layouts[6])
    wide.save(d / "wide.pptx")
    with quiet(io.StringIO()):
        dk = deck_mod.Deck(d / "wide.pptx")
        dk.insert_from(d / "square.pptx")
    check("deck insert_from centres a slide of another size even when its scale stays 1",
          abs(dk.slide(2).shapes[0].left / 360000 - 6) < 0.01, str(dk.slide(2).shapes[0].left / 360000))

    Image.new("RGB", (100, 100), "red").save(d / "svg_old.png")
    Image.new("RGB", (100, 100), "blue").save(d / "svg_new.png")
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    pic = s.shapes.add_picture(str(d / "svg_old.png"), Cm(2), Cm(4), Cm(3), Cm(3))
    svg = Part.load(PackURI("/ppt/media/image9.svg"), "image/svg+xml", p.part.package,
                    b'<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>')
    rid = s.part.relate_to(svg, RT.IMAGE)
    lst, ext = OxmlElement("a:extLst"), OxmlElement("a:ext")
    ext.set("uri", "{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
    ext.append(ext.makeelement("{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip",
                               {"{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed": rid}))
    lst.append(ext)
    pic._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip").append(lst)
    p.save(d / "svgpic.pptx")
    with quiet(io.StringIO()):
        dk = deck_mod.Deck(d / "svgpic.pptx")
        dk.picture(1, d / "svg_new.png", replace=pic.shape_id)
        dk.save(d / "svgpic_out.pptx", backup=False)
    got = Presentation(d / "svgpic_out.pptx").slides[0]
    check("deck picture replace on a picture with an SVG version: the SVG goes, the new image shows",
          "svgBlip" not in got.shapes[0]._element.xml and got.shapes[0].image.blob == (d / "svg_new.png").read_bytes()
          and not any(str(r.target_ref).endswith(".svg") for r in got.part.rels.values()), "")

    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    t = s.shapes.add_table(1, 3, Cm(2), Cm(4), Cm(15), Cm(1)).table
    for c, txt in enumerate(["A", "", "HelloWorld"]):
        t.cell(0, c).text = txt
        if txt:
            t.cell(0, c).text_frame.paragraphs[0].runs[0].font.size = Pt(12)

    def need():
        it = pc.collect(s, 1)[0]
        pc.estimate(it)
        return it.need_h
    before = need()
    t.cell(0, 0).merge(t.cell(0, 1))
    check("pptx_check: merging two cells does not change the estimate for a third cell left alone",
          abs(need() - before) < 1, f"{before} -> {need()}")


def groups_turned(d: Path) -> None:
    """A shape in a group that is turned is checked where it is drawn (before, the group's
    turn was left out, so a picture past the slide's top edge passed as OK), and placed where
    asked inside the group; a move out of the turned group's frame is refused."""
    import io, contextlib
    from pptx import Presentation
    from pptx.util import Cm
    from PIL import Image
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import pptx_edit as pe
    quiet = contextlib.redirect_stdout

    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    g = s.shapes.add_group_shape()
    Image.new("RGB", (1000, 100), "red").save(d / "long.png")
    g.shapes.add_picture(str(d / "long.png"), Cm(0.2), Cm(1), Cm(10), Cm(1))
    box = g.shapes.add_textbox(Cm(0.2), Cm(2.5), Cm(2), Cm(1))
    box.text = "in group"
    g.rotation = 90
    p.save(d / "turned.pptx")
    o = run(EDIT / "pptx_check.py", d / "turned.pptx", "--engine", "estimate", expect_ok=False)
    where = lambda k: deck_mod._slide_box(k.shape(1, box.shape_id)._element, deck_mod._groups_of(k.shape(1, box.shape_id)._element))
    with quiet(io.StringIO()):
        dk = deck_mod.Deck(d / "turned.pptx")
        l0, t0 = where(dk)[:2]
        dk.place(1, box.shape_id, top=t0 / 360000 + 2)         # down the turned group, still inside it
        try:
            dk.place(1, box.shape_id, left=20)                   # out of the group's frame
            refused = ""
        except pe.EditError as e:
            refused = str(e)
    gb = where(dk)
    check("a shape in a turned group is checked where it is drawn (past the top edge) and placed where asked "
          "inside it; a move out of the turned group's frame is refused",
          "past the top edge" in o and abs(gb[0] - l0) < 400 and abs((gb[1] - t0) / 360000 - 2) < 0.01
          and "turned or flipped group" in refused, o + str([v / 360000 for v in gb]) + refused)


def deck_saved_twice(d: Path) -> None:
    """A deck saved, edited and saved again keeps its slides in order, none twice: python-pptx
    remembers a relationship's target file name at the first save, so after the slides were
    renamed the second save pointed slides at the wrong files."""
    import io, contextlib
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    quiet = contextlib.redirect_stdout

    p = Presentation()
    for k in "ABCD":
        p.slides.add_slide(p.slide_layouts[1]).shapes.title.text = k
    p.save(d / "twice.pptx")
    got = {}
    for name, steps in (("move", [("move", 4, 1)]), ("add then move", [("add", "E", 1), ("move", 4, 1)]),
                        ("delete then add", [("delete", "1"), ("add", "E", None)])):
        with quiet(io.StringIO()):
            dk = deck_mod.Deck(d / "twice.pptx")
            dk.save(d / "twice_1.pptx", backup=False)
            for op, *args in steps:
                if op == "move":
                    dk.move(*args)
                elif op == "delete":
                    dk.delete(*args)
                else:
                    dk.add_slide(title=args[0], at=args[1])
            dk.save(d / "twice_2.pptx", backup=False)
        got[name] = [s.shapes.title.text for s in Presentation(d / "twice_2.pptx").slides] + pptx_structure(d / "twice_2.pptx")
    check("a deck saved, edited and saved again keeps its slides in order, none twice",
          got == {"move": ["D", "A", "B", "C"], "add then move": ["C", "E", "A", "B", "D"],
                  "delete then add": ["B", "C", "D", "E"]}, str(got))


def diff_formats(d: Path) -> None:
    """office_diff compares formatting character by character: bold moved from one word to
    another, and a changed Japanese font, are reported (before, both gave no differences)."""
    from pptx import Presentation
    from pptx.oxml.xmlchemy import OxmlElement
    sys.path.insert(0, str(EDIT))

    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[5])
    tf = s.shapes.title.text_frame
    tf.text = ""
    for word, bold in (("Approved", True), (" Not approved", False)):
        r = tf.paragraphs[0].add_run()
        r.text, r.font.bold = word, bold
    ea = OxmlElement("a:ea")
    ea.set("typeface", "Yu Gothic")
    tf.paragraphs[0].runs[0]._r.get_or_add_rPr().append(ea)
    p.save(d / "fmt_a.pptx")
    tf.paragraphs[0].runs[0].font.bold, tf.paragraphs[0].runs[1].font.bold = False, True
    ea.set("typeface", "MS Mincho")
    p.save(d / "fmt_b.pptx")
    o = run(ROOT / "office-read" / "scripts" / "office_diff.py", d / "fmt_a.pptx", d / "fmt_b.pptx", expect_ok=False)
    check("office_diff reports bold moved from one word to another and a changed Japanese font",
          "'Approved' bold ea Yu Gothic; 'Not approved' not bold" in o
          and "'Approved' not bold ea MS Mincho; 'Not approved' bold" in o, o)



def deck_lining_up(d: Path) -> None:
    """Lining shapes up without computing cm: align, distribute, match_size, grid boxes and snap;
    lines attached to shapes come along to the connection sites PowerPoint itself uses, an oval's
    and a triangle's included (their sites are not numbered as a rectangle's)."""
    import io, contextlib, json as _json
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import pptx_check as pc
    from pptx_edit import EditError, EMU_CM
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    out = d / "lining.pptx"
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck.new(out)
        n = dk.add_slide(title="流れ", layout="Title Only")
        a = dk.add_shape(n, "rect", [2, 5, 5, 2], text="A")
        b = dk.add_shape(n, "oval", [9, 5.3, 4, 3], text="B")
        c = dk.add_shape(n, "triangle", [20, 4.8, 5, 2.5], text="C")
        ab = dk.add_line(n, a, b)
        bc = dk.add_line(n, b, c)
        dk.align(n, [a, b, c], "middle")
        dk.distribute(n, [a, b, c], within="area")
        area = dk.grid(n)["area"]
        half = dk.add_text(n, "左半分", {"cols": "1-6", "rows": "6"})
        refused = []
        for bad in ({"cols": "0-3"}, {"cols": "8-2"}, {"columns": "1-6"}, [1, 2, 3]):
            try:
                dk.add_text(n, "x", bad)
                refused.append(None)
            except EditError as e:
                refused.append(str(e))
        before = [(sh.shape_id, sh.left, sh.top) for sh in dk.slide(n).shapes]
        try:
            dk.align(n, [a, "no such shape"], "left")
            kept = False
        except EditError:
            kept = [(sh.shape_id, sh.left, sh.top) for sh in dk.slide(n).shapes] == before
        n2 = dk.add_slide(title="ずれ", layout="Title Only")
        p1 = dk.add_shape(n2, "rect", [5.0, 5, 6, 2])
        p2 = dk.add_shape(n2, "rect", [5.2, 8, 6, 2])
        p3 = dk.add_shape(n2, "rect", [14, 5.0, 6, 4])
        p4 = dk.add_shape(n2, "rect", [22, 6.0, 6, 2])          # middle-aligned with p3, top 1 cm apart
        p5 = dk.add_shape(n2, "rect", [14, 12.0, 6, 2])
        p6 = dk.add_shape(n2, "rect", [14.3, 15.0, 4, 2])
        dk.match_size(n2, [p5, p6])
        moves = dk.snap(slides=str(n2))
        dk.save()
    p = Presentation(out)
    s = {sh.shape_id: sh for sh in p.slides[0].shapes}

    def cxn(line, tag):
        return s[line]._element.find(f".//{A}{tag}")
    check("add_line attaches to the sites PowerPoint numbers: an oval's left is 2 and right 6, a triangle's left 1",
          cxn(ab, "stCxn").get("idx") == "3" and cxn(ab, "endCxn").get("idx") == "2"
          and cxn(bc, "stCxn").get("idx") == "6" and cxn(bc, "endCxn").get("idx") == "1",
          str([(cxn(x, t).get("idx")) for x in (ab, bc) for t in ("stCxn", "endCxn")]))
    mid = [s[k].top + s[k].height / 2 for k in (a, b, c)]
    lefts = [s[k].left for k in (a, b, c)]
    gaps = [s[b].left - (s[a].left + s[a].width), s[c].left - (s[b].left + s[b].width)]
    check("align middle lines up the middles; distribute within the area puts the ends at its edges, gaps equal",
          max(mid) - min(mid) <= 2 and abs(gaps[0] - gaps[1]) <= 2
          and abs(lefts[0] / EMU_CM - area[0]) < 0.01
          and abs((s[c].left + s[c].width) / EMU_CM - (area[0] + area[2])) < 0.01, f"{mid} {gaps} {lefts} {area}")
    ln = s[ab]
    ln2 = s[bc]
    tri_left = s[c].left + s[c].width / 4
    check("lines follow the moved shapes to their sites: rectangle's right, oval's left and right, triangle's left",
          abs(ln.begin_x - (s[a].left + s[a].width)) <= 2 and abs(ln.end_x - s[b].left) <= 2
          and abs(ln.begin_y - mid[0]) <= 2 and abs(ln2.begin_x - (s[b].left + s[b].width)) <= 2
          and abs(ln2.end_x - tri_left) <= 2, f"{ln.begin_x} {ln.end_x} {ln2.begin_x} {ln2.end_x} {tri_left}")
    hb = s[half]
    cw = (area[2] - 0.5 * 11) / 12
    check("a grid box {cols: 1-6, rows: 6} is the left half of the content area's bottom row",
          abs(hb.left / EMU_CM - area[0]) < 0.02 and abs(hb.width / EMU_CM - (6 * cw + 5 * 0.5)) < 0.02
          and abs((hb.top + hb.height) / EMU_CM - (area[1] + area[3])) < 0.02, f"{hb.left} {hb.width} {area}")
    check("bad grid boxes are refused, and a failed align moves nothing",
          all(refused) and "columns 1 to 12" in refused[0] and "unknown key" in refused[2] and kept,
          str(refused) + str(kept))
    t = {sh.shape_id: sh for sh in p.slides[1].shapes}
    check("snap brings almost-aligned edges together and leaves middle-aligned shapes alone",
          t[p1].left == t[p2].left == deck_mod._cm(5.0) and t[p4].top == deck_mod._cm(6.0)
          and t[p6].left == deck_mod._cm(14) and t[p6].width == t[p5].width
          and not pc.near_edges(p.slides[1]) and len(moves) == 2, str(moves))
    with contextlib.redirect_stdout(io.StringIO()):
        steps = d / "align_steps.json"
        steps.write_text(_json.dumps([{"op": "align", "slide": 1, "shapes": [a, c], "to": "top"},
                                      {"op": "distribute", "slide": 1, "shapes": [a, b, c], "gap": 1}]),
                         encoding="utf-8")
    o = run(EDIT / "deck.py", "apply", out, steps, "--out", d / "lining2.pptx")
    q = {sh.shape_id: sh for sh in Presentation(d / "lining2.pptx").slides[0].shapes}
    check("align and distribute run as JSON steps",
          q[a].top == q[c].top and abs(q[b].left - (q[a].left + q[a].width) - deck_mod._cm(1)) <= 2
          and not pptx_structure(d / "lining2.pptx"), o[-300:])
    if have_powerpoint():
        import _office
        script = (
            "$ErrorActionPreference = 'Stop'\n$app = New-Object -ComObject PowerPoint.Application\n"
            "$p = $app.Presentations.Open($env:DECK, $true, $false, $false)\n$s = $p.Slides(1)\n"
            "function Ends($c) { '{0:N1},{1:N1},{2:N1},{3:N1}' -f $c.Left, $c.Top, $c.Width, $c.Height }\n"
            "$was = @{}; foreach ($sh in $s.Shapes) { if ($sh.Connector) { $was[$sh.Name] = Ends $sh } }\n"
            "foreach ($sh in $s.Shapes) { if (-not $sh.Connector -and $sh.Type -eq 1) { $sh.IncrementLeft(1); "
            "$sh.IncrementLeft(-1) } }\n"
            "foreach ($sh in $s.Shapes) { if ($sh.Connector) { 'LINE ' + $was[$sh.Name] + ' ' + (Ends $sh) } }\n"
            "$p.Close()\nif ($env:OFFICE_USER_HAS_IT -ne '1') { $app.Quit() }\n")
        o, _ = _office.run(script, "POWERPNT", {"DECK": str(out)})
        rows = [x.split()[1:] for x in o.splitlines() if x.startswith("LINE ")]
        check("PowerPoint, redrawing the lines from the shapes, puts them where they were saved",
              len(rows) == 2 and all(r[0] == r[1] for r in rows), o[-400:])


def deck_parts(d: Path) -> None:
    """Building without a template and drawing with deck alone: Deck.new gives a 16:9 deck whose
    layouts fit it; add_shape and add_line draw without the theme's shadow, in theme colours, a
    line attached to the shapes it joins; add_text takes a margin, anchor, line spacing and a
    Latin-only font without turning Japanese into Mincho; add_slide keeps * when asked; order
    moves a shape behind the others; a chart gets axis titles, no gridlines and a Japanese font;
    the check names the deck saved and prints once."""
    import io, contextlib
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    from pptx_edit import EditError
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    out = d / "parts.pptx"
    built = io.StringIO()
    with contextlib.redirect_stdout(built):
        dk = deck_mod.Deck.new(out, size="16:9")
        n = dk.add_slide(title="接続の流れ", layout="Title Only")
        a = dk.add_shape(n, "round", [2, 5, 7, 3], text="クライアント", size=20)
        b = dk.add_shape(n, "rect", [22, 5, 7, 3], fill="accent1", line="dark2", text="サーバー", color="light1")
        ln = dk.add_line(n, a, b, color="accent1", width=2.5)
        free = dk.add_line(n, (2, 15), (10, 15), arrow="both", dash="dash")
        bg = dk.add_shape(n, "rect", [2, 10, 27, 5], fill="light2")
        code = dk.add_text(n, "connect((struct sockaddr *)&addr, len);\n/* 失敗したら、もう一度 */", [2, 10, 27, 5],
                           size=18, font="Consolas", margin=0, anchor="middle", line_spacing=1.2)
        jp = dk.add_text(n, "日本語の本文", [2, 16, 10, 1.5], font="メイリオ")
        dk.order(n, bg, "back")
        n2 = dk.add_slide(title="Code", body="(struct sockaddr *) を *そのまま*", markup=False)
        n3 = dk.add_slide(title="Plain", body="first\n\n  indented", plain=True)
        n4 = dk.add_slide(title="往復時間", layout="Title Only")
        ch = dk.add_chart(n4, [["", "つなぎ直す", "使い回す"], ["100回", 120, 8], ["800回", 950, 55]], box=[2, 5, 29, 12],
                          x_title="やりとりの回数", y_title="ミリ秒", gridlines=False)
        try:
            dk.add_shape(n, "star", [1, 1, 1, 1])
            refused = ""
        except EditError as e:
            refused = str(e)
        dk.save()
        rep = dk.check(engine="estimate")
    p = Presentation(out)
    s1 = p.slides[0]
    lay_title = next(ph for ph in p.slide_layouts[0].placeholders if ph.placeholder_format.idx == 0)
    check("Deck.new makes a 16:9 deck whose layouts were widened to it, saved where asked",
          (p.slide_width, p.slide_height) == (deck_mod._cm(33.867), deck_mod._cm(19.05))
          and lay_title.left + lay_title.width <= p.slide_width and lay_title.width > deck_mod._cm(25)
          and not pptx_structure(out), str(pptx_structure(out)))
    shp = {sh.shape_id: sh for sh in s1.shapes}
    line_el = shp[ln]._element
    check("add_shape and add_line draw without the theme's shadow, in theme colours; the line joins its shapes",
          all(shp[k]._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style") is None
              for k in (a, b, ln, free, bg))
          and shp[b].fill.fore_color.theme_color is not None and "stCxn" in line_el.xml and "endCxn" in line_el.xml
          and line_el.find(f".//{A}tailEnd") is not None and shp[free]._element.find(f".//{A}headEnd") is not None
          and shp[free]._element.find(f".//{A}prstDash") is not None and "star" in refused, refused)
    tf = shp[code].text_frame
    runs = [r for p_ in tf.paragraphs for r in p_.runs]
    check("add_text: margin 0, anchor, line spacing; Consolas for Latin leaves Japanese alone; メイリオ sets both; "
          "Japanese marked ja-JP",
          tf.margin_left == 0 and tf.margin_top == 0 and str(tf.vertical_anchor).startswith("MIDDLE")
          and tf.paragraphs[0].line_spacing == 1.2 and runs[0].font.name == "Consolas"
          and runs[1]._r.find(f"{A}rPr/{A}ea") is None and runs[1]._r.find(f"{A}rPr").get("lang") == "ja-JP"
          and shp[jp].text_frame.paragraphs[0].runs[0]._r.find(f"{A}rPr/{A}ea").get("typeface") == "メイリオ", "")
    order = [sh.shape_id for sh in s1.shapes]
    check("order puts a shape behind the others", order.index(bg) < order.index(a), str(order))
    body2 = p.slides[n2 - 1].placeholders[1].text_frame.text
    body3 = p.slides[n3 - 1].placeholders[1].text_frame.text
    check("add_slide markup=False keeps the asterisks; plain=True keeps blank lines and leading spaces",
          body2 == "(struct sockaddr *) を *そのまま*" and body3 == "first\n\n  indented", repr(body2) + repr(body3))
    chart = next(sh for sh in p.slides[n4 - 1].shapes if sh.shape_id == ch).chart
    rpr = chart._chartSpace.find(f".//{{http://schemas.openxmlformats.org/drawingml/2006/chart}}txPr//{A}defRPr")
    check("add_chart: axis titles, no gridlines, Japanese labels in a Japanese font",
          chart.category_axis.axis_title.text_frame.text == "やりとりの回数"
          and chart.value_axis.axis_title.text_frame.text == "ミリ秒" and not chart.value_axis.has_major_gridlines
          and rpr.get("lang") == "ja-JP" and rpr.find(f"{A}ea") is not None, "")
    o = io.StringIO()
    with contextlib.redirect_stdout(o):
        print(repr(rep))
    check("the check names the deck saved, and its result prints as one line",
          "# pptx_check: parts.pptx" in built.getvalue() and o.getvalue().startswith("<pptx_check report:") and o.getvalue().count("\n") == 1, o.getvalue())
    if have_powerpoint():
        o = run(EDIT / "pptx_check.py", out, expect_ok=False)
        check("pptx_check names the file it was given, and PowerPoint opens the deck built from blank",
              "# pptx_check: parts.pptx" in o and "Status:" in o, o[-400:])


def pptx_check_look(d: Path) -> None:
    """Things the layout check passes but a reader notices: a shadow from the theme's style
    (python-pptx draws every shape with it), and breaks PowerPoint made inside a katakana word,
    before a 、 or leaving one character alone on the last line."""
    from pptx import Presentation
    from pptx.util import Cm, Pt
    from pptx.enum.shapes import MSO_SHAPE
    sys.path.insert(0, str(EDIT))
    import pptx_check as pc
    it = pc.Item(1, 2, "T", "text", pc.Box(0, 0, 100, 100))
    it.lines = ["TCPのハンドシェ", "イクを行い", "、そのあと送り", "ます\r", "次の段落は一行\r"]
    found = pc.line_breaks(it)
    check("pptx_check: a katakana word cut at the line end, a line starting with 、 and a short last line are listed",
          len(found) == 3 and "katakana" in found[0] and "'、'" in found[1] and "'ます'" in found[2], str(found))
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(2), Cm(2), Cm(4), Cm(2))
    tb = s.shapes.add_textbox(Cm(2), Cm(6), Cm(6), Cm(4))
    tb.text_frame.word_wrap = True
    tb.text_frame.text = "TCPのハンドシェイクは三回のやりとりで接続を確立します"
    tb.text_frame.paragraphs[0].runs[0].font.size = Pt(20)
    p.save(d / "look.pptx")
    o = run(EDIT / "pptx_check.py", d / "look.pptx", "--engine", "estimate", expect_ok=False)
    check("pptx_check lists a shadow from the theme's style to look at, without counting it as a problem",
          "To look at: Shadow on \"Rectangle 1\"" in o and "**Status: OK**" in o
          and "line breaks are checked only with PowerPoint" in o, o)
    if have_powerpoint():
        o = run(EDIT / "pptx_check.py", d / "look.pptx", expect_ok=False)
        check("pptx_check with PowerPoint finds a katakana word PowerPoint broke across two lines",
              "katakana word is cut" in o, o)


def deck_compare_deleted(d: Path) -> None:
    """The before/after picture shows deleted slides too, each where it was, with an empty right
    side; before, only the slides that remained were compared, so a deletion could not be seen."""
    import io, contextlib
    from pptx import Presentation
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    p = Presentation()
    for t in ("One", "Two", "Three", "Four"):
        p.slides.add_slide(p.slide_layouts[1]).shapes.title.text = t
    src = d / "cmp_before.pptx"
    p.save(src)
    with contextlib.redirect_stdout(io.StringIO()):
        dk = deck_mod.Deck(src)
        dk.delete("2,4")
    seen = {}
    real_render, real_sheet = deck_mod._render_file, deck_mod._sheet
    deck_mod._render_file = lambda path, want, out: {i: Path(f"{out.name}-{i}.png")
                                                     for i in range(1, len(Presentation(path).slides) + 1)}
    deck_mod._sheet = lambda pngs, labels, target, cols, width=480: seen.update(pngs=pngs, labels=labels) or target
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            dk.render(d / "cmp", before=src)
    finally:
        deck_mod._render_file, deck_mod._sheet = real_render, real_sheet
    check("deck render --before: deleted slides appear where they were, with nothing on the right",
          seen.get("labels") == ["was slide 1", "slide 1 now", "was slide 2", "deleted",
                                 "was slide 3", "slide 2 now", "was slide 4", "deleted"]
          and seen["pngs"][3] == "(deleted: not in this version)", str(seen.get("labels")))
    if have_powerpoint():
        with contextlib.redirect_stdout(io.StringIO()):
            made = dk.render(d / "cmp_real", before=src)
        check("deck render --before draws compare.png with the deleted slides", made and made[0].exists(), str(made))


def deck_sections_alt(d: Path) -> None:
    """build makes a PowerPoint section at each "#" heading and takes a picture's alt text from
    ![...]; --consistency lists pictures whose alt text is missing or only a file name."""
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    import io, contextlib
    from pptx import Presentation
    (d / "sections.md").write_text("# 計画\n副題\n\n## 背景\n- 要点\n![売上の棒グラフ](red.png)\n\n# 第2部\n\n## 施策\n- 案\n![](blue.png)\n",
                                   encoding="utf-8")
    out = d / "sections.pptx"
    with contextlib.redirect_stdout(io.StringIO()):
        deck_mod.build(d / "sample.pptx", d / "sections.md", out)
        secs = deck_mod.Deck(out).sections()
    alts = [sh._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr").get("descr")
            for s in Presentation(out).slides for sh in s.shapes if sh.shape_type == 13]
    o = run(EDIT / "pptx_check.py", out, "--engine", "estimate", "--consistency", expect_ok=False)
    check("deck build: sections at each # heading, alt text from ![...]; a picture named only by its file is listed",
          secs == [("計画", 1), ("第2部", 3)] and alts[0] == "売上の棒グラフ"
          and "Pictures without alt text" in o and "slide 4" in o.split("Pictures without alt text")[1], str(secs) + str(alts) + o)
    if have_powerpoint():
        ps = ("$pp=New-Object -ComObject PowerPoint.Application; try { $p=$pp.Presentations.Open($env:DECK,-1,0,0);"
              " $sp=$p.SectionProperties; \"sections=$($sp.Count) second=$($sp.FirstSlide(2))\"; $p.Close() } catch { 'OPEN FAILED' };"
              " $pp.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pp); [GC]::Collect(); [GC]::WaitForPendingFinalizers()")
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", env={**os.environ, "DECK": str(out)})
        check("PowerPoint shows the sections deck wrote", "sections=2 second=3" in r.stdout, r.stdout + r.stderr)


def pptx_animations(d: Path) -> None:
    """Removing an animated shape takes its animations along (PowerPoint refuses a file whose
    animation names a missing shape), a click trigger with nothing left to play goes too, and a
    swapped picture keeps its animation."""
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    src = d / "anim.pptx"
    outs = []
    for name, shapes in (("body", ["本文"]), ("answer", ["答え"]), ("button", ["ボタン"]),
                         ("all", ["本文", "写真", "答え"])):
        dk = deck_mod.Deck(src)
        for sh in shapes:
            dk.remove(1, sh)
        outs.append(dk.save(d / f"anim_{name}.pptx", backup=False))
    swapped = d / "anim_swap.pptx"
    run(EDIT / "pptx_edit.py", src, "--out", swapped, "picture", "1", d / "blue.png", "--replace", "写真")
    outs.append(swapped)
    dangling = []
    for p in outs:
        xml = zipfile.ZipFile(p).read("ppt/slides/slide1.xml").decode()
        ids = set(re.findall(r'<p:cNvPr id="(\d+)"', xml))
        dangling += [f"{p.name}:{x}" for x in re.findall(r'spid="(\d+)"', xml) if x not in ids]
    all_xml = zipfile.ZipFile(d / "anim_all.pptx").read("ppt/slides/slide1.xml").decode()
    check("removing animated shapes leaves no animation naming a missing shape; an empty trigger and timing go",
          not dangling and "<p:timing" not in all_xml
          and "interactiveSeq" not in zipfile.ZipFile(d / "anim_answer.pptx").read("ppt/slides/slide1.xml").decode(),
          str(dangling))
    if have_powerpoint():
        o = pptx_power_open([src] + outs)
        check("PowerPoint opens every edited deck with the animations that should remain",
              o.split() == ["OK", "main=2", "interactive=1", "OK", "main=1", "interactive=1", "OK", "main=2", "interactive=0",
                            "OK", "main=2", "interactive=0", "OK", "main=0", "interactive=0", "OK", "main=2", "interactive=1"], o)


def deck_api(d: Path) -> None:
    """deck.py: an outline becomes slides in the template's layouts (picture beside the text, a
    table, notes, a section), JSON steps edit freely (slides copied in from another deck with
    their chart, a shape moved without losing its inherited position, text on a slide just
    copied), and PowerPoint opens the result."""
    from pptx import Presentation
    deck = EDIT / "deck.py"
    tmpl = d / "template.pptx"
    Presentation().save(tmpl)
    (d / "outline.md").write_text(
        "# 事業計画\n営業企画部\n\n## 背景\n- 市場は成長\n  - 中小企業向け\n> 一分で話す\n\n"
        "## 推移\n- 前年比 12% 増\n![](red.png)\n\n## 実績\n| 地域 | 売上 |\n|---|---|\n| 東 | 1,200 |\n| 西 | 980 |\n\n# 第2部\n",
        encoding="utf-8")
    built = d / "built.pptx"
    o = run(deck, "build", tmpl, d / "outline.md", "--out", built, "--no-check")
    prs = Presentation(built)
    kinds = [s.slide_layout.name for s in prs.slides]
    s3 = prs.slides[2]
    check("deck build: title, content, two-content, table and section slides from the outline, notes kept",
          kinds == ["Title Slide", "Title and Content", "Two Content", "Title and Content", "Section Header"]
          and any(sh.shape_type == 13 for sh in s3.shapes) and "前年比 12% 増" in s3.shapes[1].text_frame.text
          and any(sh.has_table for sh in prs.slides[3].shapes)
          and prs.slides[1].notes_slide.notes_text_frame.text == "一分で話す"
          and "中小企業向け" in prs.slides[1].shapes[1].text_frame.text, o + str(kinds))

    steps = d / "steps.json"
    steps.write_text(json.dumps([
        {"op": "insert_from", "path": str(d / "layout.pptx"), "slides": "4", "at": 2},
        {"op": "text", "slide": 2, "shape": "ph:1", "text": "差し替えた本文"},
        {"op": "duplicate", "slide": 2},
        {"op": "text", "slide": 3, "shape": "title", "text": "複製の題"},
        {"op": "place", "slide": 1, "shape": "title", "top": 1.0},
        {"op": "style", "slide": 4, "shape": "ph:1", "size": 20, "color": "C00000"},
        {"op": "add_text", "slide": 1, "text": "要確認", "box": [20, 0.5, 4, 1.2], "bold": True},
    ], ensure_ascii=False), encoding="utf-8")
    out = d / "applied.pptx"
    o = run(deck, "apply", built, steps, "--out", out, "--no-check")
    prs = Presentation(out)
    names = zipfile.ZipFile(out).namelist()
    t1 = prs.slides[0].shapes.title
    check("deck apply: a slide copied in from another deck brings its chart, and the copy and its duplicate can be edited at once",
          len([n for n in names if re.fullmatch(r"ppt/charts/chart\d+\.xml", n)]) == 2
          and "差し替えた本文" in prs.slides[1].shapes[1].text_frame.text and prs.slides[2].shapes.title.text == "複製の題"
          and prs.slides[1].shapes.title.text == "グラフ", o)
    check("deck apply: moving a placeholder keeps the position it inherited; style and a new text box apply",
          abs(t1.top / 360000 - 1.0) < 0.01 and t1.left > 0 and t1.width > 0
          and all(r.font.size and r.font.size.pt == 20 for p in prs.slides[3].shapes[1].text_frame.paragraphs for r in p.runs)
          and any(sh.has_text_frame and sh.text_frame.text == "要確認" for sh in prs.slides[0].shapes), o)
    o = run(deck, "inspect", built, "--slides", "2")
    free = re.search(r"free: ([\d.]+),([\d.]+) ([\d.]+)x([\d.]+) cm", o)
    check("deck inspect: shapes with font size, theme colours and fonts, and the empty area under short bullets",
          "accent1 4F81BD" in o and "## Slide 2 [Title and Content / content]" in o and "pt 2 para: '市場は成長 / 中小企業向け'" in o
          and free is not None and float(free[3]) > 8 and float(free[4]) > 5, o)
    sys.path.insert(0, str(EDIT))
    import deck as deck_mod
    dk = deck_mod.Deck(built)
    box = dk.free_area(2)
    dk.picture(2, d / "red.png", box="free")
    dk.style(2, "ph:1", color="accent2")
    pic = [sh for sh in dk.slide(2).shapes if sh.shape_type == 13][0]
    body = dk.slide(2).shapes[1].text_frame.paragraphs[0].runs[0]
    check("deck: a picture placed in the free area stays clear of the text; a theme colour is kept as one",
          pic.top / 360000 >= box[1] - 0.01 and body.font.color.theme_color is not None
          and not any("Overlap" in p for p in sum(dk.check(engine="estimate", quiet=True).problems.values(), [])), str(box))
    match = deck_mod._match_slides(built, Presentation(out))
    check("deck render --before pairs each slide with what it was by title and text, not by number",
          match == {1: 1, 4: 2, 5: 3, 6: 4, 7: 5}, str(match))
    bad = d / "bad.json"
    bad.write_text('[{"op": "explode"}]', encoding="utf-8")
    o = run(deck, "apply", built, bad, "--out", d / "x.pptx", expect_ok=False)
    check("deck apply names the step and the allowed ops when a step is wrong", "step 1: unknown op 'explode'" in o, o)
    if have_powerpoint():
        ps = ("$pp=New-Object -ComObject PowerPoint.Application; foreach ($f in $env:DECKS.Split('|')) {"
              "try { $p=$pp.Presentations.Open($f,-1,0,0); \"slides=$($p.Slides.Count)\"; $p.Close() } catch { 'OPEN FAILED' } }; $pp.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pp); [GC]::Collect(); [GC]::WaitForPendingFinalizers()")
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", env={**os.environ, "DECKS": f"{built}|{out}"})
        check("deck: PowerPoint opens the built and the edited deck", "slides=5" in r.stdout and "slides=7" in r.stdout
              and "OPEN FAILED" not in r.stdout, r.stdout + r.stderr)
        o = run(deck, "render", out, "--out", d / "shots")
        o += run(deck, "render", out, "--out", d / "cmp", "--slides", "1-4", "--before", built)
        check("deck render: one numbered sheet of every slide, and a before/after picture",
              (d / "shots" / "sheet.png").exists() and (d / "shots" / "slide-007.png").exists()
              and (d / "cmp" / "compare.png").exists(), o)


def pptx_layout(d: Path) -> None:
    """pptx_check finds what does not fit, overlaps or leaves the slide (estimated everywhere,
    measured where PowerPoint is installed); pptx_edit's slide and shape edits keep a deck that
    opens, and fit makes the overflowing text fit."""
    chk, edit, deck = EDIT / "pptx_check.py", EDIT / "pptx_edit.py", d / "layout.pptx"
    engines = ["estimate"] + (["office"] if have_powerpoint() else [])
    for engine in engines:
        o = run(chk, deck, "--engine", engine, expect_ok=False)
        o = problems_only(o)
        s1, s2, s3 = (o.split(f"## Slide {n}")[1].split("## Slide")[0] if f"## Slide {n}" in o else "" for n in (1, 2, 3))
        check(f"pptx_check ({engine}): text spilling out of its box onto a picture",
              'Text does not fit: "Body"' in s1 and 'runs over "Chart"' in s1, o)
        check(f"pptx_check ({engine}): a label on a photo is listed to look at, a text box on a shape is fine",
              "Placed on top (check it is meant): \"Label\"" in s2 and "Overlap" not in s2 and "Box" not in s2, o)
        check(f"pptx_check ({engine}): text drawn over text and text past the slide's edge; frames alone are not",
              'Overlap: "Left" (id 3) and "Right"' in s3 and 'Off the slide: "Note"' in s3 and "Apart" not in s3
              and "## Slide 4" not in o and "3 problem(s) on 2 slide(s)" in o, o)
    if "office" in engines:
        o = run(chk, deck, "--slides", "1", "--render", d / "slides", expect_ok=False)
        check("pptx_check --render writes the checked slides as pictures",
              (d / "slides" / "slide-001.png").exists() and not (d / "slides" / "slide-002.png").exists(), o)

    work = d / "edited.pptx"
    o = run(edit, deck, "--out", work, "duplicate", "4")
    o += run(edit, work, "--no-backup", "move", "5", "--to", "1")
    o += run(edit, work, "--no-backup", "delete", "4")
    names = zipfile.ZipFile(work).namelist()
    slides = sorted(n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
    charts = sorted(n for n in names if re.fullmatch(r"ppt/charts/chart\d+\.xml", n))
    from pptx import Presentation
    prs = Presentation(work)
    titles = [s.shapes.title.text if s.shapes.title is not None else "" for s in prs.slides]
    check("pptx_edit duplicate / move / delete: the copy has its own chart, the deleted slide leaves the file",
          titles == ["グラフ", "売上の推移", "", "グラフ"] and len(slides) == 4 and len(charts) == 2, o + str(titles) + str(names))
    dup = d / "dup_notes.pptx"
    run(edit, deck, "--out", dup, "duplicate", "1")
    p2 = Presentation(dup)
    check("pptx_edit duplicate takes the speaker notes along",
          p2.slides[1].has_notes_slide and p2.slides[1].notes_slide.notes_text_frame.text == "発表メモ", "")
    o = run(edit, work, "--no-backup", "text", "4", "--shape", "ph:1", "--text", "一つ目の要点\\n  下の段の説明\\n二つ目の要点")
    md = run(READ, work)
    check("pptx_edit text: one paragraph per line, two spaces of indent one level down",
          "- 一つ目の要点\n  - 下の段の説明\n- 二つ目の要点" in md, o + md)
    refit = d / "refit.pptx"
    o_refit = run(edit, work, "--out", refit, "picture", "2", d / "blue.png", "--replace", "Chart", "--refit")
    o = run(edit, work, "--no-backup", "picture", "2", d / "blue.png", "--replace", "Chart")
    prs = Presentation(work)
    pic = [sh for sh in prs.slides[1].shapes if sh.name == "Chart"]
    # the old picture is still shown on another slide, so only this slide lets go of it
    images = [r for r in prs.slides[1].part.rels.values() if r.reltype.endswith("/image")]
    # a square image in a 2:1 box: the box stays, a quarter of the image is cut at top and bottom
    check("pptx_edit picture --replace keeps the box, name and link, crops a square image to the 2:1 box "
          "without stretching it, lets go of the old picture",
          len(pic) == 1 and pic[0].click_action.hyperlink.address == "https://example.com/"
          and pic[0].width == 2 * pic[0].height and abs(pic[0].crop_top - 0.25) < 0.001
          and abs(pic[0].crop_bottom - 0.25) < 0.001 and pic[0].crop_left == 0 and len(images) == 1,
          o + str([r.target_ref for r in images]))
    got = [sh for sh in Presentation(refit).slides[1].shapes if sh.name == "Chart"]
    check("pptx_edit picture --replace --refit fits the new picture in the box at its own proportions",
          len(got) == 1 and got[0].width == got[0].height and got[0].crop_top == 0, o_refit)
    o = run(edit, work, "--out", d / "tight.pptx", "fit", "2", "--shape", "Body", "--engine", "estimate")
    check("pptx_edit fit says when the text cannot fit even at the smallest size", "still too long at 10 pt" in o, o)
    o = run(edit, work, "--no-backup", "fit", "2", "--shape", "Body", "--engine", "estimate", "--min-size", "6")
    o2 = run(chk, work, "--engine", "estimate", "--slides", "2", expect_ok=False)
    check("pptx_edit fit shrinks the text until it fits its box", "**Status: OK**" in o2, o + o2)
    o = run(edit, deck, "--out", d / "nope.pptx", "text", "1", "--shape", "Missing", "--text", "x", expect_ok=False)
    check("pptx_edit names the shapes when --shape matches none", "matches 0 shape(s)" in o and "Body" in o, o)
    if "office" in engines:
        o = run(edit, deck, "--out", d / "fitted.pptx", "fit", "1", "--shape", "Body", "--min-size", "6")
        o2 = run(chk, d / "fitted.pptx", "--slides", "1", expect_ok=False)
        check("pptx_edit fit through PowerPoint, measured afterwards", "measured by PowerPoint" in o and "**Status: OK**" in o2, o + o2)
        sys.path.insert(0, str(EDIT))
        import _office
        out, _ = _office.run("$ErrorActionPreference = 'Stop'\n$app = New-Object -ComObject PowerPoint.Application\n"
                             "try { $p = $app.Presentations.Open($env:SRC, $true, $false, $false); 'SLIDES ' + $p.Slides.Count;"
                             " $p.Close() } finally { $app.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app); [GC]::Collect(); [GC]::WaitForPendingFinalizers() }", "POWERPNT", {"SRC": str(work)}, 120)
        check("PowerPoint opens the edited deck", "SLIDES 4" in out, out)


def main() -> int:
    with tempfile.TemporaryDirectory() as td:
        d = Path(td)
        os.environ["OFFICE_EDIT_FONT_CACHE"] = str(d / "font-widths.json")   # not the user's cache
        run(ROOT / "tests" / "make_samples.py", d)
        xlsx, docx, pptx, csv = d / "sample.xlsx", d / "sample.docx", d / "sample.pptx", d / "sample.csv"

        print("office-read")
        skill_frontmatter()
        o = run(READ, xlsx, "--outline")
        check("xlsx outline lists hidden sheet", "hidden_memo | hidden" in o, o)
        o = run(READ, xlsx, "--sheet", "売上", "--formulas")
        check("xlsx formulas shown", "=B2*C2" in o, o)
        check("xlsx cell comment shown", "商品名は正式名称で" in o, o)
        o = run(READ, xlsx, "--sheet", "big")
        check("xlsx truncation notice", "rows truncated at 200" in o, o)
        o = run(READ, xlsx, "--sheet", "売上")
        check("xlsx grid has column letters and row numbers", "|  | A | B |" in o and "| 6 | 合計 |" in o, o)
        check("xlsx uncached formula is marked, not blank", "=SUM(D2:D4) [uncached]" in o and "WARNING: 4 formula" in o, o)
        check("xlsx text box text extracted with anchor", "| F2 | shape | 注記 | 修正済み: 単価は税抜 |" in o, o)
        o = run(READ, xlsx, "--sheet", "売上", "--cells")
        check("xlsx --cells lists Sheet!A1 = value", "- 売上!B2 = 120" in o, o)
        o = run(ROOT / "office-read" / "scripts" / "xlsx_deps.py", xlsx, "--cell", "売上!D6")
        check("xlsx_deps precedents tree", "- 売上!D6 = =SUM(D2:D4)" in o and "- 売上!B2 = 120" in o, o)
        o = run(ROOT / "office-read" / "scripts" / "xlsx_deps.py", xlsx, "--cell", "売上!B2", "--dependents")
        check("xlsx_deps dependents tree", "  - 売上!D2 = =B2*C2" in o and "    - 売上!D6 = =SUM(D2:D4)" in o, o)
        rules = d / "checks.txt"
        rules.write_text("required 申請書!C2 申請書!D3\nequal 申請書!C2 申請書!C2\ncompare 売上!B2 < 売上!B4\n"
                         "regex 申請書!D3 ^[A-Z]{3}-\\d{3}$\nrequired 売上!E1\ncompare 申請書!F2 > 0\nno_errors\n",
                         encoding="utf-8")
        o = run(ROOT / "office-read" / "scripts" / "xlsx_check.py", xlsx, "--rules", rules, expect_ok=False)
        check("xlsx_check PASS / FAIL / UNKNOWN per rule",
              "| PASS | required 申請書!C2 申請書!D3 |" in o and "| FAIL | required 売上!E1 | empty: 売上!E1 |" in o
              and "| UNKNOWN | compare 申請書!F2 > 0 |" in o and "PASS: 5, FAIL: 1, UNKNOWN: 1" in o, o)
        rv = ROOT / "office-read" / "scripts" / "office_review.py"
        o = run(rv, d / "review.docx")
        check("office_review docx tracked changes + comment",
              "| 2 | insert | reviewer |" in o and "| 2 | delete | reviewer |" in o and "出典を追記してください" in o, o)
        o = run(READ, d / "review.docx")
        check("docx tracked changes and comments marked in place (CriticMarkup) with a change list",
              all(x in o for x in ["{++追加された文++}", "{--削除された文--}", "{>>reviewer: 出典を追記してください<<}",
                                   "## Tracked changes", "| inserted | 追加された文 |"]), o)
        o = run(READ, d / "review.docx", "--accept-changes")
        check("docx --accept-changes prints the accepted text without marks",
              "追加された文" in o and "削除された文" not in o and "{++" not in o and "{>>" not in o, o)
        o = run(READ, d / "merged.docx")
        check("docx header cell spanning two columns names both; groups spanning rows repeat",
              "| 区分 | 項目 | 項目 | 備考 |" in o and "| 基本 | 受注日 | 8 | 任意 |" in o, o)
        code = "\n".join([
            "import md_crosscheck as m",
            "same = lambda a, b: set(m.sentences(a)) == set(m.sentences(b)) != set()",
            "assert same('RFI【あ】......情報提供依頼書のこと。', 'RFI【あ】……情報提供依頼書のこと。')",
            "assert m.sentences('[はじめに [1](#section)](#section)') == {}",
            "assert m.sentences('[第１章 概要 2](#_Toc11)') == {}",
            "assert '3類型に分類する' in m.sentences('1. ３類型に分類する。')",  # the list number goes, the ３ stays (width folded)
            "assert same('| 全ての団体で、<br>必須機能である |', '全ての団体で、必須機能である')",
            "assert same('[RFI【あ】]{.underline}の説明文です。', 'RFI【あ】の説明文です。')",
            "assert m.tables('|  |  |\\n| --- | --- |\\n| a | b |\\n| c | d |\\n') == [2]",
            "assert m.headings('# 目次 {#目次 .TOC-Heading}\\n#\\n## はじめに\\n') == ['はじめに']",
            "assert same('前の{--古い--}{++新しい++}文です。{>>a: x<<}', '前の新しい文です。')",
            "assert m.tables('| 区分 | a |\\n|---|---|\\n| 区分 | |\\n| 区分 | b |\\n') == [2]",
            "assert m.sentences('&#10;</blockquote></td>') == {}",
            "assert same('[figure: x.png 2x2]様式第三号の説明文', '様式第三号の説明文')",
            "print('NORMALISATION OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("cross-check normalisation: leaders, TOC links, full-width digits, cell breaks, spans, rows, marks",
              "NORMALISATION OK" in o.stdout, o.stdout + o.stderr)
        o = run(rv, d / "review.xlsx")
        check("office_review xlsx threaded + legacy", "| メイン!B2 | reviewer |" in o and "reply to reviewer" in o and "| メイン!C2 | taro |" in o, o)
        o = run(rv, d / "review.pptx")
        check("office_review pptx comment", "| 1 | reviewer |" in o and "タイトルを見直す" in o, o)
        o = run(READ, xlsx, "--sheet", "申請書", "--cells")
        check("xlsx display formats (date, percent, thousands, time) with raw shown",
              all(x in o for x in ["申請書!C2 = 2026/10/01", "申請書!F5 = 15%  (raw 0.15)", "申請書!F6 = 1,234.5  (raw 1234.5)",
                                   "申請書!F7 = 9:05"]), o)
        check("xlsx hidden row and column flagged", "申請書!F9 = 非表示の値  [hidden]" in o and "申請書!H2 = 隠し列  [hidden]" in o
              and "hidden rows 9; hidden columns H" in o, o)
        o = run(READ, xlsx, "--sheet", "申請書")
        check("xlsx grid marks hidden row/col", "| 9 (h) |" in o and "| H (h) |" in o, o)
        o = run(READ, xlsx, "--outline")
        check("xlsx outline lists hidden rows/cols", "申請書: rows 9; columns H" in o, o)
        pdir = d / "profs"
        pdir.mkdir()
        (pdir / "sales.md").write_text("# 売上\n\n## 識別\n- match: sheets=売上,申請書\n", encoding="utf-8")
        (pdir / "other.md").write_text("# other\n\n## 識別\n- match: filename=^nomatch\n", encoding="utf-8")
        o = run(READ, xlsx, "--outline", "--profiles-dir", pdir)
        check("profile auto-match by sheets", "Matched profile: " in o and "sales.md (by sheets, given directory)" in o
              and "confirm with the user" in o and "other.md" not in o, o)
        o = run(READ, xlsx, "--profile")
        check("profile skeleton emits match lines", "- match: filename=^sample\\.xlsx$" in o and "- match: sheets=売上,hidden_memo,申請書,big" in o, o)
        o = run(ROOT / "office-read" / "scripts" / "office_find.py", "XYZ-100|発表者", d, "--ext", "xlsx,pptx")
        check("office_find reports file and address", "- 申請書!D3 | XYZ-100" in o and "- Slide 1 notes | ここは発表者ノート" in o, o)
        att = d / "att"
        o = run(READ, d / "mail3.eml", "--extract-attachments", att)
        check("eml headers, body and attachment extraction",
              "| from | 山田 <yamada@example.com> |" in o and "D6 の数式を D2:D5 に広げました" in o
              and (att / "月次報告_修正版.xlsx").exists(), o)
        o = run(ROOT / "office-read" / "scripts" / "mail_digest.py", d, "--threads", "--bodies", "40")
        check("mail_digest chronological thread table", "| 1 | 2026-10-06 09:00 |" in o and "| 3 | 2026-10-10 11:15 |" in o
              and "月次報告_修正版.xlsx |" in o and "## 月次報告の確認依頼  (4 mail(s))" in o, o)
        o = run(ROOT / "office-read" / "scripts" / "office_find.py", r"No\.1[12]", d, "--ext", "eml")
        check("office_find searches mail bodies", "- body line 1 | 評価シートの No.11" in o, o)
        o = run(READ, d / "添付資料.zip")
        check("archive listing", "資料/報告書.docx" in o and "inner.7z" in o and "2 file(s) inside" in o, o)
        ex = d / "ex"
        o = run(ROOT / "office-read" / "scripts" / "unpack.py", d / "添付資料.zip", "--out", ex)
        check("unpack zip with nested 7z", (ex / "資料" / "報告書.docx").exists() and (ex / "inner" / "内側" / "メモ.txt").exists(), o)
        import py7zr as _py7zr
        enc = d / "enc.7z"
        with _py7zr.SevenZipFile(enc, "w", password="pw") as z7:
            z7.writestr("秘密の内容", "機密.txt")
        o = run(ROOT / "office-read" / "scripts" / "unpack.py", enc, "--out", d / "enc_out",
                "--password", "wrong", "--password", "pw", expect_ok=True)
        check("unpack tries password candidates in order", "opened with candidate 2 of 2" in o and (d / "enc_out" / "機密.txt").exists(), o)
        o = run(ROOT / "office-read" / "scripts" / "unpack.py", enc, "--out", d / "enc_out2", "--password", "a", "--password", "b", expect_ok=False)
        check("unpack reports when no candidate works", "none of the 2 password candidate" in o, o)
        o = run(ROOT / "office-read" / "scripts" / "mail_digest.py", d, "--extract", d / "att2", "--deep")
        check("mail_digest --deep summarises attachments and archive contents",
              "| 3 | 月次報告_修正版.xlsx | 003_月次報告_修正版.xlsx | sheets: 売上 6x7 4f" in o
              and "資料/報告書.docx |" in o and "headings: 報告書タイトル / 1. 概要" in o, o)
        msg = ROOT / "tests" / "fixtures" / "sample.msg"
        if msg.exists():
            o = run(READ, msg, "--mail-engine", "olefile")
            check("msg via olefile: subject, body, attachment", "月次報告の修正依頼" in o and "No.11" in o and "見積条件.txt" in o, o)
        else:
            print("  [skip] msg fixture not present")
        dg = d / "diagram.xlsx"
        o = run(READ, dg, "--sheet", "シーケンス")
        check("xlsx sequence diagram reconstructed from shapes (order, direction, labels from text box and cell)",
              all(x in o for x in ["P1->>P2: 注文登録", "P2->>P3: 在庫照会", "P3->>P2: 在庫数", "P2->>P1: 登録完了",
                                   "label from cell G9", "participant P3 as DB"]), o)
        o = run(READ, dg, "--sheet", "フロー")
        check("xlsx flowchart connections, glued and touching",
              "- 開始 → 判定  (glued" in o and "- 判定 → 終了  (glued" in o and "- 判定 → 差戻し  (touching" in o, o)
        o = run(READ, dg, "--sheet", "レイアウト", "--blocks")
        check("xlsx record layout: merged spans and input rules (literal and range)",
              "区分 [B3:E3, 4 cols]" in o and "日付 [B4:I4, 8 cols]" in o and "Block A2:I5:" in o
              and "| K3:K5 | list: 必須, 任意 |" in o and "| L3:L5 | list: 1, 2, 3 (from $N$2:$N$4) |" in o, o)
        o = run(READ, dg, "--sheet", "グラフ")
        check("xlsx chart series and picture size", "売上: 1月=120, 2月=80, 3月=150" in o and "40x20" in o, o)
        rich = d / "seq_rich.xlsx"
        o = run(READ, rich, "--uml", "both", "--drawio", d / "rich.drawio", "--out", d / "rich.md")
        rm = (d / "rich.md").read_text(encoding="utf-8")
        check("sequence: activation, self message from 3 lines, alt/else with conditions, dashed replies, note (mermaid)",
              all(x in rm for x in ["P1->>P2: 注文登録\n    activate P2", "P2->>P2: 検証", "alt 在庫あり\n        P2->>P3: 引当",
                                    "else 在庫なし\n        P2-->>P1: 在庫切れ通知", "Note over P3: 読み取り専用",
                                    "P2-->>P1: 注文番号\n    deactivate P2"]), rm)
        check("sequence: same in PlantUML", all(x in rm for x in ["@startuml", "alt 在庫あり", "P2 --> P1 : 注文番号", "@enduml"]), rm)
        from lxml import etree as _et
        dio = _et.parse(str(d / "rich.drawio"), _et.XMLParser(resolve_entities=False)).getroot()
        dcells = dio.findall(".//mxCell")
        check("draw.io copy keeps lines, arrowheads, dashes and boxes",
              # 3 lifelines + 4 messages + 3 self-message segments + 1 else separator; 6 dashed (lifelines, separator, replies)
              sum(1 for c in dcells if c.get("edge")) == 11 and sum(1 for c in dcells if "dashed=1" in (c.get("style") or "")) == 6
              and any("在庫切れ通知" == c.get("value") for c in dcells) and "Editable copy" in rm, str(len(dcells)))
        frame = next((c for c in dcells if c.get("vertex") and not c.get("value") and "fillColor=none" in (c.get("style") or "")), None)
        check("draw.io copy keeps a transparent frame transparent", frame is not None, str([c.get("style") for c in dcells][:6]))
        lint = ROOT / "office-read" / "scripts" / "diagram_lint.py"
        o = run(lint, d / "rich.md")
        check("diagram_lint: generated diagrams are clean", "2 diagram block(s), 0 with problems" in o, o)
        (d / "broken.md").write_text(rm.replace("        P2->>P3: 引当", "        P2->>P4: 引当")
                                     .replace("    end\n    Note over P3", "    Note over P3", 1), encoding="utf-8")
        o = run(lint, d / "broken.md", expect_ok=False)
        check("diagram_lint: catches undeclared participant and unclosed alt",
              "undeclared participant 'P4'" in o and "'alt' block is never closed" in o, o)
        xc = ROOT / "office-read" / "scripts" / "md_crosscheck.py"
        run(xc, rich, "--out-dir", d / "xr", "--no-render")
        bm = (d / "xr" / "seq_rich.md").read_text(encoding="utf-8")
        (d / "xr" / "seq_rich.md").write_text(bm.replace("    end\n    Note over P3", "    Note over P3", 1), encoding="utf-8")
        (d / "xr" / "_review" / "seq_rich" / "checked.txt").write_text("シーケンス2#diagram ok\n", encoding="utf-8")
        run(xc, rich, "--out-dir", d / "xr", "--no-render")
        rv = (d / "xr" / "_review" / "seq_rich" / "review.md").read_text(encoding="utf-8")
        check("cross-check refuses READY while a diagram block is broken",
              "NEEDS REVIEW" in rv and "## Diagram problems" in rv and "never closed" in rv and (d / "xr" / "seq_rich.drawio").exists(), rv)
        o = run(xc, dg, "--out-dir", d / "xx", "--no-render")
        rv = (d / "xx" / "_review" / "diagram" / "review.md").read_text(encoding="utf-8")
        check("xlsx cross-check: nothing missing, 4 visual checks open",
              "[ok] Text: " in rv and "Visual checks: 0 of 4 confirmed" in rv and "NEEDS REVIEW" in rv, rv)
        ids = re.findall(r"`([^`]+@[0-9a-f]{8})`", rv.split("## Visual checks", 1)[1])
        (d / "xx" / "_review" / "diagram" / "checked.txt").write_text("シーケンス#diagram ok\nグラフ#chart1@00000000 ok\n", encoding="utf-8")
        run(xc, dg, "--out-dir", d / "xx", "--no-render")
        rv = (d / "xx" / "_review" / "diagram" / "review.md").read_text(encoding="utf-8")
        check("visual check ids match exactly, with the content fingerprint (no prefix, no old id)",
              "Visual checks: 0 of 4 confirmed, 2 recorded for content that has since changed" in rv, rv[:1500])
        dio_text = (d / "xx" / "diagram.drawio").read_text(encoding="utf-8")
        check("draw.io chart placeholder carries the series values", "売上: 1月=120, 2月=80, 3月=150" in dio_text, dio_text[:300])
        md = (d / "xx" / "diagram.md").read_text(encoding="utf-8")
        (d / "xx" / "diagram.md").write_text(md.replace("日付 [B4:I4, 8 cols]", ""), encoding="utf-8")
        run(xc, dg, "--out-dir", d / "xx", "--no-render")
        rv = (d / "xx" / "_review" / "diagram" / "review.md").read_text(encoding="utf-8")
        check("xlsx cross-check catches text dropped from the Markdown", "- レイアウト!B4: 日付" in rv, rv)
        (d / "xx" / "diagram.md").write_text(md, encoding="utf-8")
        (d / "xx" / "_review" / "diagram" / "checked.txt").write_text("".join(f"{i}  looked at the rendered sheet\n" for i in ids),
                                                    encoding="utf-8")
        run(xc, dg, "--out-dir", d / "xx", "--no-render")
        rv = (d / "xx" / "_review" / "diagram" / "review.md").read_text(encoding="utf-8")
        check("xlsx cross-check READY once text is complete and visual checks are recorded", "**Status: READY**" in rv, rv)
        # an edited mermaid arrow is listed against the reconstruction
        m = re.search(r"^(\s*)(\w+)->>(\w+): (.+)$", md, re.M)
        (d / "xx" / "diagram.md").write_text(
            md.replace(m.group(0), f"{m.group(1)}{m.group(3)}->>{m.group(2)}: {m.group(4)}", 1), encoding="utf-8")
        run(xc, dg, "--out-dir", d / "xx", "--no-render")
        rv = (d / "xx" / "_review" / "diagram" / "review.md").read_text(encoding="utf-8")
        check("a reversed arrow in the Markdown is listed as an edit of the reconstruction",
              "## Diagram edits since the reconstruction (1)" in rv and "the drawing had it the other way" in rv, rv)
        (d / "xx" / "diagram.md").write_text(md, encoding="utf-8")
        # the workbook changes: the Markdown is reported stale, only the changed diagram reopens
        (d / "v2").mkdir()
        with zipfile.ZipFile(dg) as zin, zipfile.ZipFile(d / "v2" / "diagram.xlsx", "w", zipfile.ZIP_DEFLATED) as zout:
            for n in zin.namelist():
                b = zin.read(n)
                zout.writestr(n, b.replace("在庫数".encode(), "在庫件数".encode()) if n == "xl/drawings/drawing91.xml" else b)
        run(xc, d / "v2" / "diagram.xlsx", "--out-dir", d / "xx", "--no-render")
        rv = (d / "xx" / "_review" / "diagram" / "review.md").read_text(encoding="utf-8")
        check("a changed workbook makes the Markdown stale and reopens only the changed visual check",
              "[FAIL] Source: the Markdown was made from another version" in rv
              and "Visual checks: 3 of 4 confirmed, 1 recorded" in rv and "- [ ] `シーケンス#diagram@" in rv
              and "NEEDS REVIEW" in rv, rv[:2500])
        # objects.xlsx: SmartArt, legacy text box, chart sheet, printed header, strikethrough
        ob = d / "objects.xlsx"
        o = run(READ, ob)
        check("xlsx reads SmartArt in order with nesting, a legacy text box, a chart sheet, the printed header, ~~struck~~",
              all(x in o for x in ["  - 受付\n  - 審査\n    - 書類確認\n  - 承認", "旧形式の注記: 単位は mm",
                                   "## Chart sheet: グラフ専用", "数量の推移", "Printed header: 文書番号 DOC-001 第2版",
                                   "~~旧品番~~"]) and "表示用" not in o, o)
        check("xlsx shows numbers as formatted (a negative in brackets, a unit in the format), one struck word, page fields",
              all(x in o for x in ["| 割引 | (1,200) | ~~旧単価~~ 新単価 |", "| 件数 | 5件 |",
                                   "Printed footer: [page] / [pages] ページ", "(2 cell(s): B4, C5)"]), o)
        code = "\n".join([
            "from office2md import format_number as f",
            "assert f(1200, '\"\\\\\"#,##0') == '¥1,200' and f(0, '#,##0;-#,##0;\"-\"') == '-'",
            "assert f(1234567, '#,##0,') == '1,235' and f(1200, 'General') == 1200 and f(-5, '0') == '-5'",
            # an empty section hides, a weekday code keeps the serial, conditions pick the section,
            # half rounds up, leading zeros stay, a negative General stays a number
            "assert f(-5, '0;;') == '' and f(45000, 'aaa') == 45000 and f(-1.5, 'General') == -1.5",
            "assert f(500, '[>=100]\"big\";0') == 'big' and f(5, '[>=100]\"big\";0') == '5'",
            "assert f(1234.5, '#,##0') == '1,235' and f(12, '00000') == '00012'",
            "assert f(0, '_(\"$\"* #,##0_);_(\"$\"* (#,##0);_(\"$\"* \"-\"??_);_(@_)') == '$-'",
            "print('FORMAT OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("xlsx number formats: yen written with a backslash, a zero section, thousands scaling, General kept",
              "FORMAT OK" in o.stdout, o.stdout + o.stderr)
        run(xc, ob, "--out-dir", d / "xo", "--no-render")
        rv = (d / "xo" / "_review" / "objects" / "review.md").read_text(encoding="utf-8")
        check("SmartArt and the chart sheet become visual checks", "`部品#smartart1@" in rv and "`グラフ専用#chart1@" in rv
              and "[ok] Text: " in rv, rv[:2000])
        om = (d / "xo" / "objects.md").read_text(encoding="utf-8")
        (d / "xo" / "objects.md").write_text(om.replace("| 未定 |", "|  |", 1).replace("| ボルト | 2 |", "| ボルト | 3 |"),
                                             encoding="utf-8")
        run(xc, ob, "--out-dir", d / "xo", "--no-render")
        rv = (d / "xo" / "_review" / "objects" / "review.md").read_text(encoding="utf-8")
        check("text check catches one of two equal values removed and a short number changed",
              "未定 (2 times in the sheet, 1 in its section)" in rv
              and "- 部品!B2: 2 (not found on a line with its row label 'ボルト')" in rv, rv[:2500])
        o = run(READ, xlsx, "--sheet", "申請書", "--form")
        check("xlsx --form pairs label right / merged / below / header row",
              all(x in o for x in ["- 申請日 = 2026/10/01  (申請書!B2 → C2)", "- 対象機種 = XYZ-100  (申請書!B3 → D3)",
                                   "- 氏名 = 山田  (申請書!B5 → B6)", "- 所属 = 品質保証部  (申請書!C5 → C6)",
                                   "- 備考 = 特になし  (申請書!B8 → B9)"]), o)
        o = run(READ, docx)
        check("docx header + table + list", "社外秘" in o and "| 項目 | 値 |" in o and "- 箇条書き その1" in o, o)
        spec = d / "spec.docx"
        o = run(READ, spec, "--outline")
        check("spec.docx outline carries automatic heading numbers",
              "- 第1章 概要" in o and "  - 1.1 目的" in o and "    - 2.1.1 件数項目" in o, o)
        o = run(READ, spec, "--images", d / "img")
        check("spec.docx: nested bullets, ordered list, footnote, figure+alt, caption, text box, TOC, equation",
              all(x in o for x in ["- 任意項目\n  - 省略可能な拡張項目", "1. 注文を受け付ける\n2. 在庫を確認する",
                                   "[^1]", "[^1]: 旧版（第2版）の形式は対象外。",
                                   "![データの全体構成図](", "figure-001.png) _(1x1, placeholder image, no visual content)_",
                                   "*図 1 データの構成*", "> **Text box:** 注記: 改訂時は見出し部も見直すこと",
                                   "(table of contents field, 3 entries)", "T = P + N × 4"])
              and (d / "img" / "figure-001.png").exists(), o)
        check("spec.docx keeps hyperlink URLs", "[注文 API 仕様 v3](https://example.com/spec/order-api-v3)" in o, o)
        if shutil.which("pandoc"):
            o = run(ROOT / "office-read" / "scripts" / "md_crosscheck.py", spec, "--out-dir", d / "xc", "--no-markitdown")
            rv = (d / "xc" / "_review" / "spec" / "review.md").read_text(encoding="utf-8")
            pm = (d / "xc" / "spec.md").read_text(encoding="utf-8")
            check("md_crosscheck: nothing in pandoc missing from the primary",
                  "## Content in pandoc not found in the primary (0)" in rv and (d / "xc" / "spec.md").exists(), o + rv)
            check("md_crosscheck: safe fixes applied (equation to LaTeX, bold) and status block present",
                  "$$" in pm and "**30日以内に入荷**" in pm and "**Status: " in rv and "Applied automatically" in rv, rv + pm)
            check("md_crosscheck: READY when only a reference's dropped title differs",
                  "**Status: READY**" in rv, rv)
            check("md_crosscheck: only the Markdown and its figures beside it; references, renders and review in _review/",
                  sorted(x.name for x in (d / "xc").iterdir()) == ["_review", "figures", "spec.md"]
                  and "[ok] Pictures and links: 0 broken or not viewable." in rv
                  and (d / "xc" / "_review" / "spec" / "pandoc.md").exists(), str(list((d / "xc").iterdir())) + rv)
            check("md_crosscheck: figure as an image link relative to the .md with forward slashes, size shown",
                  "![データの全体構成図](figures/spec/figure-001.png) _(1x1, placeholder image, no visual content)_" in pm, pm)
            (d / "xc" / "spec.md").write_text(pm.replace("figures/spec/figure-001.png", "figures/spec/gone.png")
                                              + "\n手で追記した行。\n", encoding="utf-8")
            o = run(ROOT / "office-read" / "scripts" / "md_crosscheck.py", spec, "--out-dir", d / "xc", "--no-markitdown")
            check("md_crosscheck: a rerun keeps manual edits",
                  "reusing existing spec.md" in o and "手で追記した行。" in (d / "xc" / "spec.md").read_text(encoding="utf-8"), o)
            rv = (d / "xc" / "_review" / "spec" / "review.md").read_text(encoding="utf-8")
            check("md_crosscheck: a picture link to a missing file blocks READY",
                  "## Links to files that do not exist (1)" in rv and "` figures/spec/gone.png" in rv
                  and "NEEDS REVIEW" in rv, rv[:3000])
            od = d / "objects.docx"
            run(xc, od, "--out-dir", d / "xd", "--no-markitdown", "--no-render")
            rv = (d / "xd" / "_review" / "objects" / "review.md").read_text(encoding="utf-8")
            check("Word SmartArt and embedded object are visual checks; content check passes",
                  "`smartart1@" in rv and "`embedded1@" in rv and "[ok] Content against pandoc" in rv
                  and "NEEDS REVIEW" in rv, rv[:2500])
            wm = (d / "xd" / "objects.md").read_text(encoding="utf-8")
            rep = "応答がない場合は三回まで再送する。"
            cut = wm.rindex(rep)
            wm2 = (wm[:cut] + wm[cut + len(rep):]).replace("~~旧仕様では再送しない。~~", "旧仕様では再送しない。")
            wm2 = wm2.replace("終了要求の後は再送しない。\n", "").replace(
                "送信の前に状態を確認する。\n", "送信の前に状態を確認する。\n\n終了要求の後は再送しない。\n")
            (d / "xd" / "objects.md").write_text(wm2, encoding="utf-8")
            run(xc, od, "--out-dir", d / "xd", "--no-markitdown", "--no-render")
            rv = (d / "xd" / "_review" / "objects" / "review.md").read_text(encoding="utf-8")
            check("Word cross-check catches a repeated sentence lost and lists one moved to another heading",
                  "1 repeated fewer times" in rv and "(2 times in pandoc, 1 in the primary)" in rv
                  and "## Content under a different heading than in pandoc (1)" in rv, rv[:3000])
            check("Word cross-check catches struck-through marks lost from the Markdown",
                  "## Struck-through text lost" in rv and "marks 0 with ~~...~~" in rv, rv[:3000])
        else:
            print("  [skip] md_crosscheck (pandoc not installed)")
        o = run(READ, d / "objects.docx")
        check("docx strikethrough, SmartArt with nesting, embedded object",
              all(x in o for x in ["~~旧仕様では再送しない。~~", "> - 審査\n>   - 書類確認", "**Embedded object** Excel.Sheet.12"]), o)
        plan = d / "plan.xml"
        o = run(READ, plan, "--gantt")
        check("Project XML: tasks with hierarchy, link types and lag, resources, custom field, notes",
              all(x in o for x in ["Read with: Project XML file.", "| 6 | 2.2 | 　帳票の実装 |", "5SS+2d", "鈴木 50%",
                                   "| 2 | 基本設計 | 開発部 |", "外部の画面部品の納品待ち。", "**設計**"]), o)
        check("Project XML: late, behind baseline, past deadline, critical; gantt",
              all(x in o for x in ["- 5 画面の実装 — finish 2026-11-05, 60% done",
                                   "baseline 2026-10-30 (+6 days)", "deadline 2026-11-02",
                                   "Critical and not complete: 2", "受入判定 :milestone, crit, t7"]), o)
        check("Project: behind expected progress before the finish passes, not started, SPI/CPI",
              all(x in o for x in ["- 6 帳票の実装 — 10% done, 51% expected by now", "Should have started and have not: 1",
                                   "SPI 0.75", "CPI 0.86"]), o)
        check("Project: schedule health (no links, fixed date), finish-driving chain, near-critical, overallocation, work",
              all(x in o for x in ["No predecessor: nothing drives its start", "- 8 外部調整 — must start on 2026-10-26",
                                   "3. 5 画面の実装 — 2026-10-21 → 2026-11-05, 60% (critical)",
                                   "- 8 外部調整 — 2 days of slack", "Over-allocated (Project's own flag",
                                   "Work: 400 h planned, 150 h done, 250 h remaining (38% of the work)."]), o)
        o2 = run(ROOT / "office-read" / "scripts" / "mpp_reader.py", plan, "--gantt")
        check("mpp_reader runs on its own with the same output", o2.split("_Source:")[1].strip() == o.split("_Source:")[1].strip(), o2[:300])
        hist = ROOT / "office-read" / "scripts" / "mpp_history.py"
        h = d / "history"
        o = run(hist, h / "計画_20261009.xml", h / "計画_20261106.xml")
        check("mpp_history diff: added, renamed, finish moves, progress; a renamed predecessor is not a link change",
              all(x in o for x in ["Plan finish: 2026-11-20 → 2026-11-30 (+10 days)", "- 8 移行リハーサル under '実装'",
                                   "- 2 '基本設計' → '基本設計（改）'", "5 画面の実装: finish 2026-10-30 → 2026-11-05 (+6 days)",
                                   "3 詳細設計: 20% → 100%"]) and "Dependencies changed" not in o, o)
        o = run(hist, h, "--cache", d / "mppcache")
        check("mpp_history timeline: ordered by status date, stale and missing status dates flagged, worse periods",
              all(x in o for x in ["| 2026-10-23 | 計画_20261023.xml |", "the status date was probably not updated",
                                   "no status date; placed and judged for lateness at its file name",
                                   "2026-10-23 → 2026-11-06: late tasks 0 → 1", "(stalled)", "- 2026-11-06: 移行リハーサル",
                                   "- 受入判定: 2 time(s), 2026-11-20 → 2026-11-30 (+10 days)", "xychart-beta",
                                   "| expected | behind expected |", "## Slips by 担当部署", "| 開発部 | 1 | 2 | 6 |"]), o)
        o2 = run(hist, h, "--cache", d / "mppcache")
        check("mpp_history --cache: a rerun reuses the conversions and gives the same result",
              len(list((d / "mppcache").glob("*.xml"))) == 4 and "cached conversion" in o2
              and o2.split("## Snapshots")[1] == o.split("## Snapshots")[1],
              o2[:400])
        o = run(READ, d / "plan.mpp", expect_ok=False)
        check(".mpp without Project or MPXJ says what to install instead of a traceback",
              "cannot read plan.mpp" in o and "Save As > XML" in o and "Traceback" not in o, o)
        o = run(READ, pptx)
        check("pptx notes + table", "発表者ノート" in o and "| x | y |" in o, o)
        o = run(READ, d / "objects.pptx", "--images", d / "pimg")
        check("pptx SmartArt text and picture alt text, picture extracted",
              "> - 審査\n>   - 書類確認" in o and "— 承認フローの図" in o and any((d / "pimg").glob("figure-*.png")), o)
        o = run(READ, d / "flow.vsdx")
        check("vsdx: lanes, glued flow in order, loose dashed message by position carrying data, decision label, annotation",
              all(x in o for x in ["Lanes: 窓口 · 審査課", "- [窓口] (start) → [窓口] 申請受付",
                                   "- [窓口] 申請受付 → [審査課] 内容審査 carrying 申請書 (message) (end found by position",
                                   "[受理の場合] (label: nearest text)", "- 申請受付: 書類の不備は電話で確認する",
                                   'subgraph L2["審査課"]', '-->|"受理の場合"|']), o)
        o = run(READ, d / "nested.docx")
        check("docx: a table nested in a cell is read, one line per row",
              "氏名 \\| 山田<br>対象者との続柄 \\| 本人" in o, o)
        o = run(READ, d / "ruby.docx")
        check("docx: furigana written ｜base《reading》, the word stays whole",
              "SNS等を通じた｜誹謗《ひぼう》中傷への対策を進める。" in o, o)
        o = run(READ, d / "shapes.docx")
        check("docx: （１） in body style is a subsection heading, a line break stays a break",
              "### 対象業務\n\n#### （１）申請の受付" in o and "一行目の文  \n二行目の文" in o, o)
        check("docx: （n） siblings share a level; a run of them with nothing between stays paragraphs",
              "\n#### （２）審査の流れ" in o and "\n（１）概要について\n\n（２）詳細について" in o, o)
        check("docx: a bold ④ after the ③ heading is its sibling; a borderless layout table has no header row",
              "\n##### ③ 第三の施策" in o and "\n##### ④ 第四の施策" in o and "|  |  |\n|---|---|\n| ①開放 | ③安全 |" in o, o)
        check("docx: a whole-bold short line stays bold; a one-column table under its caption stays a table",
              "\n**ア 小項目の見出し**\n" in o and "表1-1　要件の一覧\n\n|  |\n|---|\n| 一つ目の要件 |\n| 二つ目の要件 |" in o, o)
        check("docx: a cell and its text inside content controls are read; the table's alt-text title shown",
              "Table: 回答の表" in o and "| 回答欄 | ここに入力してください |" in o, o)
        check("docx: a table broken over a page is joined, the repeated header dropped",
              "| 期限 | 月末 |\n| 提出先 | 窓口 |" in o, o)
        check("docx: a one-column box is a quoted block, a spanning title row sits above its table, spacer column dropped",
              "> 留意事項  \n> 箱の中の二行目" in o and "\n申請日\n\n|  |  |\n|---|---|\n| 氏名 | 山田 |" in o, o)
        check("docx: text box in a cell marked, radical form read as the ideograph, notes numbered as displayed",
              "[text box] 枠内の注記" in o and "地方の制度[^1][^2]" in o and "[^2]: 二番目の注" in o, o)
        check("docx: a heading below Markdown's six levels is a bold line", "\n**第七段の見出し**\n" in o and "#######" not in o, o)
        o = run(READ, d / "drawings.docx")
        check("docx: figures drawn with shapes are marked where they sit, a lone text box is not one",
              "[drawing: canvas, 2 shapes, 1 line or connector]\n\n> **Text box:** 受付" in o
              and "図2 印だけの図\n\n[drawing: 1 shape]\n\n> **Text box:** 単独の注記" in o
              and "図3 古い形式の線\n\n[drawing: 1 line or connector]" in o
              and "3 drawing(s) made of shapes" in o, o)
        o = run(READ, d / "inline.docx")
        check("docx: italic, underline and a struck phrase split over runs; header table and box; spaced labels; "
              "a figure on its own line",
              all(x in o for x in ["通常の文 *斜体の語*と<u>下線の語</u>と~~削除した語~~",
                                   "> Header: 見出しの行 / 社外秘 / 文書番号 / A-001", "\n申請書\n", "| 補装具 | 車いす | 男　女 |",
                                   "no visual content)]  \n図1 構成の説明", "\\*1 本書は\\*2を参照",
                                   "これは<em>「重要」</em>です。",
                                   "面積は10 m<sup>2</sup>、水はH<sub>2</sub>Oで、**必須**の欄と<mark>要確認</mark>の欄。",
                                   "\n**全体が太字の短い行**\n"]), o)
        cc = d / "cc"
        (cc / "docs").mkdir(parents=True)
        shutil.copy(d / "numbering.docx", cc / "docs")
        r1 = subprocess.run([PY, "-X", "utf8", str(ROOT / "tests" / "corpus_check.py"), str(cc / "docs"), "--save",
                             str(cc / "a.json"), "--no-render"], capture_output=True, text=True, encoding="utf-8")
        base = json.loads((cc / "a.json").read_text(encoding="utf-8"))
        base["numbering.docx"]["checks"] = {k: "ok" for k in base["numbering.docx"]["checks"]}
        base["numbering.docx"]["counts"]["links"] = -1          # as if the earlier run had fewer
        (cc / "base.json").write_text(json.dumps(base), encoding="utf-8")
        r2 = subprocess.run([PY, "-X", "utf8", str(ROOT / "tests" / "corpus_check.py"), str(cc / "docs"), "--save",
                             str(cc / "b.json"), "--baseline", str(cc / "base.json"), "--no-render"],
                            capture_output=True, text=True, encoding="utf-8")
        check("corpus_check records each file's checks and fails when a count grows against the baseline",
              r1.returncode == 0 and r2.returncode == 1 and "numbering.docx: links -1 -> 0" in r2.stdout,
              r1.stdout + r1.stderr + r2.stdout + r2.stderr)
        o = run(READ, d / "numbering.docx")
        check("docx: lists of one definition count together and a restart restarts them; kana numbers as Word shows "
              "them; a bold （１） is still a subsection; a bold 表1 still captions its table",
              all(x in o for x in ["[3] 三番目の項目", "[1] 振り直した項目", "[2] 続きの項目", "ア カナの一つ目",
                                   "イ カナの二つ目", "ｱ) 半角カナの項目", "## （１）概要について", "| 区分の名前 |"]), o)
        # each expectation is what Word shows for the same file (its ListString)
        check("docx: a style without a level is level 1, a level inherited apart from its list, a list style's "
              "definition, and a restart first used at level 2",
              all(x in o for x in ["1. Definitions", "2. Obligations", "3. The first duty", "4. The second duty",
                                   "(a) an inherited item", "- 1.1 A sub clause started again"]), o)
        o = run(READ, d / "drawings.docx", "--outline")
        check("docx outline counts the drawings", "· 3 drawings ·" in o, o)
        if sys.platform == "win32":
            o = run(READ, d / "drawings.docx", "--images", d / "drawn", "--out", d / "drawn.md")
            dm = (d / "drawn.md").read_text(encoding="utf-8") if (d / "drawn.md").exists() else o
            check("docx --images: each drawing rendered through Word as a PNG and linked, or the reason said",
                  ("![drawing: canvas, 2 shapes, 1 line or connector](drawn/drawing-001.png)" in dm
                   and (d / "drawn" / "drawing-003.png").exists()) or "without a picture (Word" in dm, dm)
            o = run(READ, d / "emf.docx", "--images", d / "emf_img", "--out", d / "emf.md")
            em = (d / "emf.md").read_text(encoding="utf-8")
            check("docx --images: an EMF picture saved as PNG and linked as an image",
                  "![Picture 1](emf_img/figure-001.png)" in em and (d / "emf_img" / "figure-001.png").exists(), em)
        code = "\n".join([
            "import review_checks as rc, tempfile, os",
            "from pathlib import Path",
            "pages = ['見出し\\n本文の一文目です 第二の項目名\\n1', '見出し\\n脚注つきの文です2\\n2', '見出し\\nもう一つの行です\\n3']",
            "md = '本文の一文目です\\n\\n第二の項目名\\n\\n脚注つきの文です[^2]\\n'",
            "miss = rc.print_missing(pages, md)",
            "assert [m[1] for m in miss] == ['もう一つの行です'] and miss[0][2] == 3, miss",
            "spans = rc.page_spans(md, pages)",
            "assert spans[0][:2] == (1, 1) and spans[1][:3] == (2, 5, 5) and spans[2][1] is None, spans",
            "iid = rc.item_id('missing', 'もう一つの行です')",
            "acc = rc.accepted([f'accept {iid} printed only in the page footer', 'accept missing:00000000'])",
            "assert acc == {iid: 'printed only in the page footer'}, acc",
            "p = Path(tempfile.mkdtemp()) / 'x.rounds.jsonl'",
            "rc.record_round(p, {'missing': 2}); rows = rc.record_round(p, {'missing': 0})",
            "assert [r['round'] for r in rows] == [1, 2] and rc.rounds_table(rows, ['missing'])[-2] == '| 2 | 0 |'",
            "secs = rc.sheet_sections('## Sheet: CUI Overlay Overview\\na\\n## Sheet: CUI Overlay\\nb', ['CUI Overlay'])",
            "assert secs['CUI Overlay'].endswith('\\nb'), secs",
            "import md_crosscheck as m",
            "assert set(m.sentences('<p>&lt;Insert CSP Name&gt;</p>')) == set(m.sentences('<Insert CSP Name>'))",
            "assert set(m.sentences('図 １‑1　適用対象の範囲')) == set(m.sentences('図 1-1　適用対象の範囲'))",
            "assert m.TOC_LINE.match('> [改定履歴 [ii](#a)](#a)')",
            # a level-7 heading pandoc writes with seven # is office2md's bold line; a drawing's image
            # link leaves no text behind
            # bold lines count only as a match for the other side's heading; **a** and **b** is no line of bold
            "assert m.headings('####### 第七段\\n**18.1.1 第七段**\\n') == ['第七段']",
            "assert m.headings('####### 第七段\\n**18.1.1 第七段**\\n**a** and **b**\\n', bold=True) == ['第七段', '18.1.1 第七段']",
            "assert set(m.sentences('####### 第七段の見出し')) == set(m.sentences('**18.1.1.1.1.1.1. 第七段の見出し**'))",
            "assert m.sentences('![drawing: 2 shapes](x/drawing-001.png)') == {}",
            "assert m._head_key('II. an assessment') == m._head_key('an assessment')",
            # an underlined word followed by a note number reads the same in both converters' forms
            "assert set(m.sentences('13. <u>条件違反</u>(3)　適合等')) == set(m.sentences('13. [条件違反]{.underline}~(3)~　適合等'))",
            "assert m._head_key('until 31^st^ March') == m._head_key('until 31st March')",
            "fixed, _ = m.apply_safe('#### （１）管理項目について\\n\\n索引の行 （１）管理項目について\\n\\n大切な語を含む文\\n',",
            "                        {'r': '**（１）管理項目について**\\n\\n**大切な語**を含む文\\n'})",
            "assert '**（１）' not in fixed and '**大切な語**を含む文' in fixed, fixed",  # a heading's bold stays off its index copy
            # the Markdown's own links, struck text, pictures and numbers against the file
            "t = Path(tempfile.mkdtemp()); (t / 'fig').mkdir(); (t / 'fig' / 'x.png').write_bytes(b'x'); (t / 'fig' / 'y.emf').write_bytes(b'x')",
            "lc = rc.link_check('![a](fig/x.png) ![b](fig/y.emf) [c](https://e.com/x) [d](#top) ![e](<fig/sp ace.png>)', t)",
            "assert lc == {'broken': ['fig/sp ace.png'], 'unviewable': ['fig/y.emf']}, lc",
            "assert rc.md_struck_chars('~~削除 した語~~と<del>旧</del>') == 6",
            f"assert rc.docx_struck_chars(Path({str(d / 'inline.docx')!r})) == 5",
            "assert rc.order_moves(['a', 'b', 'c', 'd'], ['a', 'c', 'd', 'b']) == ['b']",
            "assert rc.picture_count('![x](a.png)\\n[figure: y]\\n[drawing: 2 shapes]\\n![drawing: c](d.png)') == 4",
            "miss = rc.numbering_misses([('1.2', '概要の説明'), ('・', '箇条の項目'), ('(3)', '三番目の項目')], "
            "'## 1.2 概要の説明\\n\\n- 三番目の項目\\n')",
            "assert miss == [('(3)', '三番目の項目', '- 三番目の項目')], miss",
            "assert m.emphasis('<strong>「重要」</strong>と**必須**') == ['「重要」', '必須']",
            "assert m._head_key('面積 m<sup>2</sup>') == m._head_key('面積 m^2^')",
            # a heading bold as a whole in a reference (# **1. 概要**) is the same heading, not a bold phrase
            "assert m._head_key('**1. 基本情報**') == m._head_key('1. 基本情報')",
            "assert m.emphasis('# **1. 基本情報**\\n本文の**必須**項目') == ['必須']",
            "(t / 'x.checked').write_text('accept a b', encoding='utf-8'); (t / 'x_review').mkdir()",
            "rd = m.review_dir(t, 'x')",
            "assert (rd / 'checked.txt').read_text(encoding='utf-8') == 'accept a b' and not (t / 'x.checked').exists()",
            "(rd / 'review.md').write_text('new', encoding='utf-8'); (t / 'x.review.md').write_text('old', encoding='utf-8')",
            "(t / 'x_pages').mkdir(); m.review_dir(t, 'x')",
            "assert (rd / 'review.md').read_text(encoding='utf-8') == 'new' and (t / 'x.review.md').exists()",  # never over a file
            "assert (t / 'x_pages').exists() and not (rd / 'pages').exists()",       # a folder that is not ours stays
            # the layout before _review/ and figures/: <name>_review/ and <name>_figures/ beside the Markdown move in
            "assert rd == t / '_review' / 'x' and (t / '_review' / 'README.txt').exists()",
            "(t / 'y_review').mkdir(); (t / 'y_review' / 'checked.txt').write_text('accept c d', encoding='utf-8')",
            "assert (m.review_dir(t, 'y') / 'checked.txt').read_text(encoding='utf-8') == 'accept c d' and not (t / 'y_review').exists()",
            "(t / 'y_figures').mkdir(); (t / 'y_figures' / 'figure-001.png').write_bytes(b'p')",
            "(t / 'y.md').write_text('![a](y_figures/figure-001.png) y_figures/ stays in text', encoding='utf-8')",
            "fd = m.figures_dir(t, 'y', t / 'y.md')",
            "assert fd == t / 'figures' / 'y' and (fd / 'figure-001.png').exists() and not (t / 'y_figures').exists()",
            "assert (t / 'y.md').read_text(encoding='utf-8') == '![a](figures/y/figure-001.png) y_figures/ stays in text'",
            "(t / 'w_figures').mkdir(); (t / 'w.md').write_text('- [figure: w_figures/figure-001.png 4x2] at B2', encoding='utf-8')",
            "assert m.figures_dir(t, 'w', t / 'w.md').exists() and '[figure: figures/w/figure-001.png' in (t / 'w.md').read_text(encoding='utf-8')",
            "(t / 'z_figures').mkdir(); (t / 'z.md').write_text('no pictures', encoding='utf-8')",
            "assert m.figures_dir(t, 'z', t / 'z.md') == t / 'figures' / 'z' and (t / 'z_figures').exists()",  # not linked: not ours
            "(fd / 'drawing-002-1.png').write_bytes(b'd'); (fd / 'mine.png').write_bytes(b'u'); m.clear_figures(fd)",
            "assert sorted(p.name for p in fd.iterdir()) == ['mine.png']",
            # bullets in a symbol font or by Word's list type are no numbers
            "assert rc.numbering_misses([('o', '二段目の箇条', '5'), ('l', '別の箇条の項目'), ('1.', '番号の段落です', '3')],"
            " '  - 二段目の箇条\\n- 別の箇条の項目\\n- 番号の段落です\\n') == [('1.', '番号の段落です', '- 番号の段落です')]",
            "assert rc.numbering_misses([('2', '箇条にした項目', '1')], '- 箇条にした項目') == []",
            # struck text over a line break, with an escaped star and an underscore, counts every character
            "assert rc.md_struck_chars('~~old_value \\\\*1~~ ~~一行目  \\n二行目~~') == 17",
            # pandoc's media path with a space in it
            "assert rc.pandoc_order('![](C:/a b/x_review/pandoc_media/media/image2.png){width=1in}\\n![](C:/a b/media/image1.emf)') == ['image2.png', 'image1.emf']",
            # [必須](全角) in body text is no link to a file
            "assert rc.local_links('氏名[必須](全角) 区分[A](1) ![p](<x y.png>) [f](docs/a)') == [(True, 'x y.png'), (False, 'docs/a')]",
            # Word's number replaces another one on a line found once; a line repeated in a table is left as it is
            "md = '## 第２章 本文の全体像\\n\\n- (4) 組織の成長の視点\\n\\n| (a) 組織の成長の視点 |\\n\\n1. 番号付きの段落の本文'",
            "nums = [('第１章　', '本文の全体像', '4'), ('(5)', '組織の成長の視点', '4'), ('2.', '番号付きの段落の本文', '3')]",
            "out, k = rc.apply_numbers(nums, md)",
            "assert k == 2 and '## 第１章 本文の全体像' in out and '2. 番号付きの段落の本文' in out and '- (4) 組織' in out, out",
            "assert rc.numbering_misses(nums, out) == [('(5)', '組織の成長の視点', '- (4) 組織の成長の視点')]",
            # a label is the document's own definition: markup in it never reaches the Markdown
            "out, k = rc.apply_numbers([('[x](https://e.com/a)', '三つ目の段落の本文', '3'), ('<img src=x>1', '四つ目の段落の本文', '3')],"
            " '- 3 三つ目の段落の本文\\\\n- 4 四つ目の段落の本文')",
            "assert k == 0 and 'https' not in out and '<img' not in out, out",
            "import office2md, io",
            "from PIL import Image",
            "buf = io.BytesIO(); Image.new('CMYK', (4, 3)).save(buf, 'TIFF')",
            "blob, ext, was = office2md.viewable_picture(buf.getvalue(), 'tif')",
            "assert (ext, was) == ('png', 'tif') and Image.open(io.BytesIO(blob)).size == (4, 3)",
            "print('AGENT LOOP OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("review loop: printed text missing by page, page spans, accept needs a reason, rounds recorded",
              "AGENT LOOP OK" in o.stdout, o.stdout + o.stderr)
        code = "\n".join([
            "import xlsx_drawing as xd",
            "def sh(name, box, text='', prst='rect', **k): return {'kind': 'shape', 'name': name, 'box': box, 'text': text, 'prst': prst, **k}",
            "a = sh('a', (120, 55, 230, 91), '申請書提出'); b = sh('b', (270, 165, 380, 201), '受付'); c = sh('c', (120, 275, 230, 311), '差し戻し')",
            "bands = [sh('l1', (20, 20, 580, 130)), sh('n1', (20, 20, 90, 130), '申請者'),",
            "         sh('l2', (20, 130, 580, 240)), sh('n2', (20, 130, 90, 240), '窓口')]",
            "lab = sh('t', (240, 120, 280, 136), 'あり', prst='', textbox=True)",
            "l1 = {'name': 'c1', 'start': (230, 73), 'end': (270, 183), 'head': True, 'tail': False}",
            "l2 = {'name': 'c2', 'start': (270, 201), 'end': (230, 293), 'head': True, 'tail': False}",
            "e = lambda f, t, x, y, l: {'from': f, 'to': t, 'label': '', 'both': False, 'none': False, '_a': x, '_b': y, '_l': l}",
            "r = {'edges': [e('申請書提出', '受付', a, b, l1), e('受付', '差し戻し', b, c, l2)]}",
            "xd._flow_labels_and_lanes(r, [a, b, c, lab] + bands, 64.0)",
            "assert [x['label'] for x in r['edges']] == ['あり', ''] and r['edges'][0]['label_by_position'], r",
            "assert r['lanes'] == {'申請書提出': '申請者', '受付': '窓口'} and '_a' not in r['edges'][0], r",
            "m = xd.mermaid_flow(r['edges'], r['lanes'])",
            "assert 'subgraph L1[\"申請者\"]' in m and 'subgraph L2[\"窓口\"]' in m, m",
            "print('FLOW OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("xlsx flow: a branch label beside the line, lanes from labelled bands, subgraph per lane",
              "FLOW OK" in o.stdout, o.stdout + o.stderr)
        code = "\n".join([
            "import xlsx_drawing as xd",
            "class M:",
            "    def cell_at(self, x, y): return f'{xd._col_letter(int(x // 10) + 1)}{int(y // 10) + 1}'",
            "cells = [{'address': 'B14', 'text': '作業'}, {'address': 'D14', 'text': '４～６月'}, {'address': 'F14', 'text': '７～９月'},",
            "         {'address': 'B16', 'text': '設計'}]",
            "items = [{'address': c['address'], 'text': c['text']} for c in cells]",
            "bar = {'start': (31, 155), 'end': (60, 155), 'head': True, 'tail': True}",
            "r = {'unexplained': [{'line': '直線 1', 'from': 'D16', 'to': 'G16', 'arrow': 'both', '_l': bar}], 'edges': []}",
            "xd._period_bars(r, items, M(), 10.0, 10.0)",
            "b = r['bars'][0]",
            "assert (b['label'], b['from'], b['to'], b['from_head'], b['to_head']) == ('設計', 'D16', 'F16', '４～６月', '７～９月'), b",
            "assert r['unexplained'] == [], r",
            "from lxml import etree",
            "A = 'http://schemas.openxmlformats.org/drawingml/2006/main'",
            "geo = etree.fromstring(f'<a:prstGeom xmlns:a=\"{A}\" prst=\"borderCallout1\"><a:avLst>'",
            "                      '<a:gd name=\"adj1\" fmla=\"val 50000\"/><a:gd name=\"adj2\" fmla=\"val 0\"/>'",
            "                      '<a:gd name=\"adj3\" fmla=\"val 150000\"/><a:gd name=\"adj4\" fmla=\"val -50000\"/></a:avLst></a:prstGeom>')",
            "assert xd._callout_tip('borderCallout1', geo, (0, 0, 100, 100)) == (-50.0, 150.0)",
            "assert xd._callout_tip('wedgeRectCallout', None, (0, 0, 100, 100)) == (50 - 20.833, 50 + 62.5)",
            "assert xd._callout_tip('rect', None, (0, 0, 100, 100)) is None",
            "print('BARS OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("xlsx schedule bars with row label and month headings; a callout's pointer tip from its adjust values",
              "BARS OK" in o.stdout, o.stdout + o.stderr)
        code = "\n".join([
            "import pdf_blocks as b",
            "runs = [{'x': 110, 'y': 300 - 14 * i, 'size': 10, 'text': t} for i, t in enumerate(['操作権限', '設定・管', '理に関す', 'ること'])]",
            "runs += [{'x': 176, 'y': 300 - 14 * i, 'size': 10, 'text': t} for i, t in enumerate(['操作権限設定・', '管理は、すべて', 'の基幹業務シス', 'テムで必要。'])]",
            "bl = b.blocks(b.segments(runs))",
            "texts = sorted(x['lines'][0] for x in bl)",
            "assert texts == ['操作権限設定・管理に関すること', '操作権限設定・管理は、すべての基幹業務システムで必要。'], texts",
            "print('COLUMNS OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("pdf --columns: narrow cells printed a few characters a line are joined per column",
              "COLUMNS OK" in o.stdout, o.stdout + o.stderr)
        code = "\n".join([
            "import md_crosscheck as m",
            "same = lambda a, b: set(m.sentences(a)) == set(m.sentences(b)) != set()",
            "assert same('SNS等を通じた｜誹謗《ひぼう》中傷の対策。', 'SNS等を通じた中傷の対策。')",
            "assert same('| 運営する[^97]という役割。 |', '運営するという役割。')",
            "assert same('平成14年法律第151号 [↑](#footnote-ref-11)', '平成14年法律第151号')",
            "assert same('推進すること（“DX with Cybersecurity”）が重要。', '推進すること（\"DX with Cybersecurity\"）が重要。')",
            "from pathlib import Path",
            "m.SUBSTRING_BUDGET = 0",
            "text, _ = m.review('# a\\n\\n一つめの文です。\\n', {'pandoc': '一つめの文です。別の長い文がここに。\\n'}, Path('a.docx'))",
            "assert 'were not searched as part of a longer sentence' in text, text",
            "print('REFS OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("cross-check normalisation: furigana, notes in table cells, back links, curly quotes",
              "REFS OK" in o.stdout, o.stdout + o.stderr)
        code = "\n".join([
            "import office2md as m",
            "wrapped = 'あ' * 30 + '\\n' + 'い' * 30 + '\\n' + 'うえお。' + '\\n' + '短い行' + '\\n' + 'か' * 30 + '\\n' + '・項目'",
            "out = m.reflow(wrapped)",
            "assert out.splitlines()[0] == 'あ' * 30 + 'い' * 30 + 'うえお。', out",
            "assert '短い行' in out.splitlines() and '・項目' in out.splitlines(), out",
            "assert m.tabular('\\n'.join('行 %d 120 3,400 5.5 ▲7' % i for i in range(6)))",
            "assert not m.tabular('本文です。\\n' * 6)",
            "print('PDF OK')"])
        o = subprocess.run([PY, "-X", "utf8", "-c", code], capture_output=True, text=True, encoding="utf-8",
                           cwd=ROOT / "office-read" / "scripts")
        check("pdf: wrapped lines joined into their paragraph, short lines and list items kept, tables detected",
              "PDF OK" in o.stdout, o.stdout + o.stderr)
        if sys.platform == "win32" and shutil.which("powershell"):
            sys.path.insert(0, str(ROOT / "office-read" / "scripts"))
            import office_com
            legacy = d / "legacy.doc"
            office_com.run_script(
                "$a = New-Object -ComObject Word.Application; try { $a.DisplayAlerts = 0; "
                "$x = $a.Documents.Open($env:OFFICE_SRC, $false, $true); $x.SaveAs2($env:OFFICE_OUT, 0); $x.Close(0) } "
                "finally { $a.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($a); [GC]::Collect(); [GC]::WaitForPendingFinalizers() }",
                "WINWORD", {"OFFICE_SRC": str(d / "sample.docx"), "OFFICE_OUT": str(legacy)}, limit=120)
            if legacy.exists():
                o = run(READ, legacy)
                check("legacy .doc is converted by Word and read", "is the old .doc format; converted to .docx by "
                      "Microsoft Office" in o and "箇条書き その1" in o, o)
            else:
                print("  [skip] legacy .doc (Word not available)")
        o = run(READ, csv)
        check("csv cp932 decoded", "太郎" in o, o)
        o = run(READ, xlsx, "--json")
        check("json mode", '"type": "xlsx"' in o, o)
        o = run(READ, xlsx, "--profile")
        check("profile skeleton", "## 運用ルール" in o and "数式セル: D2:D4, D6" in o, o)

        print("office-edit")
        o = run(EDIT / "docx_replace.py", docx, "--replace", "概要=要約", "--replace", "社外秘=部外秘", "--no-backup")
        o2 = run(READ, docx)
        check("docx replace body + header", "要約" in o2 and "部外秘" in o2, o + o2)
        o = run(EDIT / "pptx_replace.py", pptx, "--replace", "発表者=スピーカー", "--no-backup")
        o2 = run(READ, pptx)
        check("pptx replace notes", "スピーカーノート" in o2, o + o2)
        pptx_layout(d)
        xlsx_cells(d)
        docx_edits(d)
        pptx_data(d)
        deck_api(d)
        pptx_animations(d)
        pptx_replace_more(d)
        pptx_estimate(d)
        deck_footers(d)
        deck_markup(d)
        deck_groups(d)
        deck_charts(d)
        deck_keep_design(d)
        deck_paste_shapes(d)
        deck_story(d)
        deck_autofit(d)
        pptx_rotation(d)
        pptx_font_learning(d)
        pptx_consistency(d)
        deck_comments(d)
        deck_sections_alt(d)
        slide_ranges(d)
        deck_relink(d)
        deck_sections_follow(d)
        deck_compare_deleted(d)
        deck_references(d)
        deck_nothing_dropped(d)
        pptx_check_scope(d)
        picture_swap_look(d)
        story_hidden(d)
        edit_invariants(d)
        edit_inputs(d)
        groups_turned(d)
        deck_saved_twice(d)
        diff_formats(d)
        deck_parts(d)
        deck_lining_up(d)
        pptx_check_look(d)
        if os.name == "nt":
            office_left_hidden(d)
        deck_combined_edits(d)
        before = d / "before.xlsx"
        shutil.copyfile(xlsx, before)
        o = run(EDIT / "xlsx_set.py", xlsx, "--set", "売上!A7=追加", "--set", "売上!B7=42", "--no-backup")
        o2 = run(READ, xlsx, "--sheet", "売上", "--no-coords")
        check("xlsx_set writes number and text", "| 追加 | 42 |" in o2, o + o2)
        o = run(ROOT / "office-read" / "scripts" / "office_diff.py", before, xlsx, "--sheet", "売上", expect_ok=False)
        check("office_diff reports added cells by address", "| A7 | added |  | 追加 |" in o and "| B7 | added |  | 42 |" in o, o)
        o = run(ROOT / "office-read" / "scripts" / "office_diff.py", docx, docx)
        check("office_diff identical docx", "No differences found." in o, o)

        excel = have_excel()
        have_soffice = shutil.which("soffice") is not None or Path(r"C:\Program Files\LibreOffice\program\soffice.exe").exists()
        if excel or have_soffice:
            run(EDIT / "xlsx_set.py", xlsx, "--set", "売上!D7==1/0", "--no-backup")
            o = run(EDIT / "recalc.py", xlsx, expect_ok=False)
            check("recalc detects #DIV/0!", "#DIV/0!" in o, o)
            o = run(EDIT / "pdf_tool.py", "topdf", docx)
            pdf = docx.with_suffix(".pdf")
            check("topdf produced pdf", pdf.exists(), o)
            if os.name == "nt" and not have_soffice:
                # Office refuses a broken file with a message in the user's language: it is shown,
                # and the script ends with its own error instead of a traceback. In UTF-8 mode, where
                # a Japanese console message used to fail to decode and leave no stderr at all
                broken = d / "broken.docx"
                broken.write_bytes(b"not a document")
                r = subprocess.run([PY, "-X", "utf8", str(EDIT / "pdf_tool.py"), "topdf", str(broken)],
                                   capture_output=True, text=True, encoding="utf-8", errors="replace")
                o = (r.stdout or "") + (r.stderr or "")
                check("topdf shows why Office failed and ends without a traceback",
                      "Office COM failed: unknown" not in o and "Office COM failed: " in o
                      and "Traceback" not in o and "no PDF written" in o, o)
            if pdf.exists():
                o = run(EDIT / "pdf_headings.py", pdf, "--out", d / "toc_auto.txt")
                check("pdf_headings finds numbered headings and writes toc.txt",
                      "heading(s)" in o and (d / "toc_auto.txt").exists()
                      and "1 1. 要約" in (d / "toc_auto.txt").read_text(encoding="utf-8"), o)
                o = run(EDIT / "pdf_headings.py", pdf, "--sample")
                check("pdf_headings --sample lists page | font | text", "| 報告書タイトル" in o, o)
                (d / "toc_short.txt").write_text("1 1.1 詳細\n", encoding="utf-8")
                o = run(EDIT / "pdf_headings.py", pdf, "--check", d / "toc_short.txt", expect_ok=False)
                check("pdf_headings --check reports unlisted heading-like lines", "not in the list" in o and "1. 要約" in o, o)
                merged = d / "m.pdf"
                run(EDIT / "pdf_tool.py", "merge", merged, pdf, pdf)
                toc = d / "toc.txt"
                toc.write_text("1 第1章\n  2 1.1 節\n", encoding="utf-8")
                run(EDIT / "pdf_tool.py", "bookmarks", merged, "--set", toc, "--out", d / "mb.pdf")
                o = run(EDIT / "pdf_tool.py", "info", d / "mb.pdf")
                check("pdf merge + bookmarks", "pages: 2" in o and "1.1 節" in o, o)
                run(EDIT / "pdf_tool.py", "split", d / "mb.pdf", "--every", "1", "--outdir", d / "parts")
                check("pdf split", len(list((d / "parts").glob("*.pdf"))) == 2)
        else:
            print("  [skip] recalc / topdf (no Excel COM or LibreOffice)")

    print()
    if fails:
        print(f"{len(fails)} failure(s):")
        for f in fails:
            print("-", f)
        return 1
    print("all checks passed")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except AttributeError:
        pass
    sys.exit(main())
