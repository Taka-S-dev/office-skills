#!/usr/bin/env python3
"""Set cell values / formulas in an existing workbook without writing throwaway code.

Only the cells you name change. The script edits the sheet's XML inside the file and copies
every other part as it is, so shapes, text boxes, Excel-made charts, SmartArt, pivot tables,
slicers and macros stay. (Loading and saving with openpyxl drops most of those without a word.)
It keeps a backup and prints what changed.

Usage:
    xlsx_set.py book.xlsx --set "売上!D6==SUM(D2:D5)" --set "売上!A7=合計"
    xlsx_set.py book.xlsx --json edits.json          # {"売上!D6": "=SUM(D2:D5)", "Sheet2!B2": 42}
    xlsx_set.py book.xlsx --set "Sheet1!A1=hi" --out copy.xlsx   # leave original untouched
    xlsx_set.py book.xlsx --set ... --dry-run

Value parsing: "=..." is a formula; integers/floats become numbers; "true"/"false" become
booleans; an empty value clears the cell; anything else is text. Prefix with a single quote to
force text ("'0123").

An unstyled target cell takes the number format, font and borders of the cell above, since new
rows usually go under formatted ones (--no-copy-style to turn that off).

Formula results are not computed here. After a write every formula in the book has no cached
value until Excel opens the file (it is told to recalculate) or recalc.py runs; a script that
reads values in between sees empty cells rather than stale totals.

Refused, with the reason: a cell inside a merged range other than its top-left, a cell inside a
multi-cell array formula, a formula in a table's header row. Written with a note: a table header
(the table's column name follows), a cell just below a table (the table does not grow), a sheet
with protection on.
"""

from __future__ import annotations

import argparse
import json
import posixpath
import re
import shutil
import sys
import zipfile
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

from lxml import etree

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
# The file comes from someone else: entities are not expanded and nothing is fetched.
PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
CELL_RE = re.compile(r"\$?([A-Z]{1,3})\$?([1-9]\d*)")

# CT_Workbook children in schema order: calcPr must go after the ones before it, or Excel
# reports the file as damaged.
_BEFORE_CALCPR = ("fileVersion", "fileSharing", "workbookPr", "AlternateContent", "workbookProtection",
                  "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames")


def parse_value(raw):
    if isinstance(raw, (int, float, bool)) or raw is None:
        return raw
    s = str(raw)
    if s.startswith("'"):
        return s[1:]
    if s.startswith("="):
        return s
    if s == "":
        return None
    if s.lower() in ("true", "false"):
        return s.lower() == "true"
    if re.fullmatch(r"-?\d+", s):
        return int(s)
    if re.fullmatch(r"-?\d+\.\d*|-?\.\d+", s):
        return float(s)
    return s


def split_ref(ref: str) -> tuple[str | None, str]:
    if "!" in ref:
        sheet, cell = ref.rsplit("!", 1)
        return sheet.strip("'"), cell.strip().upper()
    return None, ref.strip().upper()


def col_num(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def parse_cell(ref: str) -> tuple[int, int]:
    m = CELL_RE.fullmatch(ref)
    if not m:
        raise ValueError(ref)
    return int(m.group(2)), col_num(m.group(1))


def parse_range(ref: str) -> tuple[int, int, int, int]:
    """(min_row, min_col, max_row, max_col) of "A1:C3" or "B2"."""
    a, _, b = ref.partition(":")
    r1, c1 = parse_cell(a)
    r2, c2 = parse_cell(b) if b else (r1, c1)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def in_range(rc: tuple[int, int], rng: tuple[int, int, int, int]) -> bool:
    return rng[0] <= rc[0] <= rng[2] and rng[1] <= rc[1] <= rng[3]


class Package:
    """The zip's parts, read once; changed parts are written back, the rest copied as they are."""

    def __init__(self, path: Path):
        self.path = path
        with zipfile.ZipFile(path) as z:
            self.infos = z.infolist()
            self.data = {i.filename: z.read(i.filename) for i in self.infos}
        self.trees: dict[str, etree._Element] = {}
        self.removed: set[str] = set()

    def xml(self, name: str) -> etree._Element:
        if name not in self.trees:
            self.trees[name] = etree.fromstring(self.data[name], PARSER)
        return self.trees[name]

    def rels(self, part: str) -> dict[str, tuple[str, str]]:
        """rId -> (type, absolute target) for a part."""
        d, base = posixpath.split(part)
        name = posixpath.join(d, "_rels", base + ".rels")
        if name not in self.data:
            return {}
        out = {}
        for r in self.xml(name):
            target = r.get("Target", "")
            if r.get("TargetMode") == "External":
                continue
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(d, target))
            out[r.get("Id")] = (r.get("Type", ""), target)
        return out

    def drop(self, name: str) -> None:
        """Remove a part and every reference to it in .rels and [Content_Types].xml."""
        self.removed.add(name)
        ct = self.xml("[Content_Types].xml")
        for o in list(ct):
            if o.get("PartName", "").lstrip("/") == name:
                ct.remove(o)
        for rels_name in [n for n in self.data if n.endswith(".rels")]:
            src_dir = posixpath.dirname(posixpath.dirname(rels_name))
            root = self.xml(rels_name)
            for r in list(root):
                t = r.get("Target", "")
                t = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(src_dir, t))
                if t == name:
                    root.remove(r)

    def save(self, target: Path) -> None:
        tmp = target.with_name(target.name + ".tmp")
        with zipfile.ZipFile(tmp, "w") as z:
            for info in self.infos:
                if info.filename in self.removed:
                    continue
                if info.filename in self.trees:
                    blob = etree.tostring(self.trees[info.filename], xml_declaration=True,
                                          encoding="UTF-8", standalone=True)
                else:
                    blob = self.data[info.filename]
                z.writestr(info, blob, compress_type=info.compress_type)
        tmp.replace(target)


class Book:
    def __init__(self, pkg: Package):
        self.pkg = pkg
        root_rels = pkg.rels("")
        self.wb_part = next((t for typ, t in root_rels.values() if typ.endswith("/officeDocument")), "xl/workbook.xml")
        wb = pkg.xml(self.wb_part)
        self.ns = etree.QName(wb).namespace
        rels = pkg.rels(self.wb_part)
        self.sheets: list[tuple[str, str]] = []   # (name, part); chartsheets get part ""
        for s in wb.iter(self.q("sheet")):
            typ, part = rels.get(s.get(f"{{{R_NS}}}id"), ("", ""))
            self.sheets.append((s.get("name"), part if typ.endswith("/worksheet") else ""))
        view = wb.find(f"{self.q('bookViews')}/{self.q('workbookView')}")
        self.active = int(view.get("activeTab", "0")) if view is not None else 0
        self.shared: list[str] | None = None
        self.calc_chain = next((t for typ, t in rels.values() if typ.endswith("/calcChain")), None)

    def q(self, tag: str) -> str:
        return f"{{{self.ns}}}{tag}"

    def sheet(self, name: str | None) -> tuple[str, str]:
        if name is None:
            return self.sheets[min(self.active, len(self.sheets) - 1)]
        for n, part in self.sheets:
            if n == name:
                return n, part
        for n, part in self.sheets:
            if n.casefold() == name.casefold():
                return n, part
        raise KeyError(name)

    def shared_strings(self) -> list[str]:
        if self.shared is None:
            self.shared = []
            part = next((t for typ, t in self.pkg.rels(self.wb_part).values() if typ.endswith("/sharedStrings")), None)
            if part and part in self.pkg.data:
                for si in self.pkg.xml(part).iter(self.q("si")):
                    self.shared.append("".join(t.text or "" for t in si.iter(self.q("t"))
                                               if etree.QName(t.getparent()).localname != "rPh"))
        return self.shared

    def recalc_on_open(self) -> None:
        wb = self.pkg.xml(self.wb_part)
        calc = wb.find(self.q("calcPr"))
        if calc is None:
            calc = etree.Element(self.q("calcPr"))
            idx = 0
            for i, child in enumerate(wb):
                if etree.QName(child).localname in _BEFORE_CALCPR:
                    idx = i + 1
            wb.insert(idx, calc)
        calc.set("fullCalcOnLoad", "1")


class Sheet:
    def __init__(self, book: Book, name: str, part: str):
        self.book, self.name, self.part = book, name, part
        self.root = book.pkg.xml(part)
        q = book.q
        self.data = self.root.find(q("sheetData"))
        self.rows = {int(r.get("r")): r for r in self.data.iter(q("row")) if r.get("r")}
        self.merges = [parse_range(m.get("ref")) for m in self.root.iter(q("mergeCell"))]
        self.protected = any(p.get("sheet") in ("1", "true") for p in self.root.iter(q("sheetProtection")))
        self.tables = []   # (name, range, header_rows, table root, part)
        for typ, target in book.pkg.rels(part).values():
            if typ.endswith("/table") and target in book.pkg.data:
                t = book.pkg.xml(target)
                self.tables.append((t.get("displayName") or t.get("name"), parse_range(t.get("ref")),
                                    int(t.get("headerRowCount", "1")), t, target))

    def cell(self, row: int, col: int, create: bool = False):
        q = self.book.q
        ref = f"{col_letters(col)}{row}"
        r = self.rows.get(row)
        if r is None:
            if not create:
                return None
            r = etree.Element(q("row"), r=str(row))
            after = [n for n in self.rows if n < row]
            if after:
                self.rows[max(after)].addnext(r)
            else:
                self.data.insert(0, r)
            self.rows[row] = r
        later = None
        for c in r.iter(q("c")):
            cr = c.get("r")
            if cr == ref:
                return c
            if cr and later is None and parse_cell(cr)[1] > col:
                later = c
        if not create:
            return None
        c = etree.Element(q("c"), r=ref)
        if later is not None:
            later.addprevious(c)
        else:
            r.append(c)
        if r.get("spans"):   # an optional hint; a stale one is worse than none
            del r.attrib["spans"]
        return c

    def value(self, c) -> object:
        if c is None:
            return None
        q = self.book.q
        f = c.find(q("f"))
        if f is not None and f.text:
            return "=" + f.text
        t, v = c.get("t", "n"), c.find(q("v"))
        if t == "inlineStr":
            return "".join(x.text or "" for x in c.iter(q("t"))) or None
        if v is None or v.text is None:
            return None
        if t == "s":
            ss = self.book.shared_strings()
            i = int(v.text)
            return ss[i] if i < len(ss) else None
        if t == "b":
            return v.text == "1"
        if t in ("str", "e"):
            return v.text
        n = float(v.text)
        return int(n) if n.is_integer() and "." not in v.text and "E" not in v.text.upper() else n

    def shared_master(self, c):
        """For a cell holding the formula a shared range is written in terms of: (si, ref)."""
        f = c.find(self.book.q("f")) if c is not None else None
        if f is not None and f.get("t") == "shared" and f.get("ref") and f.get("ref") != c.get("r"):
            return f.get("si"), f.get("ref")
        return None

    def unshare(self, si: str, master) -> int:
        """Write the shared formula out into each cell that borrows it, so the anchor can change."""
        from openpyxl.formula.translate import Translator
        q = self.book.q
        mf = master.find(q("f"))
        formula, origin = "=" + (mf.text or ""), master.get("r")
        n = 0
        for c in self.data.iter(q("c")):
            f = c.find(q("f"))
            if f is None or f.get("t") != "shared" or f.get("si") != si:
                continue
            if c is not master:
                f.text = Translator(formula, origin=origin).translate_formula(c.get("r"))[1:]
                n += 1
            for a in ("t", "si", "ref"):
                f.attrib.pop(a, None)
        return n

    def array_range(self, rc):
        q = self.book.q
        for c in self.data.iter(q("c")):
            f = c.find(q("f"))
            if f is not None and f.get("t") == "array" and f.get("ref") and ":" in f.get("ref"):
                rng = parse_range(f.get("ref"))
                if in_range(rc, rng) and (rng[0], rng[1]) != (rng[2], rng[3]):
                    return f.get("ref")
        return None

    def write(self, c, value) -> None:
        q = self.book.q
        for child in list(c):
            if etree.QName(child).localname in ("f", "v", "is"):
                c.remove(child)
        for a in ("t", "cm", "vm"):
            c.attrib.pop(a, None)
        if value is None:
            return
        if isinstance(value, bool):
            c.set("t", "b")
            etree.SubElement(c, q("v")).text = "1" if value else "0"
        elif isinstance(value, (int, float)):
            etree.SubElement(c, q("v")).text = repr(value) if isinstance(value, float) else str(value)
        elif isinstance(value, str) and value.startswith("="):
            etree.SubElement(c, q("f")).text = value[1:]
        else:
            c.set("t", "inlineStr")
            t = etree.SubElement(etree.SubElement(c, q("is")), q("t"))
            t.text = str(value)
            if t.text != t.text.strip() or "\n" in t.text:
                t.set(XML_SPACE, "preserve")

    def grow_dimension(self, rc) -> None:
        d = self.root.find(self.book.q("dimension"))
        if d is None or not d.get("ref"):
            return
        try:
            r1, c1, r2, c2 = parse_range(d.get("ref"))
        except ValueError:
            return
        r1, c1, r2, c2 = min(r1, rc[0]), min(c1, rc[1]), max(r2, rc[0]), max(c2, rc[1])
        d.set("ref", f"{col_letters(c1)}{r1}" + (f":{col_letters(c2)}{r2}" if (r1, c1) != (r2, c2) else ""))


def drop_cached_results(book: Book) -> int:
    """Formula cells lose their cached value: after a change any of them may be out of date, and an
    empty value is what a reading script can tell apart from a wrong total."""
    q, n = book.q, 0
    for _, part in book.sheets:
        if not part:
            continue
        for c in book.pkg.xml(part).iter(q("c")):
            if c.find(q("f")) is None:
                continue
            v = c.find(q("v"))
            if v is not None:
                c.remove(v)
                n += 1
            if c.get("t") in ("str", "b", "e", "n"):
                del c.attrib["t"]
    return n


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--set", action="append", default=[], metavar="SHEET!CELL=VALUE")
    ap.add_argument("--json", type=Path, help="JSON object of ref -> value")
    ap.add_argument("--out", type=Path, help="write here instead of overwriting (no backup then)")
    ap.add_argument("--no-backup", action="store_true")
    ap.add_argument("--no-copy-style", action="store_true",
                    help="don't copy number format/font/border from the cell above into an unstyled target cell")
    ap.add_argument("--dry-run", action="store_true")
    opts = ap.parse_args(argv)

    edits: dict[str, object] = {}
    for s in opts.set:
        if "=" not in s:
            sys.exit(f"[xlsx_set] bad --set (expected REF=VALUE): {s}")
        ref, val = s.split("=", 1)
        edits[ref] = val
    if opts.json:
        edits.update(json.loads(opts.json.read_text(encoding="utf-8")))
    if not edits:
        sys.exit("[xlsx_set] nothing to do; pass --set or --json")
    if opts.file.suffix.lower() == ".xls":
        sys.exit("[xlsx_set] .xls (the old binary format) cannot be edited here; save it as .xlsx in Excel first")

    try:
        pkg = Package(opts.file)
        book = Book(pkg)
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as e:
        sys.exit(f"[xlsx_set] not a readable .xlsx/.xlsm: {opts.file} ({e})")

    sheets: dict[str, Sheet] = {}
    changes, notes, refused = [], [], []
    formulas_touched = False
    for ref, raw in edits.items():
        sheet_name, cell = split_ref(ref)
        try:
            name, part = book.sheet(sheet_name)
        except KeyError:
            sys.exit(f"[xlsx_set] sheet not found: {sheet_name}. Sheets: {[n for n, _ in book.sheets]}")
        if not part:
            sys.exit(f"[xlsx_set] {name} is a chart sheet; it has no cells")
        try:
            rc = parse_cell(cell)
        except ValueError:
            sys.exit(f"[xlsx_set] bad cell address: {ref}")
        sh = sheets.setdefault(name, Sheet(book, name, part))
        new = parse_value(raw)
        where = f"{name}!{cell}"

        merge = next((m for m in sh.merges if in_range(rc, m) and rc != (m[0], m[1])), None)
        if merge:
            top = f"{col_letters(merge[1])}{merge[0]}"
            refused.append(f"{where} is inside a merged range; only its top-left cell {top} holds a value")
            continue
        arr = sh.array_range(rc)
        if arr:
            refused.append(f"{where} is part of the array formula over {arr}; change it in Excel")
            continue
        table_note = None
        for tname, rng, hdr, troot, tpart in sh.tables:
            if hdr and rc[0] == rng[0] and rng[1] <= rc[1] <= rng[3]:
                if isinstance(new, str) and new.startswith("=") or new is None:
                    table_note = ("refuse", f"{where} is a header of table {tname}; a header must be text")
                else:
                    table_note = ("header", tname, troot, tpart, rc[1] - rng[1])
            elif rc[0] == rng[2] + 1 and rng[1] <= rc[1] <= rng[3]:
                notes.append(f"{where} is just below table {tname} ({col_letters(rng[1])}{rng[0]}:"
                             f"{col_letters(rng[3])}{rng[2]}); the table does not grow to include it")
        if table_note and table_note[0] == "refuse":
            refused.append(table_note[1])
            continue

        c = sh.cell(*rc, create=not opts.dry_run)
        old = sh.value(c)
        styled = ""
        has_style = c is not None and c.get("s", "0") != "0"
        above = sh.cell(rc[0] - 1, rc[1]) if rc[0] > 1 else None
        if not opts.no_copy_style and above is not None and above.get("s", "0") != "0" and not has_style:
            styled = f"  (style copied from {col_letters(rc[1])}{rc[0] - 1})"
            if c is not None:
                c.set("s", above.get("s"))
        master = sh.shared_master(c)
        if master and not opts.dry_run:
            n = sh.unshare(master[0], c)
            notes.append(f"{where} held the formula that {n} other cell(s) in {master[1]} were written as; "
                         "each of them now has its own copy, so they keep their results")
        formulas_touched |= isinstance(old, str) and old.startswith("=") or isinstance(new, str) and new.startswith("=")
        if table_note and not opts.dry_run:
            _, tname, troot, tpart, idx = table_note
            cols = troot.findall(f".//{{{etree.QName(troot).namespace}}}tableColumn")
            if idx < len(cols):
                cols[idx].set("name", str(new))
                notes.append(f"{where} is a header of table {tname}: its column name changed too")
        if c is not None and not opts.dry_run:
            sh.write(c, new)
            sh.grow_dimension(rc)
        changes.append((where, old, new, styled))

    for where, old, new, styled in changes:
        print(f"  {where}: {old!r} -> {new!r}{styled}")
    for n in notes:
        print(f"  note: {n}")
    for s in sheets.values():
        if s.protected and any(w.startswith(s.name + "!") for w, *_ in changes):
            print(f"  note: sheet {s.name} is protected in Excel; the cells were written anyway. "
                  "Tell the user, in case the protection was there to stop exactly this")
    for r in refused:
        print(f"  NOT WRITTEN: {r}")
    if opts.dry_run:
        print("[xlsx_set] dry run, nothing written")
        return 1 if refused else 0
    if not changes:
        print("[xlsx_set] nothing written")
        return 1

    dropped = drop_cached_results(book)
    book.recalc_on_open()
    if formulas_touched and book.calc_chain and book.calc_chain in pkg.data:
        pkg.drop(book.calc_chain)   # Excel rebuilds it; a stale one makes Excel "repair" the file

    target = opts.out or opts.file
    if target == opts.file and not opts.no_backup:
        bak = opts.file.with_suffix(opts.file.suffix + ".bak")
        shutil.copyfile(opts.file, bak)
        print(f"[xlsx_set] backup: {bak}")
    try:
        pkg.save(target)
    except PermissionError:
        sys.exit(f"[xlsx_set] cannot write {target}: it is open in Excel or read-only. Close it and run again")
    tail = (" Formulas have no cached values until Excel recalculates; run recalc.py if anything will read "
            "values programmatically." if dropped or formulas_touched else "")
    print(f"[xlsx_set] wrote {target} ({len(changes)} cell(s)); every other part of the file is unchanged.{tail}")
    return 1 if refused else 0


if __name__ == "__main__":
    sys.exit(main())
