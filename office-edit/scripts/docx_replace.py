#!/usr/bin/env python3
"""Find-and-replace in a .docx, keeping formatting, across body, tables, text boxes, headers,
footers, footnotes and endnotes.

Matches that span several runs are handled (see _runs.py). Use --dry-run first: it prints
how many hits each pattern has, so you know the text exists before touching the file.

Usage:
    docx_replace.py report.docx --replace "2025年度=2026年度" --replace "株式会社A=株式会社B"
    docx_replace.py report.docx --json map.json            # {"old": "new", ...}
    docx_replace.py report.docx --replace "..." --dry-run
    docx_replace.py report.docx --replace "第(\\d+)回=第\\1期" --regex
    docx_replace.py report.docx --replace "..." --out edited.docx
    docx_replace.py report.docx --replace "..." --scope body,tables   # leave header/footer alone
    docx_replace.py contract.docx --replace "甲=乙" --track            # as tracked changes

The report shows where hits are (body / tables / header / footer / notes), so a dry run tells
you whether a pattern would also touch the header before you commit.

--track records each replacement as a tracked change (the old text deleted, the new inserted),
so the reader sees and can accept or reject every edit in Word, as if it had been typed with
Track Changes on. The author is the Office user name of this PC unless --author is given.
"""

from __future__ import annotations

import argparse
import copy
import datetime
import getpass
import json
import os
import re
import shutil
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

sys.path.insert(0, str(Path(__file__).parent))
from _runs import find_in_runs, replace_in_runs  # noqa: E402

SCOPES = ("body", "tables", "header", "footer", "notes")
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


def _qn(tag: str) -> str:
    from docx.oxml.ns import qn
    return qn(tag)


def own_runs(p_el) -> list:
    """Runs whose nearest paragraph is p_el. A text box inside a paragraph holds paragraphs of
    its own, and a match must not run from the host's text into the box's."""
    w_p = _qn("w:p")
    out = []
    for r in p_el.iter(_qn("w:r")):
        a = r.getparent()
        while a is not None and a.tag != w_p:
            a = a.getparent()
        if a is p_el:
            out.append(r)
    return out


def runs_of(p_el) -> list:
    from docx.text.run import Run
    return [Run(r, None) for r in own_runs(p_el)]


def iter_paragraphs(doc, notes_roots=()):
    """Yield (scope, w:p element) for body, tables (nested too), headers, footers, notes."""
    def from_tables(tables, scope):
        for t in tables:
            for row in t.rows:
                seen = set()
                for cell in row.cells:
                    if id(cell._tc) in seen:
                        continue
                    seen.add(id(cell._tc))
                    for p in cell.paragraphs:
                        yield scope, p._p
                    yield from from_tables(cell.tables, scope)

    for p in doc.paragraphs:
        yield "body", p._p
    yield from from_tables(doc.tables, "tables")
    for s in doc.sections:
        for scope, parts in (("header", (s.header, s.first_page_header, s.even_page_header)),
                             ("footer", (s.footer, s.first_page_footer, s.even_page_footer))):
            for part in parts:
                if part is not None and not part.is_linked_to_previous:
                    for p in part.paragraphs:
                        yield scope, p._p
                    yield from from_tables(part.tables, scope)
    for root in notes_roots:
        for p in root.iter(_qn("w:p")):
            if not any(a.tag == _qn("w:p") for a in p.iterancestors()):
                yield "notes", p


def notes_parts(doc):
    """Footnotes and endnotes: python-docx loads them as plain parts, so they are parsed here
    and written back after the edit. [(part, root)]"""
    from docx.oxml.parser import parse_xml
    out = []
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith(("/footnotes", "/endnotes")):
            continue
        part = rel.target_part
        root = part._element if hasattr(part, "_element") else parse_xml(part.blob)
        out.append((part, root))
    return out


def office_user() -> str:
    """The name Word puts on the user's own tracked changes."""
    if os.name == "nt":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as k:
                name = winreg.QueryValueEx(k, "UserName")[0]
                if name:
                    return name
        except OSError:
            pass
    return getpass.getuser()


class Tracker:
    """Writes a replacement as <w:del> of the old runs and <w:ins> of a new one."""

    def __init__(self, doc, author: str, roots):
        self.author = author
        self.date = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        ids = [0]
        for root in roots:
            for el in root.iter(_qn("w:ins"), _qn("w:del"), _qn("w:comment"), _qn("w:moveFrom"),
                                _qn("w:moveTo"), _qn("w:rPrChange"), _qn("w:pPrChange")):
                v = el.get(_qn("w:id"), "")
                if v.lstrip("-").isdigit():
                    ids.append(int(v))
        self.next_id = max(ids) + 1

    def mark(self, tag: str):
        from docx.oxml import OxmlElement
        el = OxmlElement(tag)
        el.set(_qn("w:id"), str(self.next_id))
        el.set(_qn("w:author"), self.author)
        el.set(_qn("w:date"), self.date)
        self.next_id += 1
        return el


def _split(r, off: int):
    """Cut run r after off characters; the right part becomes a copy placed after it."""
    from docx.text.run import Run
    text = Run(r, None).text
    right = copy.deepcopy(r)
    Run(r, None).text = text[:off]
    Run(right, None).text = text[off:]
    r.addnext(right)
    return right


def tracked_replace(p_el, old: str, new: str, regex: bool, tr: Tracker) -> int:
    from docx.oxml import OxmlElement
    from docx.text.run import Run
    pattern = re.compile(old if regex else re.escape(old))
    count, resume = 0, 0
    while True:
        runs = runs_of(p_el)
        texts = [r.text or "" for r in runs]
        full = "".join(texts)
        m = pattern.search(full, resume)
        if not m or m.start() == m.end():
            return count
        start, end = m.span()
        replacement = m.expand(new) if regex else new
        pos, first, last = 0, None, None
        for i, t in enumerate(texts):
            if first is None and pos <= start < pos + len(t):
                first, first_off = i, start - pos
            if pos < end <= pos + len(t):
                last, last_off = i, end - pos
                break
            pos += len(t)
        if first is None or last is None:
            return count
        els = [r._r for r in runs]
        if last_off < len(texts[last]):
            _split(els[last], last_off)
        if first_off:
            right = _split(els[first], first_off)
            if first == last:
                els[last] = right
            els[first] = right
        covered = [els[i] for i in range(first, last + 1) if texts[i]]
        model = covered[0]
        for r in covered:
            d = tr.mark("w:del")
            r.addprevious(d)
            d.append(r)
            for t in r.iter(_qn("w:t")):
                t.tag = _qn("w:delText")
            for t in r.iter(_qn("w:instrText")):
                t.tag = _qn("w:delInstrText")
        if replacement:
            ins = tr.mark("w:ins")
            nr = OxmlElement("w:r")
            rpr = model.find(_qn("w:rPr"))
            if rpr is not None:
                nr.append(copy.deepcopy(rpr))
            ins.append(nr)
            Run(nr, None).text = replacement
            covered[-1].getparent().addnext(ins)
        resume = start + len(replacement)
        count += 1


def has_tracked_changes(roots) -> bool:
    return any(next(root.iter(_qn("w:ins"), _qn("w:del")), None) is not None for root in roots)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--replace", action="append", default=[], metavar="OLD=NEW")
    ap.add_argument("--json", type=Path, help="JSON object of old -> new")
    ap.add_argument("--regex", action="store_true", help="treat OLD as a regex, NEW may use \\1")
    ap.add_argument("--scope", default=",".join(SCOPES),
                    help=f"comma list of {','.join(SCOPES)} (default: all; notes = footnotes and endnotes)")
    ap.add_argument("--track", action="store_true", help="record each replacement as a tracked change")
    ap.add_argument("--author", help="author of the tracked changes (default: this PC's Office user name)")
    ap.add_argument("--out", type=Path)
    ap.add_argument("--no-backup", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    opts = ap.parse_args(argv)
    scopes = {x.strip() for x in opts.scope.split(",") if x.strip()}
    bad = scopes - set(SCOPES)
    if bad:
        sys.exit(f"[docx_replace] unknown scope {sorted(bad)}; choose from {SCOPES}")

    pairs: dict[str, str] = {}
    for s in opts.replace:
        if "=" not in s:
            sys.exit(f"[docx_replace] bad --replace (expected OLD=NEW): {s}")
        old, new = s.split("=", 1)
        pairs[old] = new
    if opts.json:
        pairs.update(json.loads(opts.json.read_text(encoding="utf-8")))
    if not pairs:
        sys.exit("[docx_replace] nothing to do; pass --replace or --json")

    import docx
    doc = docx.Document(opts.file)
    notes = notes_parts(doc)
    roots = [doc.element] + [root for _, root in notes]
    for s in doc.sections:
        for hf in (s.header, s.first_page_header, s.even_page_header, s.footer, s.first_page_footer, s.even_page_footer):
            if hf is not None and not hf.is_linked_to_previous:
                roots.append(hf._element)
    already_tracked = has_tracked_changes(roots)
    tracker = Tracker(doc, opts.author or office_user(), roots) if opts.track else None

    totals = {old: 0 for old in pairs}
    where = {old: {sc: 0 for sc in SCOPES} for old in pairs}   # hits per scope, counted everywhere
    for scope, p_el in iter_paragraphs(doc, [root for _, root in notes]):
        for p in p_el.iter(_qn("w:p")):   # the paragraph, then each text-box paragraph inside it
            # Word stores a text box twice: the drawing and an older-format copy in mc:Fallback.
            # Both are edited so either reader shows the new text, but hits are counted once.
            copy_only = any(a.tag == MC_FALLBACK for a in p.iterancestors())
            for old, new in pairs.items():
                if opts.dry_run or scope not in scopes:
                    k = find_in_runs(runs_of(p), old, opts.regex)
                elif tracker:
                    k = tracked_replace(p, old, new, opts.regex, tracker)
                else:
                    k = replace_in_runs(runs_of(p), old, new, opts.regex)
                if copy_only:
                    continue
                where[old][scope] += k
                if scope in scopes:
                    totals[old] += k

    for old, n in totals.items():
        parts = [f"{sc}={c}" + ("" if sc in scopes else "(skipped)") for sc, c in where[old].items() if c]
        if n:
            flag = ""
        elif any(where[old].values()):
            flag = "   <-- hits only outside --scope, nothing changed"
        else:
            flag = "   <-- not found"
        print(f"  {n:4d}  {old!r} -> {pairs[old]!r}  [{', '.join(parts) or 'no hits'}]{flag}")
    if already_tracked and not opts.track:
        print("[docx_replace] note: this document already has tracked changes, and these edits are not "
              "tracked. If the reader should see them as changes, run again on the original with --track")

    if opts.dry_run:
        print("[docx_replace] dry run, nothing written")
        return 0 if all(totals.values()) else 1

    from lxml import etree
    for part, root in notes:
        if not hasattr(part, "_element"):
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    target = opts.out or opts.file
    if target == opts.file and not opts.no_backup:
        bak = opts.file.with_suffix(opts.file.suffix + ".bak")
        shutil.copyfile(opts.file, bak)
        print(f"[docx_replace] backup: {bak}")
    try:
        doc.save(target)
    except PermissionError:
        sys.exit(f"[docx_replace] cannot write {target}: it is open in Word or read-only. Close it and run again")
    print(f"[docx_replace] wrote {target}")
    if tracker:
        print(f"[docx_replace] each replacement is a tracked change by {tracker.author!r}; "
              "the reader accepts or rejects them in Word (Review > Accept / Reject)")
    if any(not n for n in totals.values()):
        print("[docx_replace] some patterns were not found. Text inside tracked deletions, comments and "
              "fields is not searched; check with office-read if unexpected.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
