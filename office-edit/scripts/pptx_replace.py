#!/usr/bin/env python3
"""Find-and-replace in a .pptx across slides, tables, grouped shapes, speaker notes, SmartArt and
chart titles.

Formatting is kept (replacement takes the first matched run's style). Use --dry-run to see
hit counts per pattern before writing.

Usage:
    pptx_replace.py deck.pptx --replace "FY2025=FY2026" --replace "山田=佐藤"
    pptx_replace.py deck.pptx --json map.json
    pptx_replace.py deck.pptx --replace "..." --slides 3,5-7      # restrict to these slides
    pptx_replace.py deck.pptx --replace "..." --no-notes
    pptx_replace.py deck.pptx --replace "..." --dry-run
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

sys.path.insert(0, str(Path(__file__).parent))
from _runs import find_in_runs, replace_in_runs  # noqa: E402


def parse_slides(spec: str | None, count: int | None = None) -> set[int] | None:
    """'2,4-6' -> {2, 4, 5, 6}; None when no slides were named (meaning all). A range that runs
    backwards (3-1), a slide the deck does not have, or a list that names none is an error:
    read as an empty set it used to mean 'all slides', and a replace then changed every slide."""
    if spec is None or not str(spec).strip():
        return None
    out: set[int] = set()
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        try:
            if "-" in part:
                a, b = (int(x) for x in part.split("-", 1))
                if a > b:
                    raise SystemExit(f"slide range {part!r} runs backwards; write {b}-{a}")
                out.update(range(a, b + 1))
            else:
                out.add(int(part))
        except ValueError:
            raise SystemExit(f"{part!r} is not a slide number or range (for example 2,4-6)")
    if not out:
        raise SystemExit(f"--slides {spec!r} names no slide")
    bad = sorted(n for n in out if n < 1 or (count is not None and n > count))
    if bad:
        raise SystemExit(f"slide(s) {bad} do not exist (the deck has {count})")
    return out


def iter_text_frames(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_text_frames(sh.shapes)
            continue
        if sh.has_text_frame:
            yield sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
# kind of part -> where its text shows; a SmartArt's text is kept twice: the data PowerPoint lays
# out from, and the drawing it shows until the next layout. Both change; hits count once.
_PARTS = {"/diagramData": "smartart", "/diagramDrawing": None, "/chart": "chart"}


class _ARun:
    """A DrawingML run <a:r> with the .text that _runs works on."""

    def __init__(self, r):
        self.r = r

    @property
    def text(self) -> str:
        t = self.r.find(f"{{{_A}}}t")
        return (t.text or "") if t is not None else ""

    @text.setter
    def text(self, value: str) -> None:
        t = self.r.find(f"{{{_A}}}t")
        if t is None:
            t = self.r.makeelement(f"{{{_A}}}t", {})
            self.r.append(t)
        t.text = value


def other_parts(slide):
    """(where, part, root) for the slide's SmartArt and charts, which python-pptx's text frames
    do not reach. Chart text is the title and axis titles; numbers and category names are data
    (pptx_edit.py chart)."""
    from lxml import etree
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    for rel in slide.part.rels.values():
        if rel.is_external:
            continue
        kind = next((k for k in _PARTS if rel.reltype.endswith(k)), None)
        if kind is None:
            continue
        part = rel.target_part
        root = part._element if hasattr(part, "_element") else etree.fromstring(part.blob, parser)
        yield _PARTS[kind], part, root


def paragraphs_in(root):
    for p in root.iter(f"{{{_A}}}p"):
        yield [_ARun(r) for r in p.findall(f"{{{_A}}}r")]


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--replace", action="append", default=[], metavar="OLD=NEW")
    ap.add_argument("--json", type=Path)
    ap.add_argument("--regex", action="store_true")
    ap.add_argument("--slides", help="e.g. 2,4-6 (1-based); default all")
    ap.add_argument("--no-notes", action="store_true", help="skip speaker notes")
    ap.add_argument("--out", type=Path)
    ap.add_argument("--no-backup", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    opts = ap.parse_args(argv)

    pairs: dict[str, str] = {}
    for s in opts.replace:
        if "=" not in s:
            sys.exit(f"[pptx_replace] bad --replace (expected OLD=NEW): {s}")
        old, new = s.split("=", 1)
        pairs[old] = new
    if opts.json:
        pairs.update(json.loads(opts.json.read_text(encoding="utf-8")))
    if not pairs:
        sys.exit("[pptx_replace] nothing to do; pass --replace or --json")

    from pptx import Presentation
    prs = Presentation(opts.file)
    only = parse_slides(opts.slides, len(prs.slides))     # stops before anything is written

    totals = {old: 0 for old in pairs}
    where = {old: {} for old in pairs}
    per_slide: dict[int, int] = {}
    edited_parts = {}
    for n, slide in enumerate(prs.slides, start=1):
        if only is not None and n not in only:
            continue
        frames = list(iter_text_frames(slide.shapes))
        if not opts.no_notes and slide.has_notes_slide:
            frames.append(slide.notes_slide.notes_text_frame)
        groups = [("text", list(p.runs)) for tf in frames for p in tf.paragraphs]
        for label, part, root in other_parts(slide):
            if id(part) in edited_parts:
                continue                     # a part two slides share is edited once
            edited_parts[id(part)] = (part, root)
            groups += [(label, runs) for runs in paragraphs_in(root)]
        for label, runs in groups:
            for old, new in pairs.items():
                k = (find_in_runs(runs, old, opts.regex) if opts.dry_run
                     else replace_in_runs(runs, old, new, opts.regex))
                if label is None:
                    continue                 # the SmartArt drawing: changed, counted with its data
                totals[old] += k
                where[old][label] = where[old].get(label, 0) + k
                per_slide[n] = per_slide.get(n, 0) + k

    for old, n in totals.items():
        flag = "" if n else "   <-- not found"
        parts = ", ".join(f"{k}={v}" for k, v in where[old].items() if v and k != "text")
        print(f"  {n:4d}  {old!r} -> {pairs[old]!r}" + (f"  [incl. {parts}]" if parts else "") + flag)
    if per_slide:
        print("  slides touched: " + ", ".join(f"{k}({v})" for k, v in sorted(per_slide.items()) if v))

    if opts.dry_run:
        print("[pptx_replace] dry run, nothing written")
        return 0 if all(totals.values()) else 1

    target = opts.out or opts.file
    if target == opts.file and not opts.no_backup:
        bak = opts.file.with_suffix(opts.file.suffix + ".bak")
        shutil.copyfile(opts.file, bak)
        print(f"[pptx_replace] backup: {bak}")
    from lxml import etree
    for part, root in edited_parts.values():
        if not hasattr(part, "_element"):
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    prs.save(target)
    print(f"[pptx_replace] wrote {target}")
    if any(not n for n in totals.values()):
        print("[pptx_replace] some patterns were not found. Text inside pictures, a chart's numbers and "
              "category names (pptx_edit.py chart) and embedded objects are not searched; check with "
              "office-read if unexpected.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
