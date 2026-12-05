#!/usr/bin/env python3
"""Slide and shape edits python-pptx has no safe call for: list, duplicate, delete, move,
set a shape's text, place a picture, shrink text to fit, update a chart's data, fill a table.

Each command opens the deck, makes one change and saves (to --out, or in place after writing
deck.pptx.bak). Run pptx_check.py on the result: it reports text that no longer fits and
shapes that overlap.

Shapes are picked with --shape: a shape id (as `list` and pptx_check print it), the exact
shape name, "title", or "ph:N" for the placeholder with index N.

Usage:
    pptx_edit.py deck.pptx list [--slides 3]
    pptx_edit.py deck.pptx duplicate 3 [--to 4]
    pptx_edit.py deck.pptx delete 5,7
    pptx_edit.py deck.pptx move 6 --to 2
    pptx_edit.py deck.pptx text 3 --shape ph:1 --text "first point\n  a sub point\nsecond point"
    pptx_edit.py deck.pptx text 3 --shape 4 --file lines.txt        # two spaces of indent = one level
    pptx_edit.py deck.pptx picture 3 chart.png --into 5               # fit inside shape 5's box
    pptx_edit.py deck.pptx picture 3 chart.png --box 2,4,12,7         # left,top,width,height in cm
    pptx_edit.py deck.pptx picture 3 new.png --replace 6              # swap the image, its look kept
    pptx_edit.py deck.pptx picture 3 new.png --replace 6 --refit      # new picture fitted in the box
    pptx_edit.py deck.pptx fit 3 --shape 4 [--min-size 10]            # shrink text until it fits
    pptx_edit.py deck.pptx chart 4 --shape 4 --show                   # the chart's data as CSV
    pptx_edit.py deck.pptx chart 4 --shape 4 --data sales.csv         # new categories / series / values
    pptx_edit.py deck.pptx table 2 --shape 3 --data rows.csv [--keep-header]   # rows added or removed to fit

Data files are CSV or TSV (UTF-8 or Shift_JIS). For a chart: the first row is the corner cell
and the series names, then one row per category ("月,売上,利益" / "4月,120,30"). For a table:
one row per table row; with --keep-header the table's first row stays and the file holds only
the rows below it. Added table rows copy the formatting of the last row.
"""

from __future__ import annotations

import argparse
import copy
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

EMU_CM = 360000
EMU_PT = 12700
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS = {"a": _A, "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}

# parts a slide owns: a copy of the slide gets its own copy of them (a chart edited on one
# slide must not change on the other). Pictures, media, the layout and tags are shared.
_OWNED = ("/chart", "/diagramData", "/diagramLayout", "/diagramQuickStyle", "/diagramColors",
          "/diagramDrawing", "/oleObject", "/package", "/chartUserShapes", "/chartStyle", "/chartColorStyle")
_NOT_COPIED = ("/notesSlide", "/comments")


class EditError(Exception):
    pass


def slide_numbers(spec: str, count: int) -> list[int]:
    """'2,4-6' -> [2, 4, 5, 6], each checked against the deck. A range that runs backwards, or a
    list that names no slide, is an error rather than nothing done without a word."""
    out: list[int] = []
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        try:
            if "-" in part:
                a, b = (int(x) for x in part.split("-", 1))
                if a > b:
                    raise EditError(f"slide range {part!r} runs backwards; write {b}-{a}")
                out += range(a, b + 1)
            else:
                out.append(int(part))
        except ValueError:
            raise EditError(f"{part!r} is not a slide number or range (for example 2,4-6)")
    if not out:
        raise EditError(f"{spec!r} names no slide")
    for n in out:
        if not 1 <= n <= count:
            raise EditError(f"slide {n} does not exist (the deck has {count})")
    return out


_LINKS = ("hlinkClick", "hlinkMouseOver")


def style_only(rpr):
    """A copy of a run's or paragraph end's properties without its links: new text takes the
    old text's font, size and colour, but a link belongs to the old words, not the new ones."""
    if rpr is None:
        return None
    out = copy.deepcopy(rpr)
    for link in [c for c in out if c.tag.rsplit("}", 1)[-1] in _LINKS]:
        out.remove(link)
    return out


def drop_unused_links(part) -> int:
    """Remove the slide's web-link relationships that no text refers to any more."""
    used = {v for el in part._element.iter() for k, v in el.attrib.items() if k == f"{{{_NS['r']}}}id"}
    dropped = 0
    for rid, rel in list(part.rels.items()):
        if rel.is_external and rel.reltype.endswith("/hyperlink") and rid not in used:
            part.drop_rel(rid)
            dropped += 1
    return dropped


_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def section_list(prs):
    """PowerPoint's list of sections (p14:sectionLst), or None when the deck has none."""
    return next(iter(prs.part._element.iter(f"{{{_P14}}}sectionLst")), None)


def sync_sections(prs) -> bool:
    """Bring PowerPoint's sections in line with the slides after slides were deleted, added,
    duplicated or moved. Each section starts at the first of its slides that still exists and
    runs up to the next section's start, so a deleted slide leaves its section, and a new or
    moved slide joins the section it now sits in; slides before the first section join that
    one, since PowerPoint wants every slide in a section. A section left with no slide stays,
    empty, where it was. Returns whether anything changed."""
    lst = section_list(prs)
    if lst is None:
        return False
    order = [el.get("id") for el in prs.slides._sldIdLst]
    pos = {sid: i for i, sid in enumerate(order)}
    secs = lst.findall(f"{{{_P14}}}section")
    if not secs:
        return False
    before = [[x.get("id") for x in s.iter(f"{{{_P14}}}sldId")] for s in secs]
    starts = [min((pos[i] for i in ids if i in pos), default=None) for ids in before]
    anchored = sorted((s, k) for k, s in enumerate(starts) if s is not None)
    members: dict[int, list[str]] = {k: [] for k in range(len(secs))}
    for i, sid in enumerate(order):
        owner = next((k for s, k in reversed(anchored) if s <= i), anchored[0][1] if anchored else 0)
        members[owner].append(sid)
    # sections in slide order; an empty one stays after the section it followed before
    placed = [k for _, k in anchored] or [0]
    for k in range(len(secs)):
        if k not in placed:
            prev = next((j for j in range(k - 1, -1, -1) if j in placed), None)
            placed.insert(placed.index(prev) + 1 if prev is not None else 0, k)
    after = [members[k] for k in range(len(secs))]
    if after == before and placed == list(range(len(secs))):
        return False
    for k, sec in enumerate(secs):
        ids_el = sec.find(f"{{{_P14}}}sldIdLst")
        if ids_el is None:
            ids_el = sec.makeelement(f"{{{_P14}}}sldIdLst", {})
            sec.append(ids_el)
        for x in list(ids_el):
            ids_el.remove(x)
        for sid in members[k]:
            ids_el.append(ids_el.makeelement(f"{{{_P14}}}sldId", {"id": sid}))
    for k in placed:
        lst.append(secs[k])                 # appending an existing child moves it: the new order
    return True


# -- groups: where a shape inside one is on the slide ----------------------------------------------
# A group places its shapes in its own coordinates (chOff, chExt), scales them to its box (off,
# ext), then flips and turns everything about the box's centre. A shape's box here is its box
# before its own turn, as PowerPoint stores it: the centre moves with the group, the size scales,
# and the group's turn adds to the shape's.

def group_frame(g) -> tuple:
    """(off x, off y, ext cx, ext cy, chOff x, chOff y, chExt cx, chExt cy, turn in degrees,
    flipped left-right, flipped upside down) of a <p:grpSp>."""
    x = g.find("p:grpSpPr/a:xfrm", _NS)
    if x is None:
        return (0, 0, 1, 1, 0, 0, 1, 1, 0.0, False, False)
    vals = {}
    for tag, keys in (("off", ("x", "y")), ("ext", ("cx", "cy")), ("chOff", ("x", "y")), ("chExt", ("cx", "cy"))):
        e = x.find(f"a:{tag}", _NS)
        vals[tag] = [int(e.get(k, "0")) for k in keys] if e is not None else None
    off, ext = vals["off"] or [0, 0], vals["ext"] or [1, 1]
    choff, chext = vals["chOff"] or off, vals["chExt"] or ext
    return (*off, *ext, *choff, *chext, int(x.get("rot", "0")) / 60000,
            x.get("flipH") in ("1", "true"), x.get("flipV") in ("1", "true"))


def _turn_point(x: float, y: float, cx: float, cy: float, deg: float) -> tuple[float, float]:
    import math
    a = math.radians(deg)
    dx, dy = x - cx, y - cy
    return cx + dx * math.cos(a) - dy * math.sin(a), cy + dx * math.sin(a) + dy * math.cos(a)


def box_to_parent(box, turn: float, frame) -> tuple[tuple, float]:
    """A box (left, top, width, height) and turn in a group's coordinates, in its parent's."""
    ox, oy, ex, ey, cx, cy, cw, ch, rot, fh, fv = frame
    sx, sy = ex / (cw or 1), ey / (ch or 1)
    l, t, w, h = box
    mx, my = ox + (l + w / 2 - cx) * sx, oy + (t + h / 2 - cy) * sy
    gx, gy = ox + ex / 2, oy + ey / 2
    if fh:
        mx = 2 * gx - mx
    if fv:
        my = 2 * gy - my
    if fh != fv:
        turn = -turn                      # a mirror turns the other way
    mx, my = _turn_point(mx, my, gx, gy, rot)
    w, h = w * sx, h * sy
    return (mx - w / 2, my - h / 2, w, h), (turn + rot) % 360


def box_from_parent(box, frame) -> tuple:
    """The reverse of box_to_parent for the box (a turn given on the slide is not changed)."""
    ox, oy, ex, ey, cx, cy, cw, ch, rot, fh, fv = frame
    sx, sy = ex / (cw or 1), ey / (ch or 1)
    l, t, w, h = box
    gx, gy = ox + ex / 2, oy + ey / 2
    mx, my = _turn_point(l + w / 2, t + h / 2, gx, gy, -rot)
    if fh:
        mx = 2 * gx - mx
    if fv:
        my = 2 * gy - my
    w, h = w / (sx or 1), h / (sy or 1)
    return (cx + (mx - ox) / (sx or 1) - w / 2, cy + (my - oy) / (sy or 1) - h / 2, w, h)


def find_shape(slide, sel: str):
    """A shape by id, exact name, "title" or "ph:N"; groups are searched too."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def walk(shapes):
        for sh in shapes:
            yield sh
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from walk(sh.shapes)
    shapes = list(walk(slide.shapes))
    if sel == "title":
        from pptx.enum.shapes import PP_PLACEHOLDER
        # by type, not by name: "TITLE" is also part of SUBTITLE
        hits = [sh for sh in shapes if sh.is_placeholder
                and sh.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)]
    elif sel.startswith("ph:") and sel[3:].isdigit():
        hits = [sh for sh in shapes if sh.is_placeholder and sh.placeholder_format.idx == int(sel[3:])]
    elif sel.isdigit():
        hits = [sh for sh in shapes if sh.shape_id == int(sel)]
    else:
        hits = [sh for sh in shapes if sh.name == sel]
    if len(hits) != 1:
        names = ", ".join(f"{sh.shape_id}:{sh.name}" for sh in shapes)
        raise EditError(f"--shape {sel!r} matches {len(hits)} shape(s) on this slide; shapes: {names}")
    return hits[0]


# -- list --------------------------------------------------------------------------------------

def cmd_list(prs, a) -> bool:
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx_check import _kind
    only = set(slide_numbers(a.slides, len(prs.slides))) if a.slides else None
    print(f"{len(prs.slides)} slide(s), {prs.slide_width / EMU_CM:.2f} x {prs.slide_height / EMU_CM:.2f} cm")
    for n, slide in enumerate(prs.slides, start=1):
        if only and n not in only:
            continue
        print(f"\n## Slide {n} (layout: {slide.slide_layout.name})")

        def walk(shapes, depth):
            for sh in shapes:
                ph = f" ph:{sh.placeholder_format.idx}" if sh.is_placeholder else ""
                pos = (f"{sh.left / EMU_CM:.1f},{sh.top / EMU_CM:.1f} {sh.width / EMU_CM:.1f}x{sh.height / EMU_CM:.1f} cm"
                       if sh.width is not None and sh.left is not None else "inherits its position")
                text = sh.text_frame.text.replace("\n", " / ")[:50] if sh.has_text_frame else ""
                kind = "group" if sh.shape_type == MSO_SHAPE_TYPE.GROUP else _kind(sh)
                print(f"{'  ' * depth}- {sh.shape_id} {sh.name!r} [{kind}{ph}] "
                      f"{pos}" + (f" — {text}" if text else ""))
                if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                    walk(sh.shapes, depth + 1)
        walk(slide.shapes, 0)
    return False


# -- duplicate / delete / move -----------------------------------------------------------------

def _set_rel(part, rId: str, reltype: str, target, external: bool) -> None:
    """A relationship under a given rId, so the copied XML that names it stays valid."""
    from pptx.opc.constants import RELATIONSHIP_TARGET_MODE as RTM
    from pptx.opc.package import _Relationship
    rels = part.rels
    rels._rels[rId] = _Relationship(rels._base_uri, rId, reltype, RTM.EXTERNAL if external else RTM.INTERNAL, target)
    rels.__dict__.pop("_rels_by_reltype", None)          # a cached index of the old set


def new_partname(package, part, done: dict):
    """A free part name like the part's own (/ppt/charts/chart7.xml). Names handed out during one
    copy are remembered: a part not yet linked to anything is invisible to package.next_partname,
    and two copies would get the same name in the zip."""
    from pptx.opc.packuri import PackURI
    tmpl = re.sub(r"\d*(\.\w+)$", r"%d\1", str(part.partname))
    taken = done.setdefault("names", set())
    if not taken:
        taken.update(str(q.partname) for q in package.iter_parts())
    i = 1
    while tmpl % i in taken:
        i += 1
    taken.add(tmpl % i)
    return PackURI(tmpl % i)


def _copy_part(part, package, done: dict):
    """A new part with the same content and its own copies of the parts it owns."""
    if id(part) in done:
        return done[id(part)]
    new = type(part).load(new_partname(package, part, done), part.content_type, package, part.blob)
    done[id(part)] = new
    for rId, rel in list(part.rels.items()):
        if rel.is_external:
            _set_rel(new, rId, rel.reltype, rel.target_ref, True)
        elif rel.reltype.endswith(_OWNED) or "embed" in rel.reltype.lower():
            _set_rel(new, rId, rel.reltype, _copy_part(rel.target_part, package, done), False)
        else:
            _set_rel(new, rId, rel.reltype, rel.target_part, False)
    return new


def cmd_duplicate(prs, a) -> bool:
    (n,) = slide_numbers(str(a.slide), len(prs.slides))
    src = prs.slides[n - 1]
    new = prs.slides.add_slide(src.slide_layout)
    part = new.part
    part._element = copy.deepcopy(src.part._element)
    part.__dict__.pop("slide", None)   # the Slide object made earlier still holds the old XML
    part.rels._rels.clear()
    done: dict = {}
    for rId, rel in list(src.part.rels.items()):
        if rel.reltype.endswith(_NOT_COPIED):
            continue
        if rel.is_external:
            _set_rel(part, rId, rel.reltype, rel.target_ref, True)
        elif rel.reltype.endswith(_OWNED):
            _set_rel(part, rId, rel.reltype, _copy_part(rel.target_part, prs.part.package, done), False)
        else:
            _set_rel(part, rId, rel.reltype, rel.target_part, False)
    notes = copy_notes(src, part.slide)
    to = a.to or n + 1
    _move(prs, len(prs.slides), to)
    print(f"[pptx_edit] slide {n} copied to slide {to}" + (" with its speaker notes" if notes else "")
          + " (comments are not copied)")
    return True


def copy_notes(src_slide, dst_slide) -> bool:
    """Copy a slide's speaker notes, formatting included, into another slide. Links in the notes
    keep their text but not their target (it belongs to the original notes page)."""
    if not src_slide.has_notes_slide:
        return False
    sp = src_slide.notes_slide.notes_placeholder
    if sp is None or not sp.text_frame.text.strip():
        return False
    dst = dst_slide.notes_slide.notes_placeholder
    if dst is None:
        return False
    body = copy.deepcopy(sp._element.find("p:txBody", _NS))
    for link in list(body.iter(f"{{{_A}}}hlinkClick", f"{{{_A}}}hlinkMouseOver")):
        link.getparent().remove(link)
    old = dst._element.find("p:txBody", _NS)
    old.addprevious(body)
    old.getparent().remove(old)
    return True


def _move(prs, n: int, to: int) -> None:
    lst = prs.slides._sldIdLst
    ids = list(lst)
    if not 1 <= to <= len(ids):
        raise EditError(f"--to {to} is outside 1..{len(ids)}")
    el = ids[n - 1]
    lst.remove(el)
    lst.insert(to - 1, el)


def cmd_move(prs, a) -> bool:
    (n,) = slide_numbers(str(a.slide), len(prs.slides))
    _move(prs, n, a.to)
    print(f"[pptx_edit] slide {n} is now slide {a.to}")
    return True


def renumber_slides(prs) -> None:
    """Name the slide files slide1.xml, slide2.xml ... in slide order. python-pptx names a new slide
    after the slide count, so after a deletion a new slide could take the name of one that is still
    there, and the saved file would hold two parts of one name."""
    prs.part.rename_slide_parts([el.get("{%s}id" % _NS["r"]) for el in prs.slides._sldIdLst])
    # python-pptx remembers each relationship's target name and path the first time the deck is
    # saved (lazy properties); after a rename that path is stale, and a second save would point two
    # relationships at one file. Forget them, so the next save writes the names as they are now.
    pkg = prs.part.package
    for owner in [pkg, *pkg.iter_parts()]:
        for rel in owner.rels.values() if hasattr(owner, "rels") else owner._rels.values():
            for cached in ("target_partname", "target_ref"):
                rel.__dict__.pop(cached, None)


def _where(prs, part) -> str:
    """'slide 3' or 'notes of slide 3' for a part of the deck."""
    for k, s in enumerate(prs.slides, start=1):
        if s.part is part:
            return f"slide {k}"
        if s.has_notes_slide and s.notes_slide.part is part:
            return f"notes of slide {k}"
    return str(part.partname)


def _unlink_slide(prs, gone) -> list[str]:
    """Remove what still points at a slide being deleted: links to it on other slides (their
    text stays) and its place in custom shows. A slide another part still points at stays in
    the file, and a slide added later can then take its file name. Raises, changing nothing,
    when something other than a link points at it."""
    rid_attr = "{%s}id" % _NS["r"]
    own = {gone.part} | {r.target_part for r in gone.part.rels.values()
                         if not r.is_external and r.reltype.endswith("/notesSlide")}
    found = []
    for src in prs.part.package.iter_parts():
        if src in own or src is prs.part:
            continue
        for rid, rel in src.rels.items():
            if rel.is_external or rel.target_part is not gone.part:
                continue
            refs = [el for el in src._element.iter() if el.get(rid_attr) == rid] \
                if hasattr(src, "_element") else []
            other = [el.tag.rsplit("}", 1)[-1] for el in refs if el.tag.rsplit("}", 1)[-1] not in _LINKS]
            if other:
                raise EditError(f"{_where(prs, src)} refers to the slide by {', '.join(sorted(set(other)))}; "
                                "remove that in PowerPoint first")
            found.append((src, rid, refs))
    notes = []
    for src, rid, refs in found:
        for el in refs:
            el.getparent().remove(el)
        src.rels.pop(rid)
        notes.append(f"{_where(prs, src)}: {len(refs)} link(s) to it removed, their text kept")
    # custom shows list the slide through the same relationship as the slide list
    pres_rids = [rid for rid, rel in prs.part.rels.items() if not rel.is_external and rel.target_part is gone.part]
    for show in list(prs.part._element.iter(f"{{{_NS['p']}}}custShow")):
        dropped = [s for s in show.iter(f"{{{_NS['p']}}}sld") if s.get(rid_attr) in pres_rids]
        for s in dropped:
            s.getparent().remove(s)
        if dropped:
            notes.append(f"custom show {show.get('name')!r}: the slide taken out of it")
    return notes


def cmd_delete(prs, a) -> bool:
    nums = sorted(set(slide_numbers(a.slides, len(prs.slides))), reverse=True)
    if len(nums) >= len(prs.slides):
        raise EditError("that would delete every slide")
    lst = prs.slides._sldIdLst
    rid = "{%s}id" % _NS["r"]
    slides = list(prs.slides)
    for n in nums:
        for line in _unlink_slide(prs, slides[n - 1]):
            print(f"[pptx_edit] deleting slide {n}: {line}")
    for n in nums:
        el = list(lst)[n - 1]
        lst.remove(el)
        # with nothing else pointing at it, dropping this relationship drops the slide part (and
        # its notes) from the saved file
        prs.part.drop_rel(el.get(rid))
    renumber_slides(prs)
    print(f"[pptx_edit] deleted slide(s) {', '.join(map(str, sorted(nums)))}")
    return True


def integrity(prs) -> dict[tuple, str]:
    """What makes PowerPoint repair or refuse a deck, read from the deck in memory: a part name
    used twice, a deleted slide still in the file, a reference (r:id) with no relationship, a
    shape id used twice on a slide, a connector or an animation naming a shape the slide does
    not have. Keys stay the same when slides move, so problems a deck already had when it was
    opened can be told from new ones."""
    import collections
    rid_attr = "{%s}" % _NS["r"]
    out: dict[tuple, str] = {}
    parts = list(prs.part.package.iter_parts())
    for name, c in collections.Counter(str(p.partname) for p in parts).items():
        if c > 1:
            out[("name", name)] = f"the file would hold {name} {c} times"
    listed = {s.part for s in prs.slides}
    for p in parts:
        if p.content_type.endswith(".slide+xml") and p not in listed:
            out[("orphan", str(p.partname))] = f"a slide that is not in the deck stays in the file ({p.partname})"
    for k, s in enumerate(prs.slides, start=1):
        sid = s.slide_id
        todo = [(f"slide {k}", s.part)]
        if s.has_notes_slide:
            todo.append((f"notes of slide {k}", s.notes_slide.part))
        for label, part in todo:
            for el in part._element.iter():
                for attr, v in el.attrib.items():
                    if attr.startswith(rid_attr) and v not in part.rels:
                        out[("rid", sid, label[:5], v)] = (f"{label}: {el.tag.rsplit('}', 1)[-1]} refers to {v}, "
                                                           "which is not there")
        ids = [c.get("id") for c in s._element.iter(f"{{{_NS['p']}}}cNvPr")]
        for v, c in collections.Counter(ids).items():
            if c > 1:
                out[("id", sid, v)] = f"slide {k}: shape id {v} used {c} times"
        have = set(ids)
        for el in s._element.iter(f"{{{_A}}}stCxn", f"{{{_A}}}endCxn"):
            if el.get("id") not in have:
                out[("cxn", sid, el.get("id"))] = f"slide {k}: a connector is attached to shape {el.get('id')}, which is not there"
        timing = s._element.find("p:timing", _NS)
        if timing is not None:
            for el in timing.iter():
                if el.get("spid") is not None and el.get("spid") not in have:
                    out[("anim", sid, el.get("spid"))] = (f"slide {k}: an animation names shape {el.get('spid')}, "
                                                         "which is not there")
    return out


def new_problems(prs, before: dict) -> list[str]:
    """Problems integrity() finds now that were not there when the deck was opened."""
    return [msg for key, msg in integrity(prs).items() if key not in before]


# -- text ------------------------------------------------------------------------------------

def _lines(a) -> list[tuple[int, str]]:
    """(level, text) per paragraph. "\\n" in --text on the command line is a line break; text
    handed over from Python (literal) is taken as it is, so C:\\new keeps its backslash. plain:
    one paragraph per line exactly as given, blank lines and leading spaces kept, no levels."""
    if a.text_file:
        raw = Path(a.text_file).read_text(encoding="utf-8")
    elif getattr(a, "literal", False):
        raw = str(a.text)
    else:
        raw = a.text.replace("\\n", "\n")
    if getattr(a, "plain", False):
        return [(0, line) for line in re.split(r"\r\n|\n|\r", raw)]
    out = []
    for line in raw.splitlines():
        if not line.strip():
            continue
        expanded = line.replace("\t", "  ")
        indent = len(expanded) - len(expanded.lstrip(" "))
        out.append((min(indent // 2, 8), expanded.strip()))
    if not out:
        raise EditError("no text given")
    return out


_MARKUP = re.compile(r"\*\*(?P<b>.+?)\*\*|(?<![\*A-Za-z0-9])\*(?P<i>[^\s*](?:.*?[^\s*])?)\*(?![\*A-Za-z0-9])"
                     r"|\[(?P<lt>[^\]]+)\]\((?P<url>https?://[^)\s]+|mailto:[^)\s]+)\)")
# child order the schema requires inside a:rPr and a:pPr (PowerPoint rejects other orders)
_RPR_ORDER = ("ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag",
              "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick",
              "hlinkMouseOver", "rtl", "extLst")
_PPR_ORDER = ("lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont",
              "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst")


def parse_markup(text: str) -> list[tuple[str, bool, bool, str | None]]:
    """[(text, bold, italic, link)] from **bold**, *italic* and [text](https://...)."""
    out, pos = [], 0
    for m in _MARKUP.finditer(text):
        if m.start() > pos:
            out.append((text[pos:m.start()], False, False, None))
        if m.group("b") is not None:
            out.append((m.group("b"), True, False, None))
        elif m.group("i") is not None:
            out.append((m.group("i"), False, True, None))
        else:
            out.append((m.group("lt"), False, False, m.group("url")))
        pos = m.end()
    if pos < len(text) or not out:
        out.append((text[pos:], False, False, None))
    return out


def _insert_in_order(parent, child, order) -> None:
    name = child.tag.rsplit("}", 1)[-1]
    rank = order.index(name)
    for i, existing in enumerate(parent):
        other = existing.tag.rsplit("}", 1)[-1]
        if other in order and order.index(other) > rank:
            parent.insert(i, child)
            return
    parent.append(child)


def cmd_text(prs, a) -> bool:
    """Replace a shape's text, one paragraph per line. Each new paragraph copies the formatting
    of the first existing paragraph at its level (else the first paragraph), so fonts, colours
    and bullets stay the template's."""
    (n,) = slide_numbers(str(a.slide), len(prs.slides))
    sh = find_shape(prs.slides[n - 1], a.shape)
    if not sh.has_text_frame:
        raise EditError(f"shape {sh.shape_id} {sh.name!r} holds no text")
    txbody = sh.text_frame._txBody
    old = txbody.findall("a:p", _NS)
    by_level: dict[int, object] = {}
    for p in old:
        ppr = p.find("a:pPr", _NS)
        by_level.setdefault(int(ppr.get("lvl", 0)) if ppr is not None else 0, p)
    first = old[0] if old else None
    lines = _lines(a)                        # checked before anything is removed
    for p in old:
        txbody.remove(p)
    for level, text in lines:
        tmpl = by_level.get(level, first)
        p = copy.deepcopy(tmpl) if tmpl is not None else txbody.makeelement(f"{{{_A}}}p", {})
        runs = p.findall("a:r", _NS)
        rpr = style_only(runs[0].find("a:rPr", _NS)) if runs else None
        for child in list(p):
            if child.tag != f"{{{_A}}}pPr" and child.tag != f"{{{_A}}}endParaRPr":
                p.remove(child)
        end_pr = p.find("a:endParaRPr", _NS)
        if end_pr is not None:
            end_pr.addprevious(style_only(end_pr))
            p.remove(end_pr)
        numbered = False
        if getattr(a, "markup", False) and not getattr(a, "plain", False):
            m = re.match(r"(\d+)[.)]\s+(.*)$", text)
            if m:
                numbered, text = True, m.group(2)
        segments = parse_markup(text) if getattr(a, "markup", False) and not getattr(a, "plain", False) \
            else [(text, False, False, None)]
        end = p.find("a:endParaRPr", _NS)
        for seg, bold, italic, url in segments:
            if not seg:
                continue                     # an empty line stays an empty paragraph
            r = p.makeelement(f"{{{_A}}}r", {})
            r_pr = copy.deepcopy(rpr) if rpr is not None else r.makeelement(f"{{{_A}}}rPr", {})
            if bold:
                r_pr.set("b", "1")
            if italic:
                r_pr.set("i", "1")
            if url:
                from pptx.opc.constants import RELATIONSHIP_TYPE as RT
                rid = prs.slides[n - 1].part.relate_to(url, RT.HYPERLINK, is_external=True)
                link = r_pr.makeelement(f"{{{_A}}}hlinkClick", {f"{{{_NS['r']}}}id": rid})
                _insert_in_order(r_pr, link, _RPR_ORDER)
            if len(r_pr) or r_pr.attrib:
                r.append(r_pr)
            t = r.makeelement(f"{{{_A}}}t", {})
            t.text = seg
            r.append(t)
            if end is not None:
                end.addprevious(r)
            else:
                p.append(r)
        if numbered:
            ppr = p.find("a:pPr", _NS)
            if ppr is None:
                ppr = p.makeelement(f"{{{_A}}}pPr", {})
                p.insert(0, ppr)
            for child in list(ppr):
                if child.tag.rsplit("}", 1)[-1] in ("buNone", "buAutoNum", "buChar", "buBlip"):
                    ppr.remove(child)
            _insert_in_order(ppr, ppr.makeelement(f"{{{_A}}}buAutoNum", {"type": "arabicPeriod"}), _PPR_ORDER)
            # a template's hanging indent is sized for a bullet "・"; "10." needs more room
            import pptx_check as pc
            chain = pc._ppr_chain(sh, p, level)
            size = pc._sz(rpr) if rpr is not None and pc._sz(rpr) else \
                pc._first(chain, lambda e: pc._sz(e.find("a:defRPr", _NS))) or pc._style_size(sh, level) or 18.0
            mar = pc._first(chain, lambda e: int(e.get("marL")) if e.get("marL") else None) or 0
            hang = -(pc._first(chain, lambda e: int(e.get("indent")) if e.get("indent") else None) or 0)
            need = int(size * 1.6 * EMU_PT)
            if hang < need:
                ppr.set("marL", str(mar + need - hang))
                ppr.set("indent", str(-need))
        ppr = p.find("a:pPr", _NS)
        if level or (ppr is not None and ppr.get("lvl")):
            if ppr is None:
                ppr = p.makeelement(f"{{{_A}}}pPr", {})
                p.insert(0, ppr)
            if level:
                ppr.set("lvl", str(level))
            else:
                ppr.attrib.pop("lvl", None)
        txbody.append(p)
    drop_unused_links(prs.slides[n - 1].part)          # the old text's link target, if nothing else uses it
    print(f"[pptx_edit] slide {n}, shape {sh.shape_id} {sh.name!r}: {len(_lines(a))} paragraph(s) written")
    return True


# -- chart / table data ----------------------------------------------------------------------

def read_rows(path: str) -> list[list[str]]:
    import csv
    import io
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "cp932"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise EditError(f"{path}: not UTF-8 or Shift_JIS text")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    delim = "\t" if path.lower().endswith(".tsv") or ("\t" in text.split("\n", 1)[0] and "," not in text.split("\n", 1)[0]) else ","
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))   # a quoted cell may hold line breaks
    while rows and not any(c.strip() for c in rows[-1]):
        rows.pop()
    if not rows:
        raise EditError(f"{path} has no rows")
    return rows


def _number(cell: str, where: str):
    s = cell.strip().replace(",", "").replace("，", "")
    if s in ("", "-"):
        return None
    pct = s.endswith("%")
    try:
        v = float(s.rstrip("%"))
    except ValueError:
        raise EditError(f"{where}: {cell!r} is not a number")
    return v / 100 if pct else v


def cmd_chart(prs, a) -> bool:
    """Show or replace a chart's data. The chart keeps its type, colours and labels; series are
    matched by position, so series 1 keeps series 1's formatting."""
    from pptx.chart.data import CategoryChartData
    (n,) = slide_numbers(str(a.slide), len(prs.slides))
    sh = find_shape(prs.slides[n - 1], a.shape)
    if not getattr(sh, "has_chart", False) or not sh.has_chart:
        raise EditError(f"shape {sh.shape_id} {sh.name!r} is not a chart (a picture of a chart cannot be updated; "
                        "replace it with `picture --replace`)")
    chart = sh.chart
    plot = chart.plots[0] if len(chart.plots) else None
    cats = list(plot.categories) if plot is not None else []
    series = [s for p in chart.plots for s in p.series]
    if a.show or not a.data:
        import csv
        w = csv.writer(sys.stdout, lineterminator="\n")   # a name with a comma stays one field
        w.writerow(["", *[s.name for s in series]])
        for i, c in enumerate(cats):
            w.writerow([str(c), *["" if i >= len(s.values) or s.values[i] is None else f"{s.values[i]:g}"
                                  for s in series]])
        return False
    xml = chart._chartSpace.xml
    if any(t in xml for t in ("<c:scatterChart", "<c:bubbleChart")):
        raise EditError("this chart plots x against y (scatter or bubble); only charts with categories are supported")
    rows = read_rows(a.data)
    head, body = rows[0], rows[1:]
    if len(head) < 2 or not body:
        raise EditError(f"{a.data}: need a header row (corner, series names) and at least one category row")
    uneven = [f"row {i} has {len(r)}" for i, r in enumerate(body, start=2) if len(r) != len(head)]
    if uneven:
        raise EditError(f"{a.data}: the header has {len(head)} columns but {'; '.join(uneven[:5])}; every row needs "
                        "a category and one value per series (an empty field for a blank)")
    # each series keeps its own number format (12.5% stays a percentage), by name, else by place
    C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    fmts = []
    for ser in chart._chartSpace.iter(f"{C}ser"):
        code = ser.find(f"{C}val//{C}formatCode")
        fmts.append(code.text if code is not None and code.text else None)
    by_name = {s.name: f for s, f in zip(series, fmts) if f}
    default = next((f for f in fmts if f), "General")
    data = CategoryChartData(number_format=default)
    data.categories = [r[0] for r in body]
    for j, name in enumerate(head[1:], start=1):
        fmt = by_name.get(name) or (fmts[j - 1] if j - 1 < len(fmts) and fmts[j - 1] else default)
        data.add_series(name, [_number(r[j], f"{a.data} row {i} column {j + 1}") for i, r in enumerate(body, start=2)],
                        number_format=fmt)
    chart.replace_data(data)
    old_names = [s.name for s in series]
    print(f"[pptx_edit] slide {n}, chart {sh.shape_id} {sh.name!r}: {len(cats)} -> {len(body)} categories, "
          f"series {old_names} -> {head[1:]}")
    if len(head) - 1 > len(old_names):
        print("[pptx_edit] note: added series take the chart's default colours; look at the slide")
    return True


def _set_cell_text(tc, text: str) -> None:
    """Text of a table cell, one paragraph per line, in the formatting of its first run."""
    txbody = tc.find("a:txBody", _NS)
    if txbody is None:
        txbody = copy.deepcopy(etree_txbody())
        tc.insert(0, txbody)
    paras = txbody.findall("a:p", _NS)
    tmpl = paras[0] if paras else txbody.makeelement(f"{{{_A}}}p", {})
    first_run = tmpl.find("a:r", _NS)
    rpr = first_run.find("a:rPr", _NS) if first_run is not None else None
    if rpr is None:
        end = tmpl.find("a:endParaRPr", _NS)
        rpr = end if end is not None else None
    for p in paras:
        txbody.remove(p)
    for line in text.split("\n"):
        p = copy.deepcopy(tmpl)
        for child in list(p):
            if child.tag not in (f"{{{_A}}}pPr", f"{{{_A}}}endParaRPr"):
                p.remove(child)
        if line:
            r = p.makeelement(f"{{{_A}}}r", {})
            if rpr is not None:
                nr = style_only(rpr)
                nr.tag = f"{{{_A}}}rPr"
                r.append(nr)
            t = r.makeelement(f"{{{_A}}}t", {})
            t.text = line
            r.append(t)
            end = p.find("a:endParaRPr", _NS)
            if end is not None:
                end.addprevious(r)
            else:
                p.append(r)
        txbody.append(p)


def etree_txbody():
    from lxml import etree
    return etree.fromstring(f'<a:txBody xmlns:a="{_A}"><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>')


def cmd_table(prs, a) -> bool:
    """Fill a table from rows; rows are added (copying the last row) or removed at the bottom."""
    (n,) = slide_numbers(str(a.slide), len(prs.slides))
    sh = find_shape(prs.slides[n - 1], a.shape)
    if not getattr(sh, "has_table", False) or not sh.has_table:
        raise EditError(f"shape {sh.shape_id} {sh.name!r} is not a table")
    tbl = sh.table._tbl
    trs = tbl.findall("a:tr", _NS)
    ncols = len(tbl.findall("a:tblGrid/a:gridCol", _NS))
    rows = read_rows(a.data)
    start = 1 if a.keep_header else 0
    if a.keep_header and not trs:
        raise EditError("the table has no rows to keep")
    wide = max(len(r) for r in rows)
    if wide > ncols:
        raise EditError(f"{a.data} has {wide} columns, the table {ncols}; add the column in PowerPoint first")
    want = start + len(rows)
    def merged(tr) -> bool:
        return any(tc.get(k) for tc in tr.findall("a:tc", _NS) for k in ("gridSpan", "rowSpan", "hMerge", "vMerge"))
    if any(merged(tr) for tr in trs[start:]) and want != len(trs):
        raise EditError("the rows to change hold merged cells; adding or removing rows there needs PowerPoint")
    hidden = [f"row {start + i + 1}, column {j + 1}" for i, (tr, values) in enumerate(zip(trs[start:], rows))
              for j, tc in enumerate(tr.findall("a:tc", _NS))
              if (tc.get("hMerge") or tc.get("vMerge")) and j < len(values) and str(values[j]).strip()]
    if hidden:
        raise EditError(f"{'; '.join(hidden)}: the cell is covered by a merged cell, so the value would not show; "
                        "put it in the merged cell's first cell (top left) and leave this one empty")
    before = len(trs)
    while len(trs) < want:
        new = copy.deepcopy(trs[-1])
        trs[-1].addnext(new)
        trs.append(new)
    while len(trs) > want and len(trs) > start + 1:
        tbl.remove(trs.pop())
    for tr, values in zip(trs[start:], rows):
        for j, tc in enumerate(tr.findall("a:tc", _NS)):
            if tc.get("hMerge") or tc.get("vMerge"):
                continue
            _set_cell_text(tc, values[j] if j < len(values) else "")
    sh.height = sum(int(tr.get("h", "0")) for tr in tbl.findall("a:tr", _NS)) or sh.height
    drop_unused_links(prs.slides[n - 1].part)
    print(f"[pptx_edit] slide {n}, table {sh.shape_id} {sh.name!r}: {before} -> {len(trs)} row(s), "
          f"{len(rows)} written" + (" below the kept header" if a.keep_header else ""))
    if len(trs) > before:
        print("[pptx_edit] the table is taller now: run pptx_check.py to see whether it runs into what is below")
    return True


# -- animations ------------------------------------------------------------------------------
# An animation names its shape by id (<p:spTgt spid="3"/>). Removing the shape and leaving the
# animation makes PowerPoint refuse the whole file, so every removal goes through these.

_P = _NS["p"]
_BUILD = ("bldP", "bldDgm", "bldOleChart", "bldGraphic")


def shape_ids(el) -> set[str]:
    """Ids of a shape and, for a group, of everything inside it."""
    return {c.get("id") for c in el.iter() if c.tag.endswith("}cNvPr") and c.get("id")}


def _effect_of(tgt):
    """The node to remove for a target: the whole effect, or the whole triggered sequence when
    the shape is what starts it."""
    node = tgt
    while node is not None:
        if node.tag == f"{{{_P}}}cond":
            seq = next((a for a in node.iterancestors() if a.tag == f"{{{_P}}}seq"), None)
            if seq is not None and seq.find("p:cTn[@nodeType='interactiveSeq']", _NS) is not None:
                return seq
        if node.tag == f"{{{_P}}}par":
            ctn = node.find("p:cTn", _NS)
            if ctn is not None and ctn.get("presetClass"):
                return node
        node = node.getparent()
    return None


def drop_animation(sld, ids: set[str]) -> int:
    """Remove the animations of these shapes; empty containers left behind go too."""
    timing = sld.find("p:timing", _NS)
    if timing is None or not ids:
        return 0
    gone = 0
    for tgt in list(timing.iter(f"{{{_P}}}spTgt")):
        if tgt.get("spid") not in ids:
            continue
        node = _effect_of(tgt)
        if node is not None and node.getparent() is not None:
            node.getparent().remove(node)
            gone += 1
    for tag in _BUILD:
        for b in list(timing.iter(f"{{{_P}}}{tag}")):
            if b.get("spid") in ids:
                b.getparent().remove(b)
    # prune the click groups that held only the removed effects
    changed = True
    while changed:
        changed = False
        for par in list(timing.iter(f"{{{_P}}}par")):
            ctn = par.find("p:cTn", _NS)
            kids = ctn.find("p:childTnLst", _NS) if ctn is not None else None
            if ctn is not None and ctn.get("nodeType") not in ("tmRoot",) and kids is not None and not len(kids):
                par.getparent().remove(par)
                changed = True
    # a click trigger left with no effect to play makes PowerPoint refuse the file
    for seq in list(timing.iter(f"{{{_P}}}seq")):
        ctn = seq.find("p:cTn", _NS)
        if ctn is not None and ctn.get("nodeType") == "interactiveSeq" \
                and not any(c.get("presetClass") for c in seq.iter(f"{{{_P}}}cTn")):
            seq.getparent().remove(seq)
    bld = timing.find("p:bldLst", _NS)
    if bld is not None and not len(bld):
        timing.remove(bld)
    if next(timing.iter(f"{{{_P}}}spTgt"), None) is None:
        sld.remove(timing)          # nothing animated any more
    return gone


def retarget_animation(sld, old: str, new: str) -> int:
    """Point the animations of shape `old` at shape `new` (a picture swapped for another)."""
    timing = sld.find("p:timing", _NS)
    if timing is None:
        return 0
    n = 0
    for el in timing.iter():
        if el.get("spid") == old and (el.tag == f"{{{_P}}}spTgt" or el.tag.rsplit("}", 1)[-1] in _BUILD):
            el.set("spid", new)
            n += 1
    return n


def retarget_connectors(sld, old: str, new: str) -> int:
    """Attach the connector ends on shape `old` to shape `new` instead."""
    ends = [e for e in sld.iter(f"{{{_A}}}stCxn", f"{{{_A}}}endCxn") if e.get("id") == old]
    for e in ends:
        e.set("id", new)
    return len(ends)


def detach_connectors(sld, ids: set[str]) -> int:
    """Let go of the connector ends attached to these shapes: the line stays where it is drawn.
    Left attached, an end names a shape that is gone, and the next shape given that id (a new
    shape takes the highest id plus one) would pull the line over to itself."""
    n = 0
    for end in list(sld.iter(f"{{{_A}}}stCxn", f"{{{_A}}}endCxn")):
        if end.get("id") in ids:
            end.getparent().remove(end)
            n += 1
    return n


def remove_shape(slide, shape) -> int:
    """Remove a shape, its animations and the connector ends attached to it; returns how many
    animations went with it."""
    el = shape._element
    ids = shape_ids(el)
    el.getparent().remove(el)
    loose = detach_connectors(slide._element, ids)
    if loose:
        print(f"[pptx_edit] {loose} connector end(s) attached to it now stay where they are drawn")
    return drop_animation(slide._element, ids)


# -- picture ---------------------------------------------------------------------------------

def _fit(img: Path, l: int, t: int, w: int, h: int) -> tuple[int, int, int, int]:
    """The largest box of the picture's proportions inside l,t,w,h, centred."""
    from PIL import Image
    with Image.open(img) as im:
        pw, ph = im.size
    scale = min(w / pw, h / ph)
    nw, nh = int(pw * scale), int(ph * scale)
    return l + (w - nw) // 2, t + (h - nh) // 2, nw, nh


def _swap_image(slide, pic, img: Path) -> str:
    """Put a new image into an existing picture, keeping everything else about it. When the new
    image has other proportions than the old, it is cropped (evenly, from the middle) to the
    proportions the picture shows, so it is not stretched. Returns what was done to the crop."""
    from PIL import Image
    if img.suffix.lower() == ".svg":
        raise EditError("an SVG picture cannot be swapped in here; save it as PNG first")
    blip = pic._element.find(".//a:blip", _NS)
    if blip is None:
        raise EditError("the picture holds no image to swap; use --refit")
    # Office keeps an SVG beside its PNG stand-in (a:extLst/a:ext/asvg:svgBlip) and shows the SVG:
    # left there, the old drawing would still be what the slide shows
    svg_rids = []
    for ext in list(blip.iter(f"{{{_A}}}ext")):
        svg = next((c for c in ext if c.tag.rsplit("}", 1)[-1] == "svgBlip"), None)
        if svg is not None:
            svg_rids.append(svg.get("{%s}embed" % _NS["r"]))
            ext.getparent().remove(ext)
    lst = blip.find("a:extLst", _NS)
    if lst is not None and not len(lst):
        blip.remove(lst)
    rid_attr = "{%s}embed" % _NS["r"]
    old_rid = blip.get(rid_attr)
    old_part = slide.part.rels[old_rid].target_part if old_rid in slide.part.rels else None
    _, new_rid = slide.part.get_or_add_image_part(str(img))
    blip.set(rid_attr, new_rid)
    with Image.open(img) as im:
        nw, nh = im.size
    src = pic._element.find(".//a:srcRect", _NS)
    crop = {k: int(src.get(k, "0")) / 100000 if src is not None else 0.0 for k in "ltrb"}
    old_ratio = None
    if old_part is not None:
        try:
            import io
            with Image.open(io.BytesIO(old_part.blob)) as im:
                old_ratio = im.size[0] / im.size[1]
        except Exception:
            pass
    new_ratio = nw / nh
    if old_ratio and abs(new_ratio / old_ratio - 1) < 0.01:
        note = "its crop kept" if any(crop.values()) else ""
    else:
        # the shown part of the new image gets the proportions of the picture's box
        box_ratio = pic.width / pic.height
        if new_ratio > box_ratio:
            side = (1 - box_ratio / new_ratio) / 2
            crop = {"l": side, "r": side, "t": 0.0, "b": 0.0}
        else:
            side = (1 - new_ratio / box_ratio) / 2
            crop = {"l": 0.0, "r": 0.0, "t": side, "b": side}
        fill = pic._element.find(".//p:blipFill", _NS)
        if src is None:
            src = fill.makeelement(f"{{{_A}}}srcRect", {})
            blip.addnext(src)
        for k in "ltrb":
            if crop[k] > 0.0005:
                src.set(k, str(round(crop[k] * 100000)))
            elif k in src.attrib:
                del src.attrib[k]
        cut = max(crop.values()) * 2
        note = (f"the new image has other proportions, so {cut:.0%} of its "
                f"{'width' if crop['l'] else 'height'} is cropped evenly to fill the box" if cut > 0.001 else "")
    for rid in [old_rid, *svg_rids]:
        if rid and rid != new_rid and rid in slide.part.rels and f'"{rid}"' not in slide.part.blob.decode("utf-8"):
            slide.part.drop_rel(rid)
    if svg_rids:
        note = "its SVG version was taken out, so the new image is what shows" + (f"; {note}" if note else "")
    return note


def cmd_picture(prs, a) -> bool:
    (n,) = slide_numbers(str(a.slide), len(prs.slides))
    slide = prs.slides[n - 1]
    img = Path(a.image)
    if not img.exists():
        raise EditError(f"picture not found: {img}")
    if a.replace and not getattr(a, "refit", False):
        pic = find_shape(slide, a.replace)
        if pic._element.tag.rsplit("}", 1)[-1] != "pic":
            raise EditError(f"--replace wants a picture; shape {pic.shape_id} is not one")
        note = _swap_image(slide, pic, img)
        print(f"[pptx_edit] slide {n}: picture {pic.shape_id} {pic.name!r} now shows {img.name}; its box, rotation, "
              "outline, effects, alt text, link and animations are kept" + (f"; {note}" if note else "")
              + " (--refit to fit the new picture in the box instead)")
        if pic._element.find(".//p:cNvPr", _NS).get("descr"):
            print("[pptx_edit] its alt text was kept: change it if the new picture shows something else")
        return True
    old = None
    if a.box:
        vals = [float(x) for x in a.box.split(",")]
        if len(vals) != 4:
            raise EditError("--box wants left,top,width,height in cm")
        l, t, w, h = (int(v * EMU_CM) for v in vals)
    else:
        target = find_shape(slide, a.into or a.replace)
        l, t, w, h = target.left, target.top, target.width, target.height
        if a.replace:
            if target._element.tag.rsplit("}", 1)[-1] != "pic":
                raise EditError(f"--replace wants a picture; shape {target.shape_id} is not one")
            old = target
        elif target.is_placeholder and not (target.has_text_frame and target.text_frame.text.strip()):
            old = target           # an empty placeholder makes room for the picture
    fl, ft, fw, fh = _fit(img, l, t, w, h)
    pic = slide.shapes.add_picture(str(img), fl, ft, fw, fh)
    if old is not None:
        if a.replace:
            # the same shape to the reader: its name, alt text and click action carry over
            src_nv, dst_nv = old._element.find(".//p:cNvPr", _NS), pic._element.find(".//p:cNvPr", _NS)
            for k in ("name", "descr", "title"):
                if src_nv.get(k) is not None:
                    dst_nv.set(k, src_nv.get(k))
            for child in src_nv:
                dst_nv.append(copy.deepcopy(child))
        old_blip = old._element.find(".//a:blip", _NS)
        old._element.addprevious(pic._element)          # keep its place in the stacking order
        old_id = old._element.find(".//p:cNvPr", _NS).get("id")
        new_id = pic._element.find(".//p:cNvPr", _NS).get("id")
        if a.replace:
            # the new picture is the old one to the reader: it keeps its animations
            kept = retarget_animation(slide._element, old_id, new_id)
            retarget_connectors(slide._element, old_id, new_id)
            old._element.getparent().remove(old._element)
            if kept:
                print(f"[pptx_edit] its {kept} animation reference(s) now point at the new picture")
        else:
            gone = remove_shape(slide, old)
            if gone:
                print(f"[pptx_edit] the placeholder's {gone} animation(s) were removed with it")
        rid = old_blip.get("{%s}embed" % _NS["r"]) if old_blip is not None else None
        # the old picture's file leaves the deck unless another shape still shows it
        if rid and f'"{rid}"' not in slide.part.blob.decode("utf-8"):
            slide.part.rels.pop(rid)
    print(f"[pptx_edit] slide {n}: picture {img.name} placed at "
          f"{fl / EMU_CM:.1f},{ft / EMU_CM:.1f} cm, {fw / EMU_CM:.1f} x {fh / EMU_CM:.1f} cm (proportions kept)")
    return True


# -- fit -------------------------------------------------------------------------------------

_FIT_PS = r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$p = $null
try {
  $p = $app.Presentations.Open($env:OFFICE_SRC, $false, $false, $false)
  $sh = $null
  function Find($shapes) { foreach ($s in $shapes) { if ($s.Id -eq [int]$env:OFFICE_ID) { return $s }; if ($s.Type -eq 6) { $r = Find $s.GroupItems; if ($r) { return $r } } } }
  $sh = Find $p.Slides([int]$env:OFFICE_SLIDE).Shapes
  $tf = $sh.TextFrame2
  $min = [double]$env:OFFICE_MIN
  $room = $sh.Height - $tf.MarginTop - $tf.MarginBottom
  $tf.AutoSize = 0
  for ($k = 0; $k -lt 40 -and $tf.TextRange.BoundHeight -gt $room + 1; $k++) {
    $done = $true
    foreach ($run in $tf.TextRange.Runs()) { if ($run.Font.Size -gt $min) { $run.Font.Size = [math]::Max($min, $run.Font.Size - 1); $done = $false } }
    if ($done) { break }
  }
  'FIT ' + $tf.TextRange.BoundHeight + ' ' + $room
  $p.SaveAs($env:OFFICE_OUT)
} finally {
  if ($p) { $p.Close() }
  if ($env:OFFICE_USER_HAS_IT -ne '1') { $app.Quit() }   # never the user's own PowerPoint
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
  # every slide and shape handed out holds PowerPoint open until collected
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
"""


def fit_with_powerpoint(src: Path, out: Path, slide: int, shape_id: int, min_size: float) -> str:
    """PowerPoint lowers each run's size a point at a time until the text fits (or every run
    is at min_size) and saves; '' on success, else the reason."""
    env = {"OFFICE_SRC": str(src.resolve()), "OFFICE_OUT": str(out.resolve()), "OFFICE_SLIDE": str(slide),
           "OFFICE_ID": str(shape_id), "OFFICE_MIN": str(min_size)}
    text, timed_out = _office.run(_FIT_PS, "POWERPNT", env)
    if timed_out:
        return "PowerPoint did not answer in time; it was stopped"
    m = re.search(r"^FIT (\S+) (\S+)", text, re.M)
    if not m or not out.exists():
        err = [ln.strip() for ln in text.splitlines() if ln.strip()]
        return "PowerPoint could not fit the text: " + (err[0][:200] if err else "no output")
    need, room = float(m[1]), float(m[2])
    print(f"[pptx_edit] text now needs {need:.0f} pt of {room:.0f} pt (measured by PowerPoint)"
          + ("" if need <= room + 1 else f"; still too long at {min_size:g} pt: shorten the text or enlarge the box"))
    return ""


def fit_by_estimate(prs, n: int, sh, min_size: float) -> None:
    import pptx_check as pc
    item = pc.Item(n, sh.shape_id, sh.name, "text",
                   pc.Box(sh.left / EMU_PT, sh.top / EMU_PT, sh.width / EMU_PT, sh.height / EMU_PT))
    item._shape = sh
    body = sh.text_frame._txBody.find("a:bodyPr", _NS)
    norm = body.find("a:normAutofit", _NS) if body is not None else None
    pc.estimate(item)
    if item.need_h <= item.room_h:
        print(f"[pptx_edit] the text already fits: about {item.need_h:.0f} pt of {item.room_h:.0f} pt (estimated)"
              + (" with the box's own shrink setting, which is kept" if norm is not None and norm.get("fontScale") else "")
              + "; nothing changed")
        return
    if norm is not None and norm.get("fontScale"):
        # the box already shows its text smaller: start from the sizes it shows, not the stored ones
        from pptx.util import Pt
        scale = int(norm.get("fontScale")) / 100000
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                size = (r.font.size.pt if r.font.size else None) or pc._style_size(sh, pc.level_of(p)) or 18.0
                r.font.size = Pt(round(size * scale * 2) / 2)
        for k in ("fontScale", "lnSpcReduction"):
            norm.attrib.pop(k, None)
    for _ in range(40):
        pc.estimate(item)
        if item.need_h <= item.room_h:
            break
        changed = False
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                size = (r.font.size.pt if r.font.size else None) or pc._style_size(sh, pc.level_of(p)) or 18.0
                if size > min_size:
                    from pptx.util import Pt
                    r.font.size = Pt(max(min_size, size - 1))
                    changed = True
        if not changed:
            break
    for el in body.findall("a:spAutoFit", _NS) + body.findall("a:normAutofit", _NS):
        body.remove(el)
    pc.estimate(item)                        # measured again as saved, without the autofit settings
    print(f"[pptx_edit] text now needs about {item.need_h:.0f} pt of {item.room_h:.0f} pt (estimated, no PowerPoint)"
          + ("" if item.need_h <= item.room_h else f"; still too long at {min_size:g} pt: shorten the text or enlarge the box"))


# -- main ------------------------------------------------------------------------------------

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--out", type=Path, help="write here instead of changing the file in place")
    ap.add_argument("--no-backup", action="store_true")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("list", help="slides, layouts and shapes with ids and positions")
    p.add_argument("--slides")
    p = sub.add_parser("duplicate", help="copy a slide (pictures, charts and SmartArt included)")
    p.add_argument("slide", type=int)
    p.add_argument("--to", type=int, help="position of the copy (default: right after it)")
    p = sub.add_parser("delete", help="delete slides, e.g. 5 or 5,7-8")
    p.add_argument("slides")
    p = sub.add_parser("move", help="move a slide to another position")
    p.add_argument("slide", type=int)
    p.add_argument("--to", type=int, required=True)
    p = sub.add_parser("text", help="replace a shape's text, keeping the template's formatting")
    p.add_argument("slide", type=int)
    p.add_argument("--shape", required=True)
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument("--text", help=r"lines separated by \n; two leading spaces per bullet level")
    g.add_argument("--file", dest="text_file", help="UTF-8 text file, one paragraph per line")
    p.add_argument("--markup", action="store_true",
                   help="read **bold**, *italic*, [text](https://...) and a leading '1. ' as numbering")
    p.add_argument("--plain", action="store_true",
                   help="each line one paragraph exactly as given: blank lines and leading spaces kept, no levels")
    p = sub.add_parser("picture", help="place a picture, proportions kept")
    p.add_argument("slide", type=int)
    p.add_argument("image")
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument("--into", help="fit inside this shape's box (an empty placeholder is replaced)")
    g.add_argument("--box", help="left,top,width,height in cm")
    g.add_argument("--replace", help="swap this picture's image for the new one: its box, crop, rotation, "
                   "outline and effects stay, and the image is cropped to the box if its proportions differ")
    p.add_argument("--refit", action="store_true",
                   help="with --replace: fit the new picture inside the old box at its own proportions instead, "
                        "without the old crop, rotation or outline")
    p = sub.add_parser("fit", help="shrink a shape's text until it fits its box")
    p.add_argument("slide", type=int)
    p.add_argument("--shape", required=True)
    p.add_argument("--min-size", type=float, default=10.0, help="never below this size in pt (default 10)")
    p.add_argument("--engine", choices=["auto", "office", "estimate"], default="auto")
    p = sub.add_parser("chart", help="show or replace a chart's categories, series and values")
    p.add_argument("slide", type=int)
    p.add_argument("--shape", required=True)
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument("--show", action="store_true", help="print the current data as CSV")
    g.add_argument("--data", help="CSV/TSV: corner,series... then category,values...")
    p = sub.add_parser("table", help="fill a table from CSV/TSV, adding or removing rows at the bottom")
    p.add_argument("slide", type=int)
    p.add_argument("--shape", required=True)
    p.add_argument("--data", required=True)
    p.add_argument("--keep-header", action="store_true", help="the file holds only the rows below the header")
    a = ap.parse_args(argv)

    if not a.file.exists():
        sys.exit(f"[pptx_edit] file not found: {a.file}")
    from pptx import Presentation
    prs = Presentation(a.file)
    before = integrity(prs)
    target = a.out or a.file
    try:
        if a.cmd == "fit":
            (n,) = slide_numbers(str(a.slide), len(prs.slides))
            sh = find_shape(prs.slides[n - 1], a.shape)
            if not sh.has_text_frame:
                raise EditError(f"shape {sh.shape_id} holds no text")
            if a.engine != "estimate" and _office.available():
                _backup(a, target)
                why = fit_with_powerpoint(a.file, target, n, sh.shape_id, a.min_size)
                if not why:
                    print(f"[pptx_edit] wrote {target}; check it with pptx_check.py")
                    return 0
                print(f"[pptx_edit] {why}; estimating instead")
            fit_by_estimate(prs, n, sh, a.min_size)
            changed = True
        else:
            changed = {"list": cmd_list, "duplicate": cmd_duplicate, "delete": cmd_delete, "move": cmd_move,
                       "text": cmd_text, "picture": cmd_picture, "chart": cmd_chart,
                       "table": cmd_table}[a.cmd](prs, a)
    except EditError as e:
        sys.exit(f"[pptx_edit] {e}")
    if not changed:
        return 0
    if sync_sections(prs):
        print("[pptx_edit] sections updated to follow the slides")
    renumber_slides(prs)
    broken = new_problems(prs, before)
    if broken:
        sys.exit("[pptx_edit] not written: the edit would leave the deck broken inside: " + "; ".join(broken))
    _backup(a, target)
    prs.save(target)
    print(f"[pptx_edit] wrote {target}; check it with pptx_check.py")
    return 0


def _backup(a, target: Path) -> None:
    if target.resolve() == a.file.resolve() and not a.no_backup:
        bak = a.file.with_suffix(a.file.suffix + ".bak")
        if not bak.exists() or bak.stat().st_mtime < a.file.stat().st_mtime:
            shutil.copyfile(a.file, bak)
            print(f"[pptx_edit] backup: {bak}")


if __name__ == "__main__":
    sys.exit(main())
