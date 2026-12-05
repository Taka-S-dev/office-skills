#!/usr/bin/env python3
"""Build and edit a PowerPoint deck freely, without the traps python-pptx leaves open.

Three ways in, all doing the same operations:

1. Python: import it in your own script and combine the operations as you like.

       import sys; sys.path.insert(0, "<skill>/scripts")
       from deck import Deck
       d = Deck("template.pptx", clear=True)          # clear: drop the template's sample slides
       d.add_slide(title="売上の推移", body="前年比 12% 増\\n  新規顧客が牽引", picture="chart.png")
       d.insert_from("other.pptx", slides="2-3")       # slides of another deck, its pictures and charts too
       d.place(2, "Title 1", top=1.0)                  # cm
       d.style(2, "ph:1", size=20, color="C00000")
       d.notes(2, "ここで前年比を強調する")
       d.save("out.pptx")
       d.check(render="png/")                          # what overflows or overlaps; pictures to look at

   d.prs is the python-pptx Presentation and d.slide(n) a slide, for anything not covered here.

2. JSON: a list of steps, each the name of a Deck method and its arguments.

       deck.py apply deck.pptx steps.json [--out new.pptx]
       [{"op": "add_slide", "title": "まとめ", "body": "一つ目\\n二つ目", "at": 3},
        {"op": "delete", "slides": "5"},
        {"op": "place", "slide": 2, "shape": "4", "box": [2, 4, 12, 7]}]

3. Markdown: an outline becomes slides in the template's own layouts.

       deck.py build template.pptx outline.md --out new.pptx

       # 会議資料の題名                 -> title slide; the lines under it are the subtitle
       ## スライドの題                   -> a slide; "- " lines are bullets (two spaces per level)
       ![](figure.png)                  -> a picture beside the text, or filling the slide alone
       | 列 | 列 |                      -> a table
       > 話すこと                        -> speaker notes
       <!-- layout: セクション見出し -->   -> this layout instead of the one chosen

`layouts deck.pptx` lists the template's layouts and what each is used for. Shapes are picked
by id, exact name, "title" or "ph:N"; positions and sizes are in cm. Every build, apply and save
should be followed by check(): python-pptx never lays text out, so only the check shows text that
spills out of its box or over a picture.
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from types import SimpleNamespace

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

sys.path.insert(0, str(Path(__file__).parent))
import pptx_edit as pe  # noqa: E402
from pptx_edit import EMU_CM, EditError, _NS, find_shape, slide_numbers  # noqa: E402

_SKIP_REL = ("/slideLayout", "/notesSlide", "/comments", "/slide")   # handled separately or dropped


def _cm(v) -> int:
    return int(round(float(v) * EMU_CM))


def _text(body) -> str:
    return "\n".join(body) if isinstance(body, (list, tuple)) else str(body)


def layout_kind(layout) -> str:
    """title_slide, title_only, content, two_content, section, blank or other, from the
    placeholders the layout has (names differ by template and language)."""
    from pptx.enum.shapes import PP_PLACEHOLDER as P
    types = [ph.placeholder_format.type for ph in layout.placeholders]
    content = [t for t in types if t in (P.BODY, P.OBJECT, P.PICTURE, P.CHART, P.TABLE, P.ORG_CHART, P.MEDIA_CLIP)]
    titled = P.TITLE in types
    if P.CENTER_TITLE in types:
        return "title_slide"
    if titled and not content:
        return "title_only"
    if titled and len(content) == 1:
        ph = next(p for p in layout.placeholders if p.placeholder_format.type == content[0])
        h = layout.part.package.presentation_part.presentation.slide_height
        return "section" if content[0] == P.BODY and ph.height is not None and ph.height < h * 0.25 else "content"
    if titled and len(content) == 2:
        return "two_content"
    if not titled and not content:
        return "blank"
    return "other"


class Deck:
    def __init__(self, path, clear: bool = False):
        from pptx import Presentation
        self.path = Path(path)
        if not self.path.exists():
            raise EditError(f"file not found: {self.path}")
        self.prs = Presentation(self.path)
        if clear and len(self.prs.slides):
            lst = self.prs.slides._sldIdLst
            for el in list(lst):
                lst.remove(el)
                self.prs.part.drop_rel(el.get("{%s}id" % _NS["r"]))
            print(f"[deck] template slides removed; layouts kept: {', '.join(l.name for l in self.prs.slide_layouts)}")

    # -- looking -----------------------------------------------------------------------------

    def slide(self, n: int):
        (n,) = slide_numbers(str(n), len(self.prs.slides))
        return self.prs.slides[n - 1]

    def shape(self, n: int, sel):
        return find_shape(self.slide(n), str(sel))

    def layouts(self) -> list[dict]:
        out = []
        for i, l in enumerate(self.prs.slide_layouts):
            out.append({"index": i, "name": l.name, "kind": layout_kind(l),
                        "placeholders": [f"ph:{p.placeholder_format.idx} {p.placeholder_format.type}".replace("PP_PLACEHOLDER_TYPE.", "")
                                         .split(" (")[0] for p in l.placeholders]})
        return out

    def shapes(self, n: int) -> list[dict]:
        out = []
        for sh in self.slide(n).shapes:
            out.append({"id": sh.shape_id, "name": sh.name, "placeholder": sh.placeholder_format.idx if sh.is_placeholder else None,
                        "box_cm": [round(v / EMU_CM, 2) for v in (sh.left or 0, sh.top or 0, sh.width or 0, sh.height or 0)],
                        "text": sh.text_frame.text if sh.has_text_frame else None})
        return out

    def layout(self, which):
        """A layout by exact name, case-insensitive name, kind (see layout_kind) or index."""
        ls = list(self.prs.slide_layouts)
        if isinstance(which, int):
            return ls[which]
        for test in (lambda l: l.name == which, lambda l: l.name.casefold() == str(which).casefold(),
                     lambda l: layout_kind(l) == which):
            hit = next((l for l in ls if test(l)), None)
            if hit is not None:
                return hit
        if which == "two_content":
            return None
        if which in ("title_only", "section", "content"):
            return self.layout("content") if which != "content" else ls[min(1, len(ls) - 1)]
        raise EditError(f"no layout {which!r}; layouts: {[(l.name, layout_kind(l)) for l in ls]}")

    # -- slides ------------------------------------------------------------------------------

    def add_slide(self, title=None, body=None, layout="auto", at=None, subtitle=None, picture=None,
                  table=None, notes=None, keep_empty: bool = False) -> int:
        """A new slide in one of the deck's layouts, filled. body: lines, two spaces of indent
        per bullet level. picture: beside the text, or filling the content area alone. table:
        rows (lists of cell texts, the first row the header). Returns its number."""
        if layout == "auto":
            if subtitle is not None and body is None and picture is None and table is None:
                layout = "title_slide"
            elif picture and body:
                layout = "two_content" if self.layout("two_content") is not None else "content"
            elif body or picture or table:
                layout = "content"
            else:
                layout = "title_only"
        lay = self.layout(layout)
        if lay is None:
            lay = self.layout("content")
        slide = self.prs.slides.add_slide(lay)
        n = len(self.prs.slides)
        from pptx.enum.shapes import PP_PLACEHOLDER as P
        title_ph = next((p for p in slide.placeholders if p.placeholder_format.type in (P.TITLE, P.CENTER_TITLE)), None)
        content = sorted((p for p in slide.placeholders
                          if p.placeholder_format.type in (P.BODY, P.OBJECT, P.SUBTITLE, P.PICTURE, P.TABLE, P.CHART)),
                         key=lambda p: (p.left or 0, p.top or 0))
        used = set()
        if title is not None and title_ph is not None:
            title_ph.text_frame.text = str(title)
            used.add(title_ph.placeholder_format.idx)
        elif title is not None:
            print(f"[deck] layout {lay.name!r} has no title; the title {title!r} was not placed")
        text = subtitle if subtitle is not None else body
        text_ph = next((p for p in content if p.placeholder_format.type in (P.SUBTITLE, P.BODY, P.OBJECT)), None)
        if text is not None and text_ph is not None:
            self._fill(n, text_ph, _text(text))
            used.add(text_ph.placeholder_format.idx)
        free = [p for p in content if p.placeholder_format.idx not in used]
        gap = _cm(0.3)

        def take_area(vertical: bool):
            """The box for a picture or table: a free placeholder (removed), else part of the text's box."""
            nonlocal free
            if free:
                ph, free = free[0], free[1:]
                used.add(ph.placeholder_format.idx)
                box = (ph.left, ph.top, ph.width, ph.height)
                ph._element.getparent().remove(ph._element)
                return box
            if text is not None and text_ph is not None:
                l, t, w, h = text_ph.left, text_ph.top, text_ph.width, text_ph.height
                if vertical:      # a table goes under the text
                    text_ph.height = int(h * 0.35)
                    return (l, t + text_ph.height + gap, w, h - text_ph.height - gap)
                text_ph.width = w // 2 - gap   # a picture goes to the right of the text
                return (l + w // 2 + gap, t, w - w // 2 - gap, h)
            top = (title_ph.top + title_ph.height + gap) if title_ph is not None else _cm(1.5)
            return (_cm(1.5), top, self.prs.slide_width - _cm(3), self.prs.slide_height - top - _cm(1.5))

        if picture:
            self.picture(n, picture, box=[v / EMU_CM for v in take_area(False)])
        if table:
            self.add_table(n, table, box=[v / EMU_CM for v in take_area(True)])
        if not keep_empty:
            for p in list(slide.placeholders):
                if p.placeholder_format.idx not in used and p.placeholder_format.type not in (P.TITLE, P.CENTER_TITLE) \
                        and not (p.has_text_frame and p.text_frame.text.strip()):
                    p._element.getparent().remove(p._element)
        if notes:
            self.notes(n, notes)
        if at is not None:
            pe._move(self.prs, n, int(at))
            n = int(at)
        print(f"[deck] slide {n} added (layout {lay.name!r})")
        return n

    def duplicate(self, slide: int, to=None) -> None:
        pe.cmd_duplicate(self.prs, SimpleNamespace(slide=slide, to=to))

    def delete(self, slides) -> None:
        pe.cmd_delete(self.prs, SimpleNamespace(slides=str(slides)))

    def move(self, slide: int, to: int) -> None:
        pe.cmd_move(self.prs, SimpleNamespace(slide=slide, to=to))

    def insert_from(self, path, slides=None, at=None, fit: bool = True) -> list[int]:
        """Copy slides of another deck in (pictures, charts, SmartArt and media come along).
        Each lands on this deck's layout of the same name, else of the same kind, so it takes this
        deck's theme. A deck of another size is scaled to fit and centred (fit=False: as is)."""
        from pptx import Presentation
        src = Presentation(path)
        nums = slide_numbers(str(slides), len(src.slides)) if slides else list(range(1, len(src.slides) + 1))
        pkg = self.prs.part.package
        sw, sh_ = src.slide_width, src.slide_height
        dw, dh = self.prs.slide_width, self.prs.slide_height
        scale = min(dw / sw, dh / sh_) if fit and (sw, sh_) != (dw, dh) else 1.0
        dx, dy = (dw - sw * scale) / 2, (dh - sh_ * scale) / 2
        done: dict = {}
        added, msgs = [], []
        for n in nums:
            s = src.slides[n - 1]
            lay = self._match_layout(s.slide_layout)
            new = self.prs.slides.add_slide(lay)
            part = new.part
            part._element = copy.deepcopy(s.part._element)
            part.__dict__.pop("slide", None)   # the Slide object made earlier still holds the old XML
            part.rels._rels.clear()
            dropped = 0
            for rId, rel in list(s.part.rels.items()):
                if rel.reltype.endswith("/slideLayout"):
                    pe._set_rel(part, rId, rel.reltype, lay.part, False)
                elif rel.is_external:
                    pe._set_rel(part, rId, rel.reltype, rel.target_ref, True)
                elif rel.reltype.endswith(_SKIP_REL):
                    if rel.reltype.endswith("/slide"):   # a link to a slide of the other deck
                        for link in part._element.iter("{%s}hlinkClick" % _NS["a"]):
                            if link.get("{%s}id" % _NS["r"]) == rId:
                                link.getparent().remove(link)
                                dropped += 1
                else:
                    pe._set_rel(part, rId, rel.reltype, _copy_tree(rel.target_part, pkg, done), False)
            if scale != 1.0:
                _scale_shapes(part._element, scale, dx, dy)
            added.append(len(self.prs.slides))
            note = f"layout {lay.name!r}" + ("" if lay.name == s.slide_layout.name else f" for {s.slide_layout.name!r}")
            msgs.append((n, note + (f"; {dropped} link(s) to its other slides removed" if dropped else "")))
        if scale != 1.0:
            print(f"[deck] {Path(path).name} has another slide size: shapes scaled by {scale:.2f} and centred; "
                  "text sizes are unchanged, so check the result")
        if at is not None:
            for k, num in enumerate(added):
                pe._move(self.prs, num, int(at) + k)
            added = [int(at) + k for k in range(len(added))]
        for to, (n, note) in zip(added, msgs):
            print(f"[deck] slide {n} of {Path(path).name} is now slide {to} ({note})")
        return added

    def _match_layout(self, src_layout):
        ls = list(self.prs.slide_layouts)
        return (next((l for l in ls if l.name == src_layout.name), None)
                or next((l for l in ls if layout_kind(l) == layout_kind(src_layout)), None)
                or self.layout("content"))

    # -- shapes ------------------------------------------------------------------------------

    def _fill(self, n: int, sh, text: str) -> None:
        pe.cmd_text(self.prs, SimpleNamespace(slide=n, shape=str(sh.shape_id), text=text, text_file=None))

    def text(self, slide: int, shape, text) -> None:
        """Set a shape's text in the template's formatting; two spaces of indent per level."""
        self._fill(slide, self.shape(slide, shape), _text(text))

    def picture(self, slide: int, image, into=None, box=None, replace=None) -> None:
        """Place a picture inside a shape's box (an empty placeholder makes room), inside a box
        [left, top, width, height] in cm, or in place of a picture; proportions kept."""
        pe.cmd_picture(self.prs, SimpleNamespace(slide=slide, image=str(image), into=None if into is None else str(into),
                                                 box=",".join(map(str, box)) if box else None,
                                                 replace=None if replace is None else str(replace)))

    def table(self, slide: int, shape, rows, keep_header: bool = False) -> None:
        """Fill an existing table, adding or removing rows at the bottom."""
        with tempfile.NamedTemporaryFile("w", suffix=".csv", delete=False, encoding="utf-8", newline="") as f:
            import csv
            csv.writer(f).writerows(rows)
        try:
            pe.cmd_table(self.prs, SimpleNamespace(slide=slide, shape=str(shape), data=f.name, keep_header=keep_header))
        finally:
            Path(f.name).unlink()

    def add_table(self, slide: int, rows, box=None, size=None) -> None:
        """A new table in the deck's table style; box in cm (default: the slide's content area).
        The first row is the header. Font size follows the row count unless size is given."""
        from pptx.util import Pt
        rows = [[str(c) for c in r] for r in rows]
        if not rows:
            raise EditError("no rows")
        ncols = max(len(r) for r in rows)
        l, t, w, h = (_cm(v) for v in box) if box else (_cm(1.5), _cm(4), self.prs.slide_width - _cm(3), self.prs.slide_height - _cm(5.5))
        size = size or (14 if len(rows) <= 8 else 12 if len(rows) <= 12 else 10)
        row_h = int(Pt(size * 2.0))
        frame = self.slide(slide).shapes.add_table(len(rows), ncols, l, t, w, row_h * len(rows))
        tbl = frame.table
        for r, values in enumerate(rows):
            tbl.rows[r].height = row_h
            for c in range(ncols):
                cell = tbl.cell(r, c)
                cell.text = values[c] if c < len(values) else ""
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(size)
        print(f"[deck] slide {slide}: table of {len(rows)} x {ncols} added at {l / EMU_CM:.1f},{t / EMU_CM:.1f} cm ({size} pt)")

    def chart(self, slide: int, shape, rows) -> None:
        """Replace a chart's data: rows[0] = corner + series names, then category + values."""
        with tempfile.NamedTemporaryFile("w", suffix=".csv", delete=False, encoding="utf-8", newline="") as f:
            import csv
            csv.writer(f).writerows(rows)
        try:
            pe.cmd_chart(self.prs, SimpleNamespace(slide=slide, shape=str(shape), data=f.name, show=False))
        finally:
            Path(f.name).unlink()

    def add_text(self, slide: int, text, box, size=None, bold=None, color=None, align=None) -> int:
        """A text box at box [left, top, width, height] in cm; returns its shape id."""
        from pptx.enum.text import PP_ALIGN
        tb = self.slide(slide).shapes.add_textbox(*(_cm(v) for v in box))
        tf = tb.text_frame
        tf.word_wrap = True
        lines = _text(text).split("\n")
        tf.text = lines[0]
        for line in lines[1:]:
            tf.add_paragraph().text = line
        if align:
            for p in tf.paragraphs:
                p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        self.style(slide, str(tb.shape_id), size=size, bold=bold, color=color)
        return tb.shape_id

    def notes(self, slide: int, text) -> None:
        self.slide(slide).notes_slide.notes_text_frame.text = _text(text)

    def place(self, slide: int, shape, box=None, left=None, top=None, width=None, height=None) -> None:
        """Move or resize a shape: box [left, top, width, height] or any of them, in cm."""
        sh = self.shape(slide, shape)
        if box:
            left, top, width, height = box
        # a placeholder inherits its box from the layout; write all four, or the unset ones become 0
        now = {"left": sh.left, "top": sh.top, "width": sh.width, "height": sh.height}
        for attr, v in (("left", left), ("top", top), ("width", width), ("height", height)):
            if v is not None:
                now[attr] = _cm(v)
        for attr, v in now.items():
            setattr(sh, attr, v)
        print(f"[deck] slide {slide}, shape {sh.shape_id} {sh.name!r} at "
              f"{sh.left / EMU_CM:.1f},{sh.top / EMU_CM:.1f} cm, {sh.width / EMU_CM:.1f} x {sh.height / EMU_CM:.1f} cm")

    def style(self, slide: int, shape, size=None, bold=None, color=None, font=None) -> None:
        """Font size (pt), bold, colour ("RRGGBB") and typeface (Latin and Japanese) of every run
        in a shape, table cells included."""
        from pptx.dml.color import RGBColor
        from pptx.util import Pt
        sh = shape if not isinstance(shape, (str, int)) else self.shape(slide, shape)
        frames = [sh.text_frame] if sh.has_text_frame else []
        if getattr(sh, "has_table", False) and sh.has_table:
            frames = [c.text_frame for r in sh.table.rows for c in r.cells]
        for tf in frames:
            for p in tf.paragraphs:
                for r in p.runs:
                    if size is not None:
                        r.font.size = Pt(float(size))
                    if bold is not None:
                        r.font.bold = bool(bold)
                    if color:
                        r.font.color.rgb = RGBColor.from_string(str(color).lstrip("#").upper())
                    if font:
                        r.font.name = font
                        rpr = r._r.get_or_add_rPr()
                        ea = rpr.find("a:ea", _NS)
                        if ea is None:
                            ea = rpr.makeelement("{%s}ea" % _NS["a"], {})
                            rpr.append(ea)
                        ea.set("typeface", font)

    def remove(self, slide: int, shape) -> None:
        sh = self.shape(slide, shape)
        sh._element.getparent().remove(sh._element)
        print(f"[deck] slide {slide}: shape {sh.shape_id} {sh.name!r} removed")

    def fit(self, slide: int, shape, min_size: float = 10) -> None:
        """Lower the font size of a shape's text until it fits (estimated; pptx_edit.py fit
        measures with PowerPoint)."""
        pe.fit_by_estimate(self.prs, slide, self.shape(slide, shape), min_size)

    # -- result ------------------------------------------------------------------------------

    def save(self, out=None, backup: bool = True) -> Path:
        target = Path(out) if out else self.path
        if target.resolve() == self.path.resolve() and backup:
            bak = self.path.with_suffix(self.path.suffix + ".bak")
            if not bak.exists():
                shutil.copyfile(self.path, bak)
                print(f"[deck] backup: {bak}")
        try:
            self.prs.save(target)
        except PermissionError:
            raise EditError(f"cannot write {target}: it is open in PowerPoint or read-only")
        print(f"[deck] wrote {target} ({len(self.prs.slides)} slides)")
        return target

    def check(self, slides=None, render=None, engine: str = "auto"):
        """Save to a temporary copy and run pptx_check on it: text that does not fit, shapes
        drawn over each other, shapes off the slide. render: a folder for a PNG per slide
        (needs PowerPoint) to look at. Prints the report and returns it."""
        import pptx_check as pc
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td) / (self.path.stem + "_check.pptx")
            self.prs.save(tmp)
            rep = pc.check(tmp, pc.parse_slides(str(slides)) if slides else None, engine,
                           Path(render) if render else None)
            print(pc.to_markdown(tmp, rep))
        return rep


def _copy_tree(part, package, done: dict):
    """A part from another deck, with everything it points to, as new parts of this one."""
    if id(part) in done:
        return done[id(part)]
    tmpl = re.sub(r"\d*(\.\w+)$", r"%d\1", str(part.partname))
    new = type(part).load(package.next_partname(tmpl), part.content_type, package, part.blob)
    done[id(part)] = new
    for rId, rel in list(part.rels.items()):
        if rel.is_external:
            pe._set_rel(new, rId, rel.reltype, rel.target_ref, True)
        else:
            pe._set_rel(new, rId, rel.reltype, _copy_tree(rel.target_part, package, done), False)
    return new


def _scale_shapes(sld, scale: float, dx: float, dy: float) -> None:
    """Top-level shapes only: a group's children are placed in the group's own coordinates."""
    tree = sld.find(".//p:cSld/p:spTree", _NS)
    for sh in tree:
        xfrm = sh.find("p:spPr/a:xfrm", _NS)
        if xfrm is None:
            xfrm = sh.find("p:xfrm", _NS) if sh.find("p:xfrm", _NS) is not None else sh.find("p:grpSpPr/a:xfrm", _NS)
        if xfrm is None:
            continue
        off, ext = xfrm.find("a:off", _NS), xfrm.find("a:ext", _NS)
        if off is not None:
            off.set("x", str(int(int(off.get("x")) * scale + dx)))
            off.set("y", str(int(int(off.get("y")) * scale + dy)))
        if ext is not None:
            ext.set("cx", str(int(int(ext.get("cx")) * scale)))
            ext.set("cy", str(int(int(ext.get("cy")) * scale)))


# -- Markdown outline ------------------------------------------------------------------------

def parse_outline(md: str, base: Path) -> list[dict]:
    slides, cur = [], None
    for raw in md.splitlines():
        line = raw.rstrip()
        m = re.match(r"^(#{1,2})\s+(.*)$", line)
        if m:
            cur = {"title": m[2].strip(), "level": len(m[1]), "body": [], "picture": None, "table": [],
                   "notes": [], "layout": None}
            slides.append(cur)
            continue
        if cur is None or not line.strip() or re.fullmatch(r"-{3,}", line.strip()):
            continue
        lm = re.match(r"^<!--\s*layout:\s*(.+?)\s*-->$", line.strip())
        if lm:
            cur["layout"] = lm[1]
            continue
        im = re.match(r"^!\[[^\]]*\]\(([^)]+)\)$", line.strip())
        if im:
            p = Path(im[1])
            cur["picture"] = str(p if p.is_absolute() else base / p)
            continue
        if line.strip().startswith("|"):
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                cur["table"].append(cells)
            continue
        if line.lstrip().startswith(">"):
            cur["notes"].append(line.lstrip()[1:].strip())
            continue
        bm = re.match(r"^(\s*)(?:[-*+]|\d+[.)])\s+(.*)$", line)
        if bm:
            indent = len(bm[1].replace("\t", "  "))
            level = indent // 2 if indent % 4 or indent == 0 else indent // 4 if "    " in bm[1] else indent // 2
            cur["body"].append("  " * min(level, 4) + bm[2])
        else:
            cur["body"].append(line.strip())
    return slides


def build(template: Path, outline: Path, out: Path, keep_slides: bool = False) -> Deck:
    d = Deck(template, clear=not keep_slides)
    for i, s in enumerate(parse_outline(outline.read_text(encoding="utf-8"), outline.parent)):
        body = "\n".join(s["body"]) or None
        if s["level"] == 1:
            layout = s["layout"] or ("title_slide" if i == 0 else "section")
            d.add_slide(title=s["title"], subtitle=body, layout=layout, notes="\n".join(s["notes"]) or None)
        else:
            d.add_slide(title=s["title"], body=body, picture=s["picture"], table=s["table"] or None,
                        layout=s["layout"] or "auto", notes="\n".join(s["notes"]) or None)
    d.save(out)
    return d


# -- CLI -------------------------------------------------------------------------------------

OPS = ("add_slide", "duplicate", "delete", "move", "insert_from", "text", "picture", "table", "add_table",
       "chart", "add_text", "notes", "place", "style", "remove", "fit")


def apply(d: Deck, steps: list[dict]) -> None:
    for i, step in enumerate(steps, start=1):
        step = dict(step)
        op = step.pop("op", None)
        if op not in OPS:
            raise EditError(f"step {i}: unknown op {op!r}; ops: {', '.join(OPS)}")
        try:
            getattr(d, op)(**step)
        except TypeError as e:
            raise EditError(f"step {i} ({op}): {e}")
        except EditError as e:
            raise EditError(f"step {i} ({op}): {e}")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("layouts", help="the deck's layouts, their kind and placeholders")
    p.add_argument("file", type=Path)
    p = sub.add_parser("apply", help="apply a JSON list of steps")
    p.add_argument("file", type=Path)
    p.add_argument("steps", type=Path)
    p.add_argument("--out", type=Path)
    p.add_argument("--no-check", action="store_true")
    p.add_argument("--render", type=Path, help="write a PNG per slide here (needs PowerPoint)")
    p = sub.add_parser("build", help="slides from a Markdown outline in the template's layouts")
    p.add_argument("template", type=Path)
    p.add_argument("outline", type=Path)
    p.add_argument("--out", type=Path, required=True)
    p.add_argument("--keep-slides", action="store_true", help="append after the template's own slides")
    p.add_argument("--no-check", action="store_true")
    p.add_argument("--render", type=Path, help="write a PNG per slide here (needs PowerPoint)")
    a = ap.parse_args(argv)
    try:
        if a.cmd == "layouts":
            d = Deck(a.file)
            for l in d.layouts():
                print(f"{l['index']:2d} {l['name']!r} [{l['kind']}] {', '.join(l['placeholders'])}")
            return 0
        if a.cmd == "apply":
            d = Deck(a.file)
            apply(d, json.loads(a.steps.read_text(encoding="utf-8")))
            d.save(a.out)
        else:
            d = build(a.template, a.outline, a.out, a.keep_slides)
    except EditError as e:
        sys.exit(f"[deck] {e}")
    if not a.no_check:
        rep = d.check(render=a.render)
        return 1 if rep.problems else 0
    return 0


if __name__ == "__main__":
    sys.exit(main())
