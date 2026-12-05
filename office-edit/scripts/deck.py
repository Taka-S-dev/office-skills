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
       ## スライドの題                   -> a slide; "- " lines are bullets (two spaces per level),
                                           "1. " numbered; **太字**, *斜体*, [文字](https://...) links
       ![](figure.png)                  -> a picture beside the text, or filling the slide alone
       | 列 | 列 |                      -> a table
       <!-- chart: column -->           -> the table below it as a chart (bar, line, pie, ...)
       > 話すこと                        -> speaker notes
       <!-- layout: セクション見出し -->   -> this layout instead of the one chosen

Helpers for working in a loop: `inspect deck.pptx` maps every slide (shapes, font sizes, problems,
the largest empty area, the theme's colours and fonts); `render deck.pptx --out png/` writes one
numbered sheet of all slides to look at in a single picture, and with `--before old.pptx` a
before/after picture per slide. Put new things at box="free" and colour them "accent1".."accent6".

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
from pptx_edit import (EMU_CM, EditError, _NS, find_shape, renumber_slides, section_list, slide_numbers,  # noqa: E402
                       sync_sections)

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
        self._setup(Presentation(self.path), clear)

    SIZES = {"16:9": (33.867, 19.05), "4:3": (25.4, 19.05), "16:10": (30.48, 19.05), "a4": (27.517, 19.05)}

    @classmethod
    def new(cls, path, size="16:9") -> "Deck":
        """A deck with no template: python-pptx's plain one, set to `size` ("16:9", "4:3",
        "16:10", "a4" or (width, height) in cm), its layouts' placeholders stretched to the new
        width. `path` is where save() writes; nothing is written before. Use the user's template
        whenever there is one: this is for when there is none."""
        from pptx import Presentation
        if isinstance(size, str):
            if size.lower() not in cls.SIZES:
                raise EditError(f"size {size!r}: give one of {', '.join(cls.SIZES)} or (width, height) in cm")
            size = cls.SIZES[size.lower()]
        prs = Presentation()
        sx = _cm(size[0]) / prs.slide_width
        sy = _cm(size[1]) / prs.slide_height
        prs.slide_width, prs.slide_height = _cm(size[0]), _cm(size[1])
        for el in [prs.slide_master._element] + [lay._element for lay in prs.slide_layouts]:
            _stretch(el, sx, sy)
        d = cls.__new__(cls)
        d.path = Path(path)
        d._setup(prs, False)
        print(f"[deck] new deck, {size[0]:g} x {size[1]:g} cm, saved to {d.path} by save()")
        return d

    def _setup(self, prs, clear: bool) -> None:
        self.prs = prs
        self._saved = None
        self._footers = _footer_models(self.prs)   # read before any slide is removed
        if clear and len(self.prs.slides):
            lst = self.prs.slides._sldIdLst
            for el in list(lst):
                lst.remove(el)
                self.prs.part.drop_rel(el.get("{%s}id" % _NS["r"]))
            names = ", ".join(l.name.replace(chr(10), " ") for l in self.prs.slide_layouts)
            print(f"[deck] template slides removed; layouts kept: {names}")
            lst = section_list(self.prs)
            if lst is not None:                 # the template's sections were for its own slides
                ext = lst.getparent()
                ext.getparent().remove(ext)
        self._integrity = pe.integrity(self.prs)   # problems the deck already has are not ours to refuse
        self._depth = 0

    def _snapshot(self) -> bytes:
        """The deck as it is now, to go back to when a change fails."""
        import io
        renumber_slides(self.prs)
        buf = io.BytesIO()
        self.prs.save(buf)
        return buf.getvalue()

    def _restore(self, snap: bytes) -> None:
        import io
        from pptx import Presentation
        self.prs = Presentation(io.BytesIO(snap))
        self.__dict__.pop("_designs", None)      # parts copied in belong to the copy thrown away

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

    def add_slide(self, title=None, body=None, layout="auto", at=None, subtitle=None, picture=None, alt=None,
                  table=None, notes=None, keep_empty: bool = False, chart=None, chart_type: str = "column",
                  markup: bool = True, plain: bool = False) -> int:
        """A new slide in one of the deck's layouts, filled. body: lines, two spaces of indent
        per bullet level. picture: beside the text, or filling the content area alone. table:
        rows (lists of cell texts, the first row the header). markup=False keeps * as written (code);
        plain=True also keeps blank lines and leading spaces, no bullet levels. Returns its number."""
        if layout == "auto":
            if subtitle is not None and body is None and picture is None and table is None:
                layout = "title_slide"
            elif (picture or chart) and body:
                layout = "two_content" if self.layout("two_content") is not None else "content"
            elif body or picture or table or chart:
                layout = "content"
            else:
                layout = "title_only"
        lay = self.layout(layout)
        if lay is None:
            lay = self.layout("content")
        from pptx.enum.shapes import PP_PLACEHOLDER as P
        kinds = {p.placeholder_format.type for p in lay.placeholders}
        lost = [what for what, value, places in (
            ("title", title, (P.TITLE, P.CENTER_TITLE)),
            ("subtitle" if subtitle is not None else "body", subtitle if subtitle is not None else body,
             (P.SUBTITLE, P.BODY, P.OBJECT))) if value is not None and not kinds & set(places)]
        if lost:
            raise EditError(f"layout {lay.name!r} has no place for the {' and the '.join(lost)}; nothing was added. "
                            "Pick a layout that has one (layouts() lists them), or add the slide without it "
                            "and put the text in a text box with add_text")
        slide = self.prs.slides.add_slide(lay)
        n = len(self.prs.slides)
        title_ph = next((p for p in slide.placeholders if p.placeholder_format.type in (P.TITLE, P.CENTER_TITLE)), None)
        content = sorted((p for p in slide.placeholders
                          if p.placeholder_format.type in (P.BODY, P.OBJECT, P.SUBTITLE, P.PICTURE, P.TABLE, P.CHART)),
                         key=lambda p: (p.left or 0, p.top or 0))
        used = set()
        if title is not None and title_ph is not None:
            title_ph.text_frame.text = str(title)
            used.add(title_ph.placeholder_format.idx)
        text = subtitle if subtitle is not None else body
        text_ph = next((p for p in content if p.placeholder_format.type in (P.SUBTITLE, P.BODY, P.OBJECT)), None)
        if text is not None and text_ph is not None:
            self._fill(n, text_ph, _text(text), markup, plain)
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
                pe.remove_shape(slide, ph)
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
            self.picture(n, picture, box=[v / EMU_CM for v in take_area(False)], alt=alt)
        if table:
            self.add_table(n, table, box=[v / EMU_CM for v in take_area(True)])
        if chart:
            self.add_chart(n, chart, kind=chart_type, box=[v / EMU_CM for v in take_area(False)])
        if not keep_empty:
            for p in list(slide.placeholders):
                if p.placeholder_format.idx not in used and p.placeholder_format.type not in (P.TITLE, P.CENTER_TITLE) \
                        and not (p.has_text_frame and p.text_frame.text.strip()):
                    pe.remove_shape(slide, p)
        added = _add_footers(slide, self._footers.get("title" if layout_kind(lay) == "title_slide" else "other", {}))
        if notes:
            self.notes(n, notes)
        if at is not None:
            pe._move(self.prs, n, int(at))
            n = int(at)
        sync_sections(self.prs)                  # a new slide joins the section it sits in
        print(f"[deck] slide {n} added (layout {lay.name!r})" + (f"; {', '.join(added)} as on the other slides" if added else ""))
        if title:
            self._same_title(n, str(title))
        return n

    def _same_title(self, n: int, title: str) -> None:
        """Say when another slide has this title: an added slide that repeats a topic the deck
        already covers is the usual way a deck ends up saying a thing twice."""
        from pptx_story import CONTINUED, norm
        key = norm(CONTINUED.sub("", title))
        if not key:
            return
        for k, sl in enumerate(self.prs.slides, start=1):
            other = sl.shapes.title.text_frame.text if k != n and sl.shapes.title is not None else ""
            if other and norm(CONTINUED.sub("", other)) == key and not (CONTINUED.search(title) or CONTINUED.search(other)):
                print(f"[deck] note: slide {k} already has the title {other!r}. If it covers the same topic, change "
                      f"that slide instead (text({k}, ...)) and delete this one; if both are meant, give them titles "
                      "that tell them apart")
                return

    def duplicate(self, slide: int, to=None) -> None:
        pe.cmd_duplicate(self.prs, SimpleNamespace(slide=slide, to=to))
        sync_sections(self.prs)

    def delete(self, slides) -> None:
        pe.cmd_delete(self.prs, SimpleNamespace(slides=str(slides)))
        sync_sections(self.prs)

    def move(self, slide: int, to: int) -> None:
        pe.cmd_move(self.prs, SimpleNamespace(slide=slide, to=to))
        sync_sections(self.prs)

    def insert_from(self, path, slides=None, at=None, fit: bool = True, keep_design: bool = False) -> list[int]:
        """Copy slides of another deck in (pictures, charts, SmartArt and media come along).
        Each lands on this deck's layout of the same name, else of the same kind, so it takes this
        deck's theme. keep_design=True keeps the other deck's look instead: its slide master,
        the layouts these slides use and its theme come along (PowerPoint's "keep source
        formatting"). A deck of another size is scaled to fit and centred (fit=False: as is)."""
        from pptx import Presentation
        src = Presentation(path)
        nums = slide_numbers(str(slides), len(src.slides)) if slides else list(range(1, len(src.slides) + 1))
        pkg = self.prs.part.package
        sw, sh_ = src.slide_width, src.slide_height
        dw, dh = self.prs.slide_width, self.prs.slide_height
        moved = fit and (sw, sh_) != (dw, dh)
        scale = min(dw / sw, dh / sh_) if moved else 1.0
        # centred even when the scale stays 1 (a 10 x 10 cm slide in a 20 x 10 cm deck)
        dx, dy = ((dw - sw * scale) / 2, (dh - sh_ * scale) / 2) if moved else (0, 0)
        done: dict = {}
        added, msgs = [], []
        cache = self.__dict__.setdefault("_designs", {})
        used_layouts = set()
        for n in nums:
            s = src.slides[n - 1]
            if keep_design:
                key = (str(Path(path).resolve()), str(s.slide_layout.part.partname))
                if key not in cache:
                    cache[key] = _copy_tree(s.slide_layout.part, pkg, done)
                lay = cache[key].slide_layout
                used_layouts.add(id(cache[key]))
            else:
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
                        for link in list(part._element.iter(*(f"{{{_NS['a']}}}{t}" for t in pe._LINKS))):
                            if link.get("{%s}id" % _NS["r"]) == rId:
                                link.getparent().remove(link)
                                dropped += 1
                else:
                    pe._set_rel(part, rId, rel.reltype, _copy_tree(rel.target_part, pkg, done), False)
            if moved:
                _scale_shapes(part._element, scale, dx, dy)
            pe.copy_notes(s, part.slide)
            added.append(len(self.prs.slides))
            note = (f"its own design, layout {lay.name!r}" if keep_design else
                    f"layout {lay.name!r}" + ("" if lay.name == s.slide_layout.name else f" for {s.slide_layout.name!r}"))
            msgs.append((n, note + (f"; {dropped} link(s) to its other slides removed" if dropped else "")))
        if keep_design:
            for part in list(done.values()):
                if getattr(part, "content_type", "").endswith("slideMaster+xml"):
                    self._register_master(part, used_layouts, scale, dx, dy)
        if moved:
            print(f"[deck] {Path(path).name} has another slide size: shapes scaled by {scale:.2f} and centred; "
                  "text sizes are unchanged, so check the result")
        if at is not None:
            for k, num in enumerate(added):
                pe._move(self.prs, num, int(at) + k)
            added = [int(at) + k for k in range(len(added))]
        for to, (n, note) in zip(added, msgs):
            print(f"[deck] slide {n} of {Path(path).name} is now slide {to} ({note})")
        sync_sections(self.prs)
        return added

    def paste_shapes(self, slide: int, path, from_slide: int = 1, shapes=None, box=None, into=None,
                     scale_text: bool = True) -> list[int]:
        """Copy shapes from a slide of another deck onto a slide of this one: a drawn diagram, a
        block of a figure, a logo. Pictures, charts and links come along, shape ids are made
        unique, and connectors stay attached to the shapes they join. shapes: ids or names on
        that slide (default: every shape but the placeholders). box [left, top, width, height] in
        cm, "free", or into=shape: the shapes are scaled together to fit it, proportions kept and
        centred, and their text sizes follow (scale_text=False keeps them). Without a box they
        keep their place, scaled if the slide sizes differ. Colours and fonts given as theme
        colours and fonts take this deck's theme. Returns the ids of the pasted shapes."""
        from pptx import Presentation
        src = Presentation(path)
        name = Path(path).name
        if not 1 <= int(from_slide) <= len(src.slides):
            raise EditError(f"{name} has {len(src.slides)} slide(s), no slide {from_slide}")
        s = src.slides[int(from_slide) - 1]
        if shapes is None:
            picked = [sh for sh in s.shapes if not sh.is_placeholder]
        else:
            wanted = [str(w).strip() for w in (shapes if isinstance(shapes, (list, tuple)) else str(shapes).split(","))]
            picked = []
            for w in wanted:
                hit = [sh for sh in s.shapes if str(sh.shape_id) == w or sh.name == w]
                if not hit:
                    raise EditError(f"slide {from_slide} of {name} has no shape {w!r}; "
                                    f"shapes: {', '.join(f'{sh.shape_id} {sh.name!r}' for sh in s.shapes)}")
                if hit[0].is_placeholder:
                    raise EditError(f"shape {w!r} is a placeholder: its text belongs to that slide's layout; "
                                    "set the text with text() instead")
                picked.append(hit[0])
            chosen = {id(p._element) for p in picked}
            picked = [sh for sh in s.shapes if id(sh._element) in chosen]      # keep the stacking order
        if not picked:
            raise EditError(f"slide {from_slide} of {name} has no shapes to paste besides placeholders")

        # where they go: one scale for all, so a diagram keeps its proportions
        l0 = min(sh.left for sh in picked)
        t0 = min(sh.top for sh in picked)
        w0 = max(sh.left + sh.width for sh in picked) - l0 or 1
        h0 = max(sh.top + sh.height for sh in picked) - t0 or 1
        target = None
        if into is not None:
            holder = self.shape(slide, into)
            target = (holder.left, holder.top, holder.width, holder.height)
            if holder.is_placeholder and not (holder.has_text_frame and holder.text_frame.text.strip()):
                holder._element.getparent().remove(holder._element)    # an empty placeholder makes room
        elif box is not None:
            if box == "free":
                box = self.free_area(slide)
            target = tuple(_cm(v) for v in box)
        if target:
            bl, bt, bw, bh = target
            scale = min(bw / w0, bh / h0)
            dx, dy = bl + (bw - w0 * scale) / 2 - l0 * scale, bt + (bh - h0 * scale) / 2 - t0 * scale
        else:
            sw, sh_ = src.slide_width, src.slide_height
            dw, dh = self.prs.slide_width, self.prs.slide_height
            scale = min(dw / sw, dh / sh_) if (sw, sh_) != (dw, dh) else 1.0
            dx, dy = (dw - sw * scale) / 2, (dh - sh_ * scale) / 2

        dest = self.slide(slide)
        part, pkg = dest.part, self.prs.part.package
        tree = dest.shapes._spTree
        P, A, R = _NS["p"], _NS["a"], _NS["r"]
        next_id = max([int(e.get("id")) for e in tree.iter(f"{{{P}}}cNvPr")] + [1]) + 1
        done: dict = {}
        ids: dict = {}
        copies, dropped = [], 0
        for sh in picked:
            el = copy.deepcopy(sh._element)
            for c in el.iter(f"{{{P}}}cNvPr"):
                ids[c.get("id")] = str(next_id)
                c.set("id", str(next_id))
                next_id += 1
            for node in list(el.iter()):
                for key, val in list(node.attrib.items()):
                    if not key.startswith(f"{{{R}}}") or val not in s.part.rels:
                        continue
                    rel = s.part.rels[val]
                    if rel.is_external:
                        node.set(key, part.relate_to(rel.target_ref, rel.reltype, is_external=True))
                    elif rel.reltype.endswith("/slide"):            # a link to a slide of the other deck
                        node.getparent().remove(node)
                        dropped += 1
                    else:
                        node.set(key, part.relate_to(_copy_tree(rel.target_part, pkg, done), rel.reltype))
            xfrm = _xfrm_of(el)
            if xfrm is not None and xfrm.find("a:off", _NS) is not None:
                off, ext = xfrm.find("a:off", _NS), xfrm.find("a:ext", _NS)
                off.set("x", str(int(round(int(off.get("x")) * scale + dx))))
                off.set("y", str(int(round(int(off.get("y")) * scale + dy))))
                ext.set("cx", str(int(round(int(ext.get("cx")) * scale))))
                ext.set("cy", str(int(round(int(ext.get("cy")) * scale))))
            if scale_text and abs(scale - 1) > 0.01:
                for tag in ("rPr", "defRPr", "endParaRPr"):
                    for r in el.iter(f"{{{A}}}{tag}"):
                        if r.get("sz"):
                            r.set("sz", str(max(100, int(round(int(r.get("sz")) * scale / 50)) * 50)))
                # the space around and between lines shrinks with the text, or a scaled-down box
                # keeps full-size margins and its smaller text no longer fits
                for body in el.iter(f"{{{A}}}bodyPr"):
                    for side, default in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720)):
                        body.set(side, str(int(round(int(body.get(side, default)) * scale))))
                for pts in el.iter(f"{{{A}}}spcPts"):
                    pts.set("val", str(int(round(int(pts.get("val")) * scale))))
            copies.append(el)
        for el in copies:                    # connectors follow the shapes they join, or let go
            for tag in ("stCxn", "endCxn"):
                for c in list(el.iter(f"{{{A}}}{tag}")):
                    if c.get("id") in ids:
                        c.set("id", ids[c.get("id")])
                    else:
                        c.getparent().remove(c)
            tree.append(el)
        new_ids = [int(el.find(".//p:cNvPr", _NS).get("id")) for el in copies]
        note = f"scaled by {scale:.2f}" + (", text sizes too" if scale_text and abs(scale - 1) > 0.01 else "")
        print(f"[deck] slide {slide}: {len(copies)} shape(s) pasted from slide {from_slide} of {name} ({note})"
              + (f"; {dropped} link(s) to its other slides removed" if dropped else ""))
        return new_ids

    def _register_master(self, master, used_layouts: set, scale: float, dx: float, dy: float) -> None:
        """Add a slide master copied from another deck: keep only the layouts the copied slides
        use, give it and its layouts ids no other master or layout has, list it in the
        presentation, and scale its and its layouts' shapes like the slides."""
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        P, R = _NS["p"], _NS["r"]
        mel = master._element
        lst = mel.find("p:sldLayoutIdLst", _NS)
        kept = []
        for lid in list(lst) if lst is not None else []:
            rid = lid.get(f"{{{R}}}id")
            target = master.rels[rid].target_part if rid in master.rels else None
            if target is None or id(target) not in used_layouts:
                lst.remove(lid)
                master.rels.pop(rid)
            else:
                kept.append((lid, target))
        pres = self.prs.part._element
        ids = [int(e.get("id")) for e in pres.iter(f"{{{P}}}sldMasterId")]
        for m in self.prs.slide_masters:
            ids += [int(e.get("id")) for e in m._element.iter(f"{{{P}}}sldLayoutId")]
        nxt = max(ids + [2147483647]) + 1
        rid = self.prs.part.relate_to(master, RT.SLIDE_MASTER)
        mlst = pres.find("p:sldMasterIdLst", _NS)
        el = mlst.makeelement(f"{{{P}}}sldMasterId", {"id": str(nxt), f"{{{R}}}id": rid})
        mlst.append(el)
        for k, (lid, _) in enumerate(kept, start=1):
            lid.set("id", str(nxt + k))
        if scale != 1.0 or dx or dy:
            _scale_shapes(mel, scale, dx, dy)
            for _, layout in kept:
                _scale_shapes(layout._element, scale, dx, dy)
        print(f"[deck] design copied in: slide master with {len(kept)} layout(s)")

    def _match_layout(self, src_layout):
        ls = list(self.prs.slide_layouts)
        return (next((l for l in ls if l.name == src_layout.name), None)
                or next((l for l in ls if layout_kind(l) == layout_kind(src_layout)), None)
                or self.layout("content"))

    # -- shapes ------------------------------------------------------------------------------

    def _fill(self, n: int, sh, text: str, markup: bool = True, plain: bool = False) -> None:
        pe.cmd_text(self.prs, SimpleNamespace(slide=n, shape=str(sh.shape_id), text=text, text_file=None,
                                              markup=markup, literal=True, plain=plain))

    def text(self, slide: int, shape, text, markup: bool = True, plain: bool = False) -> None:
        """Set a shape's text in the template's formatting; two spaces of indent per level.
        **bold**, *italic*, [text](https://...) and a leading "1. " (numbering) are read as
        formatting unless markup=False. The string is taken as it is ("\\n" stays a backslash and
        an n). plain=True: each line one paragraph exactly as given, blank lines and leading
        spaces kept, no levels and no markup, so the shape reads back as the string given."""
        self._fill(slide, self.shape(slide, shape), _text(text), markup, plain)

    def picture(self, slide: int, image, into=None, box=None, replace=None, alt=None, refit: bool = False) -> None:
        """Place a picture inside a shape's box (an empty placeholder makes room) or inside a box
        [left, top, width, height] in cm, proportions kept; or swap the image of picture
        `replace`, keeping its box, crop, rotation, outline and effects (the new image is cropped
        to the box if its proportions differ; refit=True fits it in the box at its own
        proportions instead). alt: the text a screen reader speaks for it (代替テキスト)."""
        if box == "free":
            box = self.free_area(slide)
        sl = self.slide(slide)
        before = {sh.shape_id for sh in sl.shapes}
        pe.cmd_picture(self.prs, SimpleNamespace(slide=slide, image=str(image), into=None if into is None else str(into),
                                                 box=",".join(map(str, box)) if box else None,
                                                 replace=None if replace is None else str(replace),
                                                 refit=refit))
        if alt:
            new = [sh for sh in sl.shapes if sh.shape_id not in before] or \
                ([self.shape(slide, replace)] if replace is not None and not refit else [])
            for sh in new:
                sh._element.find(".//p:cNvPr", _NS).set("descr", str(alt))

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
        The first row is the header. The font size is the largest of 14, 12 and 10 pt whose rows
        fit the box's height (fewer sizes for many rows) unless size is given; a table that does
        not fit even at 10 pt is placed and said to run below the box."""
        from pptx.util import Pt
        rows = [[str(c) for c in r] for r in rows]
        if not rows:
            raise EditError("no rows")
        if box == "free":
            box = self.free_area(slide)
        ncols = max(len(r) for r in rows)
        l, t, w, h = (_cm(v) for v in box) if box else (_cm(1.5), _cm(4), self.prs.slide_width - _cm(3), self.prs.slide_height - _cm(5.5))
        # the box's height is a limit: the largest size whose rows fit in it, never below 10 pt
        fits = [s for s in (14, 12, 10) if len(rows) * int(Pt(s * 2.0)) <= h]
        given = size is not None
        size = size or min(14 if len(rows) <= 8 else 12 if len(rows) <= 12 else 10, fits[0] if fits else 10)
        row_h = int(Pt(size * 2.0))
        if row_h * len(rows) > h:
            print(f"[deck] slide {slide}: the table's {len(rows)} rows need {row_h * len(rows) / EMU_CM:.1f} cm at {size} pt"
                  f"{'' if given else ' (the smallest size used)'}, the box is {h / EMU_CM:.1f} cm high, so the table "
                  "runs below it: give a taller box, split the rows over two slides (repeat the header row), "
                  "or pass a smaller size")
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

    def add_chart(self, slide: int, rows, kind: str = "column", box="free", title=None,
                  number_format=None, legend=None, labels=None, x_title=None, y_title=None,
                  gridlines=None, legend_position="bottom") -> int:
        """A chart PowerPoint can edit (its data opens in Excel), in the deck's theme colours.
        rows: the corner cell and series names, then one row per category ("月,売上,利益" /
        "4月,120,30"). kind: column, bar, stacked, stacked_bar, line, pie, doughnut, area.
        A legend shows when there is more than one series (or for a pie); a pie shows percentages.
        legend / labels: True or False to choose; legend_position: "bottom", "right", "top", "left".
        x_title, y_title: the axis titles; gridlines: False removes the value axis's lines.
        Returns the chart's shape id."""
        from pptx.chart.data import CategoryChartData
        from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
        from pptx.util import Pt
        kinds = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
                 "stacked": XL_CHART_TYPE.COLUMN_STACKED, "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
                 "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE,
                 "doughnut": XL_CHART_TYPE.DOUGHNUT, "area": XL_CHART_TYPE.AREA}
        if kind not in kinds:
            raise EditError(f"chart kind {kind!r}: choose from {', '.join(kinds)}")
        rows = [[str(c) for c in r] for r in rows]
        if len(rows) < 2 or len(rows[0]) < 2:
            raise EditError("a chart needs a header row (corner, series names) and at least one category row")
        head, body = rows[0], rows[1:]
        data = CategoryChartData(number_format=number_format or "General")
        data.categories = [r[0] for r in body]
        for j, name in enumerate(head[1:], start=1):
            data.add_series(name, [pe._number(r[j] if j < len(r) else "", f"row {i} column {j + 1}")
                                   for i, r in enumerate(body, start=2)])
        if box == "free":
            box = self.free_area(slide)
        l, t, w, h = (_cm(v) for v in box)
        frame = self.slide(slide).shapes.add_chart(kinds[kind], l, t, w, h, data)
        chart = frame.chart
        chart.font.size = Pt(12)
        if any(_JA.search(c) for r in rows for c in r) or (title and _JA.search(str(title))):
            # without a Japanese language and typeface, PowerPoint draws some kanji (回) as boxes
            rpr = chart._chartSpace.find(".//c:txPr//a:defRPr", {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
                                                                 "a": _NS["a"]})
            rpr.set("lang", "ja-JP")
            face = self.theme()["fonts"]["body"]["east_asian"]
            face = "Yu Gothic" if not face or face == "Office default" else face   # what Japanese Office uses then
            ea = rpr.makeelement(f"{{{_NS['a']}}}ea", {"typeface": face})
            pe._insert_in_order(rpr, ea, pe._RPR_ORDER)
        series_n = len(head) - 1
        show_legend = legend if legend is not None else (series_n > 1 or kind in ("pie", "doughnut"))
        chart.has_legend = bool(show_legend)
        if show_legend:
            places = {"bottom": XL_LEGEND_POSITION.BOTTOM, "right": XL_LEGEND_POSITION.RIGHT,
                      "top": XL_LEGEND_POSITION.TOP, "left": XL_LEGEND_POSITION.LEFT}
            if legend_position not in places:
                raise EditError(f"legend_position {legend_position!r}: choose from {', '.join(places)}")
            chart.legend.position = places[legend_position]
            chart.legend.include_in_layout = False
        if kind not in ("pie", "doughnut"):
            for axis, name in ((chart.category_axis, x_title), (chart.value_axis, y_title)):
                if name:
                    axis.has_title = True
                    axis.axis_title.text_frame.text = str(name)
            if gridlines is not None:
                chart.value_axis.has_major_gridlines = bool(gridlines)
        elif x_title or y_title or gridlines is not None:
            raise EditError("a pie or doughnut chart has no axes: leave out x_title, y_title and gridlines")
        if title:
            chart.has_title = True
            chart.chart_title.text_frame.text = str(title)
        else:
            chart.has_title = False
        if labels if labels is not None else kind in ("pie", "doughnut"):
            plot = chart.plots[0]
            plot.has_data_labels = True
            dl = plot.data_labels
            if kind in ("pie", "doughnut"):
                dl.show_percentage, dl.show_value, dl.number_format, dl.number_format_is_linked = True, False, "0%", False
                if kind == "pie":
                    dl.position = XL_LABEL_POSITION.OUTSIDE_END
            else:
                dl.show_value = True
        print(f"[deck] slide {slide}: {kind} chart of {series_n} series x {len(body)} categories at "
              f"{l / EMU_CM:.1f},{t / EMU_CM:.1f} cm")
        return frame.shape_id

    def add_text(self, slide: int, text, box, size=None, bold=None, color=None, align=None, font=None,
                 margin=None, anchor=None, line_spacing=None, east_asian=None) -> int:
        """A text box at box [left, top, width, height] in cm; returns its shape id. font: the
        typeface (see style(): a Latin-only font leaves Japanese alone; east_asian sets the Japanese
        one); margin: the inner margin in cm, one number or [left, top,
        right, bottom] (0 lines the text up with the box's edge, as a title's left edge);
        anchor: "top", "middle" or "bottom"; line_spacing: a multiple such as 1.2. Japanese text
        is marked as Japanese, so PowerPoint keeps 、 and 。 off the start of a line."""
        _text_box_args(align, anchor)
        if box == "free":
            box = self.free_area(slide)
        tb = self.slide(slide).shapes.add_textbox(*(_cm(v) for v in box))
        tf = tb.text_frame
        tf.word_wrap = True
        lines = _text(text).split("\n")
        tf.text = lines[0]
        for line in lines[1:]:
            tf.add_paragraph().text = line
        _format_text(tf, align=align, margin=margin, anchor=anchor, line_spacing=line_spacing)
        self.style(slide, str(tb.shape_id), size=size, bold=bold, color=color, font=font, east_asian=east_asian)
        return tb.shape_id

    def add_shape(self, slide: int, kind: str, box, fill="light2", line=None, line_width=1.0, text=None,
                  size=None, bold=None, color="dark1", font=None, align="center", anchor="middle", margin=None,
                  east_asian=None) -> int:
        """A shape drawn without the theme's shadow: kind "rect", "round" (rounded corners),
        "oval", "diamond", "triangle", "chevron", "arrow" (a block arrow pointing right) or
        "callout". fill and line: a theme colour name ("accent1", "light2"), "RRGGBB", or None
        for none; line_width in pt. text inside it, centred unless told. Returns its shape id."""
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Pt
        kinds = {"rect": MSO_SHAPE.RECTANGLE, "round": MSO_SHAPE.ROUNDED_RECTANGLE, "oval": MSO_SHAPE.OVAL,
                 "diamond": MSO_SHAPE.DIAMOND, "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE, "chevron": MSO_SHAPE.CHEVRON,
                 "arrow": MSO_SHAPE.RIGHT_ARROW, "callout": MSO_SHAPE.RECTANGULAR_CALLOUT}
        if kind not in kinds:
            raise EditError(f"shape kind {kind!r}: choose from {', '.join(kinds)}")
        _text_box_args(align, anchor)
        if box == "free":
            box = self.free_area(slide)
        sh = self.slide(slide).shapes.add_shape(kinds[kind], *(_cm(v) for v in box))
        _plain_style(sh)
        if fill:
            sh.fill.solid()
            _set_color(sh.fill.fore_color, fill)
        else:
            sh.fill.background()
        if line:
            _set_color(sh.line.color, line)
            sh.line.width = Pt(float(line_width))
        else:
            sh.line.fill.background()
        if text is not None:
            tf = sh.text_frame
            tf.word_wrap = True
            lines = _text(text).split("\n")
            tf.text = lines[0]
            for ln in lines[1:]:
                tf.add_paragraph().text = ln
            _format_text(tf, align=align, margin=margin, anchor=anchor)
            self.style(slide, str(sh.shape_id), size=size, bold=bold, color=color, font=font, east_asian=east_asian)
        print(f"[deck] slide {slide}: {kind} {sh.shape_id} at {box[0]:g},{box[1]:g} cm, {box[2]:g} x {box[3]:g} cm")
        return sh.shape_id

    def add_line(self, slide: int, start, end, color="dark1", width=1.5, arrow="end", dash=None) -> int:
        """A straight line from start to end, each (x, y) in cm or a shape (id or name): a shape
        end is attached to the middle of the shape's side that faces the other end, so the line
        follows the shape when it moves. arrow: "end", "start", "both" or None. dash: None,
        "dash" or "dot". Drawn without the theme's shadow. Returns its shape id."""
        from pptx.enum.shapes import MSO_CONNECTOR
        from pptx.util import Pt
        if arrow not in ("end", "start", "both", None):
            raise EditError(f"arrow {arrow!r}: give 'end', 'start', 'both' or None")
        if dash not in (None, "dash", "dot"):
            raise EditError(f"dash {dash!r}: give None, 'dash' or 'dot'")
        sl = self.slide(slide)

        def centre(p):
            if isinstance(p, (list, tuple)):
                return None, (_cm(p[0]), _cm(p[1]))
            sh = self.shape(slide, p)
            return sh, (sh.left + sh.width / 2, sh.top + sh.height / 2)
        a_sh, a_mid = centre(start)
        b_sh, b_mid = centre(end)

        def side(sh, toward):
            """The connection site (0 top, 1 left, 2 bottom, 3 right) of a shape facing a point."""
            cx, cy = sh.left + sh.width / 2, sh.top + sh.height / 2
            dx, dy = (toward[0] - cx) / max(sh.width, 1), (toward[1] - cy) / max(sh.height, 1)
            if abs(dx) >= abs(dy):
                return (3, (sh.left + sh.width, cy)) if dx > 0 else (1, (sh.left, cy))
            return (2, (cx, sh.top + sh.height)) if dy > 0 else (0, (cx, sh.top))
        a_site, a_pt = side(a_sh, b_mid) if a_sh is not None else (None, a_mid)
        b_site, b_pt = side(b_sh, a_mid) if b_sh is not None else (None, b_mid)
        ln = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, int(a_pt[0]), int(a_pt[1]), int(b_pt[0]), int(b_pt[1]))
        if a_sh is not None:
            ln.begin_connect(a_sh, a_site)
        if b_sh is not None:
            ln.end_connect(b_sh, b_site)
        _plain_style(ln)
        _set_color(ln.line.color, color)
        ln.line.width = Pt(float(width))
        lnel = ln.line._get_or_add_ln()
        if dash:
            pd = lnel.makeelement(f"{{{_NS['a']}}}prstDash", {"val": {"dash": "dash", "dot": "sysDot"}[dash]})
            lnel.append(pd)
        for tag, on in (("headEnd", arrow in ("start", "both")), ("tailEnd", arrow in ("end", "both"))):
            if on:
                lnel.append(lnel.makeelement(f"{{{_NS['a']}}}{tag}", {"type": "triangle", "w": "med", "len": "med"}))
        print(f"[deck] slide {slide}: line {ln.shape_id}" + (f" with an arrow at the {arrow}" if arrow else ""))
        return ln.shape_id

    def order(self, slide: int, shape, where: str = "front") -> None:
        """Put a shape in front of or behind the others on its slide (or in its group):
        where "front", "back", "forward" (one step) or "backward" (one step)."""
        if where not in ("front", "back", "forward", "backward"):
            raise EditError(f"order {where!r}: give 'front', 'back', 'forward' or 'backward'")
        sh = self.shape(slide, shape)
        el = sh._element
        parent = el.getparent()
        drawn = [c for c in parent if c.tag.rsplit("}", 1)[-1] in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp", "contentPart")]
        k = drawn.index(el)
        to = {"front": len(drawn) - 1, "back": 0, "forward": min(k + 1, len(drawn) - 1), "backward": max(k - 1, 0)}[where]
        if to == k:
            return
        parent.remove(el)
        drawn.pop(k)
        if to >= len(drawn):
            drawn[-1].addnext(el)
        else:
            drawn[to].addprevious(el)
        print(f"[deck] slide {slide}: {sh.name!r} moved to the {where}")

    def sections(self, plan=None) -> list[tuple[str, int]]:
        """The deck's sections as [(name, first slide)]; with plan, replace them: a list of
        (name, first slide) in slide order, the first starting at slide 1."""
        import uuid
        P, P14 = _NS["p"], "http://schemas.microsoft.com/office/powerpoint/2010/main"
        URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
        pres = self.prs.part._element
        ids = [el.get("id") for el in self.prs.slides._sldIdLst]
        ext_lst = pres.find("p:extLst", _NS)
        ext = next((e for e in (ext_lst if ext_lst is not None else []) if e.get("uri") == URI), None)
        if plan is None:
            out = []
            if ext is not None:
                for sec in ext.iter(f"{{{P14}}}section"):
                    first = next((ids.index(x.get("id")) + 1 for x in sec.iter(f"{{{P14}}}sldId") if x.get("id") in ids), None)
                    out.append((sec.get("name"), first))
            return out
        plan = sorted(((str(nm), int(first)) for nm, first in plan), key=lambda x: x[1])
        if not plan or plan[0][1] != 1:
            raise EditError("the first section must start at slide 1")
        if ext is not None:
            ext_lst.remove(ext)
        if ext_lst is None:
            ext_lst = pres.makeelement(f"{{{P}}}extLst", {})
            pres.append(ext_lst)
        ext = ext_lst.makeelement(f"{{{P}}}ext", {"uri": URI})
        lst = ext.makeelement(f"{{{P14}}}sectionLst", nsmap={"p14": P14})
        for k, (name, first) in enumerate(plan):
            last = plan[k + 1][1] - 1 if k + 1 < len(plan) else len(ids)
            sec = lst.makeelement(f"{{{P14}}}section", {"name": name, "id": "{" + str(uuid.uuid4()).upper() + "}"})
            sids = sec.makeelement(f"{{{P14}}}sldIdLst", {})
            for sid in ids[first - 1:last]:
                sids.append(sids.makeelement(f"{{{P14}}}sldId", {"id": sid}))
            sec.append(sids)
            lst.append(sec)
        ext.append(lst)
        ext_lst.insert(0, ext)
        print("[deck] sections: " + ", ".join(f"{nm} (from slide {f})" for nm, f in plan))
        return plan

    def notes(self, slide: int, text) -> None:
        self.slide(slide).notes_slide.notes_text_frame.text = _text(text)

    def comment(self, slide: int, text, shape=None, at=None, author=None, initials=None) -> None:
        """A review comment on a slide, as PowerPoint shows them in its Comments pane. It sits on
        `shape`'s top-left corner, at `at` [left, top] in cm, or at the slide's top-left. The
        author is this PC's Office user name unless given."""
        import datetime
        from pptx.opc.package import XmlPart
        from pptx.opc.packuri import PackURI
        from pptx.oxml import parse_xml
        P = _NS["p"]
        RT_AUTH = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors"
        RT_CM = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
        CT_AUTH = "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"
        CT_CM = "application/vnd.openxmlformats-officedocument.presentationml.comments+xml"
        empty = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:{{}} xmlns:p="{P}"/>'
        if author is None:
            import docx_replace
            author = docx_replace.office_user()
        initials = initials or "".join(w[0] for w in str(author).split()[:2]).upper() or str(author)[:2]
        pkg = self.prs.part.package

        def xml_part(owner, reltype, partname, content_type, root_tag):
            rel = next((r for r in owner.rels.values() if r.reltype == reltype and not r.is_external), None)
            if rel is not None:
                part = rel.target_part
                if not hasattr(part, "_element"):          # loaded as plain bytes: parse once, keep the tree
                    tree = parse_xml(part.blob)
                    part.__class__ = XmlPart
                    part._element = tree
                return part
            taken = {str(q.partname) for q in pkg.iter_parts()}
            # the usual name when free: some readers look for /ppt/commentAuthors.xml by name
            name = PackURI(partname) if partname not in taken else                 pe.new_partname(pkg, type("P", (), {"partname": PackURI(partname)})(), {})
            part = XmlPart(name, content_type, pkg, parse_xml(empty.format(root_tag).encode("utf-8")))
            owner.relate_to(part, reltype)
            return part

        authors = xml_part(self.prs.part, RT_AUTH, "/ppt/commentAuthors.xml", CT_AUTH, "cmAuthorLst")
        root = authors._element
        me = next((a for a in root.iter(f"{{{P}}}cmAuthor") if a.get("name") == str(author)), None)
        if me is None:
            ids = [int(a.get("id")) for a in root.iter(f"{{{P}}}cmAuthor")]
            me = root.makeelement(f"{{{P}}}cmAuthor", {"id": str(max(ids + [0]) + 1), "name": str(author),
                                                       "initials": initials, "lastIdx": "0", "clrIdx": str(len(ids))})
            root.append(me)
        idx = int(me.get("lastIdx", "0")) + 1
        me.set("lastIdx", str(idx))
        cms = xml_part(self.slide(slide).part, RT_CM, "/ppt/comments/comment1.xml", CT_CM, "cmLst")
        if at is None and shape is not None:
            sh = self.shape(slide, shape)
            at = [sh.left / EMU_CM, sh.top / EMU_CM]
        x, y = (at or [0, 0])
        cm = cms._element.makeelement(f"{{{P}}}cm", {"authorId": me.get("id"), "idx": str(idx),
                                                    "dt": datetime.datetime.now().strftime("%Y-%m-%dT%H:%M:%S.%f")[:-3]})
        pos = cm.makeelement(f"{{{P}}}pos", {"x": str(int(float(x) * 72 / 2.54 * 8)), "y": str(int(float(y) * 72 / 2.54 * 8))})
        cm.append(pos)
        t = cm.makeelement(f"{{{P}}}text", {})
        t.text = _text(text)
        cm.append(t)
        cms._element.append(cm)
        print(f"[deck] slide {slide}: comment by {author!r}" + (f" on {shape!r}" if shape is not None else ""))

    def place(self, slide: int, shape, box=None, left=None, top=None, width=None, height=None) -> None:
        """Move or resize a shape: box [left, top, width, height] or any of them, in cm."""
        sh = self.shape(slide, shape)
        if box:
            left, top, width, height = box
        groups = _groups_of(sh._element)              # innermost first
        # positions are given on the slide; inside a group they are stored in its own coordinates
        # outside a group python-pptx gives the box a placeholder inherits from its layout
        cur = _slide_box(sh._element, groups) if groups else (sh.left, sh.top, sh.width, sh.height)
        want = list(cur)
        for k, v in enumerate((left, top, width, height)):
            if v is not None:
                want[k] = _cm(v)
        lx, ly, lw, lh = _to_local(want, groups)
        # a placeholder inherits its box from the layout; write all four, or the unset ones become 0
        for attr, v in (("left", lx), ("top", ly), ("width", lw), ("height", lh)):
            setattr(sh, attr, int(round(v)))
        for g in groups:                              # each group's frame grows to hold its shapes
            _refit_group(g)
        l, t, w, h = _slide_box(sh._element, groups) if groups else (sh.left, sh.top, sh.width, sh.height)
        print(f"[deck] slide {slide}, shape {sh.shape_id} {sh.name!r} at "
              f"{l / EMU_CM:.1f},{t / EMU_CM:.1f} cm, {w / EMU_CM:.1f} x {h / EMU_CM:.1f} cm"
              + (" (inside a group)" if groups else ""))

    def style(self, slide: int, shape, size=None, bold=None, color=None, font=None, east_asian=None) -> None:
        """Font size (pt), bold, colour and typeface of every run in a shape, table cells
        included. colour: "RRGGBB", or a colour of the template's theme ("accent1" to "accent6",
        "dark1", "light1", "dark2", "light2"; see theme()), which keeps the deck's look. font sets
        the Latin typeface, and the Japanese one too when it has Japanese letters (メイリオ, Yu
        Gothic); a Latin-only font such as Consolas leaves Japanese in the theme's font instead of
        falling back to Mincho. east_asian sets the Japanese typeface on its own."""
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
                        _set_color(r.font.color, color)
                    if font:
                        r.font.name = font
                    ja = east_asian or (font if font and _japanese_font(font) else None)
                    if ja:
                        rpr = r._r.get_or_add_rPr()
                        ea = rpr.find("a:ea", _NS)
                        if ea is None:
                            ea = rpr.makeelement("{%s}ea" % _NS["a"], {})
                            pe._insert_in_order(rpr, ea, pe._RPR_ORDER)
                        ea.set("typeface", ja)

    def restore(self, slide: int, shape) -> None:
        """Put a placeholder back where its layout places it, at the layout's size (it was moved
        or resized on this slide only)."""
        sh = self.shape(slide, shape)
        if not sh.is_placeholder:
            raise EditError(f"shape {sh.shape_id} {sh.name!r} is not a placeholder; it has no layout position")
        sppr = sh._element.find("p:spPr", _NS)
        x = sppr.find("a:xfrm", _NS) if sppr is not None else None
        if x is not None:
            sppr.remove(x)
        print(f"[deck] slide {slide}, shape {sh.shape_id} {sh.name!r} back at its layout's position "
              f"{sh.left / EMU_CM:.1f},{sh.top / EMU_CM:.1f} cm")

    def remove(self, slide: int, shape) -> None:
        sh = self.shape(slide, shape)
        gone = pe.remove_shape(self.slide(slide), sh)
        print(f"[deck] slide {slide}: shape {sh.shape_id} {sh.name!r} removed"
              + (f" with its {gone} animation(s)" if gone else ""))

    def fit(self, slide: int, shape, min_size: float = 10) -> None:
        """Lower the font size of a shape's text until it fits (estimated; pptx_edit.py fit
        measures with PowerPoint)."""
        pe.fit_by_estimate(self.prs, slide, self.shape(slide, shape), min_size)

    def learn_fonts(self) -> list[str]:
        """Measure in PowerPoint (where installed) the deck's fonts the width table lacks, once per
        deck, so estimates of those fonts are as close as for the common ones."""
        if getattr(self, "_fonts_learned", None) is None:
            import pptx_check as pc
            self._fonts_learned = pc.learn_fonts(self.prs)
            if self._fonts_learned:
                print(f"[deck] fonts measured in PowerPoint and remembered: {', '.join(self._fonts_learned)}")
        return self._fonts_learned

    def fit_all(self, slides=None, min_size: float = 12) -> list[str]:
        """Make every text that does not fit its box fit: a box set to grow with its text grows (as
        PowerPoint would on the next edit), any other text gets smaller a point at a time, never
        below min_size. Estimated, so it runs anywhere; check() afterwards measures with
        PowerPoint where it is installed. Returns what changed."""
        self.learn_fonts()
        import io
        import contextlib
        import pptx_check as pc
        nums = slide_numbers(str(slides), len(self.prs.slides)) if slides else range(1, len(self.prs.slides) + 1)
        done = []
        for n in nums:
            for it in pc.collect(self.slide(n), n):
                if it.kind != "text" or it.group:
                    continue
                pc.estimate(it)
                if it.need_h <= it.room_h + 0.5:
                    continue
                sh = it._shape
                if it.autosize == "shape":
                    grow = int((it.need_h - it.room_h + 2) * pc.EMU_PT)
                    sh.height = sh.height + grow
                    done.append(f"slide {n}: {sh.name!r} grown by {grow / EMU_CM:.1f} cm to hold its text")
                    continue
                before = next((pc.run_size(r) for p in sh.text_frame.paragraphs for r in p.runs if pc.run_size(r)), None) \
                    or pc._style_size(sh, 0) or 18.0
                with contextlib.redirect_stdout(io.StringIO()):
                    pe.fit_by_estimate(self.prs, n, sh, min_size)
                pc.estimate(it)
                after = next((pc.run_size(r) for p in sh.text_frame.paragraphs for r in p.runs if pc.run_size(r)), before)
                still = "" if it.need_h <= it.room_h + 0.5 else f"; still too long at {min_size:g} pt: shorten it"
                done.append(f"slide {n}: {sh.name!r} text {before:g} -> {after:g} pt{still}")
        for line in done:
            print(f"[deck] fit: {line}")
        return done

    # -- result ------------------------------------------------------------------------------

    def save(self, out=None, backup: bool = True) -> Path:
        target = Path(out) if out else self.path
        self._saved = target
        if sync_sections(self.prs):
            print("[deck] sections updated to follow the slides")
        renumber_slides(self.prs)                # no two slide files of one name in the saved deck
        broken = pe.new_problems(self.prs, self._integrity)
        if broken:
            raise EditError("not written: the edits would leave the deck broken inside: " + "; ".join(broken))
        if target.resolve() == self.path.resolve() and backup and self.path.exists():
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

    def free_area(self, slide: int, margin: float = 0.8) -> list[float]:
        """The largest empty rectangle on the slide, [left, top, width, height] in cm, inside the
        margins and below the title: where a new picture, table or note can go without covering
        anything. Empty placeholders count as empty (they do not show in the slideshow)."""
        self.learn_fonts()
        import pptx_check as pc
        step = 0.25
        sw, sh_ = self.prs.slide_width / EMU_CM, self.prs.slide_height / EMU_CM
        cols, rows = int((sw - 2 * margin) / step), int((sh_ - 2 * margin) / step)
        busy = [[False] * cols for _ in range(rows)]
        sl = self.slide(slide)
        pt_cm = 2.54 / 72

        def mark(l, t, w, h):
            l, t = l - margin - 0.2, t - margin - 0.2
            for r in range(max(0, int(t / step)), min(rows, int((t + h + 0.4) / step) + 1)):
                for c in range(max(0, int(l / step)), min(cols, int((l + w + 0.4) / step) + 1)):
                    busy[r][c] = True
        # what is drawn, not the frames: a body placeholder with three lines leaves the rest free
        for it in pc.collect(sl, slide):
            if it.kind == "plain" and not it.frame:
                continue
            if it.kind == "text":
                pc.estimate(it)
            b = it.ink
            mark(b.l * pt_cm, b.t * pt_cm, b.w * pt_cm, b.h * pt_cm)
        title = sl.shapes.title
        if title is not None and title.top is not None:
            mark(0, 0, sw, (title.top + title.height) / EMU_CM)   # nothing goes beside the title
        best, heights = (0, 0, 0, 0, 0), [0] * cols      # area, row, col, w, h (largest rectangle in a histogram)
        for r in range(rows):
            for c in range(cols):
                heights[c] = 0 if busy[r][c] else heights[c] + 1
            stack = []
            for c in range(cols + 1):
                hgt = heights[c] if c < cols else 0
                start = c
                while stack and stack[-1][1] >= hgt:
                    start, top_h = stack.pop()
                    area = top_h * (c - start)
                    if area > best[0]:
                        best = (area, r - top_h + 1, start, c - start, top_h)
                stack.append((start, hgt))
        _, r, c, w, h = best
        if not w:
            raise EditError(f"slide {slide} has no empty area left")
        return [round(margin + c * step, 2), round(margin + r * step, 2), round(w * step, 2), round(h * step, 2)]

    def theme(self) -> dict:
        """The template's colours (hex) and fonts: use these names in style(color=...) so new text
        matches the deck."""
        master = self.prs.slide_masters[0]
        part = next(rel.target_part for rel in master.part.rels.values() if rel.reltype.endswith("/theme"))
        from lxml import etree
        root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
        out = {"colors": {}, "fonts": {}}
        scheme = root.find(".//a:clrScheme", _NS)
        for el in (scheme if scheme is not None else []):
            name = etree.QName(el).localname
            v = (el[0].get("lastClr") or el[0].get("val")) if len(el) else None   # a system colour has lastClr
            out["colors"][{"dk1": "dark1", "lt1": "light1", "dk2": "dark2", "lt2": "light2"}.get(name, name)] = v
        for kind in ("major", "minor"):
            f = root.find(f".//a:fontScheme/a:{kind}Font", _NS)
            if f is not None:
                lat, ea = f.find("a:latin", _NS), f.find("a:ea", _NS)
                # an empty one is Office's default Japanese font (Yu Gothic in current Office);
                # PowerPoint does not use the theme's script="Jpan" entry in its place
                out["fonts"]["headings" if kind == "major" else "body"] = {
                    "latin": lat.get("typeface") if lat is not None else None,
                    "east_asian": (ea.get("typeface") if ea is not None else None) or "Office default"}
        return out

    def inspect(self, slides=None) -> str:
        """A map of the deck for planning edits: per slide its layout, each shape with id, kind,
        box in cm, font size and text, the problems the layout check finds, and the largest empty
        area. Returns the text (and prints it)."""
        self.learn_fonts()
        import pptx_check as pc
        nums = slide_numbers(str(slides), len(self.prs.slides)) if slides else range(1, len(self.prs.slides) + 1)
        rep = self.check(slides=",".join(map(str, nums)), engine="estimate", quiet=True)
        th = self.theme()
        lines = [f"{len(self.prs.slides)} slide(s), {self.prs.slide_width / EMU_CM:.2f} x {self.prs.slide_height / EMU_CM:.2f} cm; "
                 f"theme colours: " + ", ".join(f"{k} {v}" for k, v in th["colors"].items() if v)
                 + "; fonts: " + ", ".join(f"{k} {v['latin']}/{v['east_asian']}" for k, v in th["fonts"].items())]
        for n in nums:
            sl = self.slide(n)
            notes = sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip()
            lines.append(f"\n## Slide {n} [{sl.slide_layout.name.replace(chr(10), " ")} / {layout_kind(sl.slide_layout)}]"
                         + (f" notes: {notes[:40]!r}" if notes else ""))
            for shp, depth in _walk(sl.shapes):
                kind = "group" if shp.shape_type == 6 else pc._kind(shp)
                ph = f" ph:{shp.placeholder_format.idx}" if shp.is_placeholder else ""
                if shp.left is not None and shp.width is not None:
                    grp = _groups_of(shp._element)
                    bl, bt, bw, bh = _slide_box(shp._element, grp) if grp else (shp.left, shp.top, shp.width, shp.height)
                    box = f"{bl / EMU_CM:.1f},{bt / EMU_CM:.1f} {bw / EMU_CM:.1f}x{bh / EMU_CM:.1f}"
                    turn = _slide_turn(shp._element, grp) if grp else 0.0
                    if round(turn) % 360:
                        box += f" turned {turn:.0f}°"
                else:
                    box = "?"
                extra = ""
                if shp.has_text_frame and shp.text_frame.text.strip():
                    paras = shp.text_frame.paragraphs
                    size = next((pc.run_size(r) for p in paras for r in p.runs if pc.run_size(r)), None) \
                        or pc._style_size(shp, pc.level_of(paras[0]))
                    text = shp.text_frame.text.replace("\n", " / ")
                    extra = f" {size or '?'}pt {len(paras)} para: {text[:70]!r}"
                elif getattr(shp, "has_table", False) and shp.has_table:
                    extra = f" {len(shp.table.rows)}x{len(shp.table.columns)}"
                lines.append(f"{'  ' * depth}- {shp.shape_id} {shp.name!r} [{kind}{ph}] {box}{extra}")
            for prob in rep.problems.get(n, []):
                lines.append(f"  ! {prob}")
            try:
                f = self.free_area(n)
                lines.append(f"  free: {f[0]},{f[1]} {f[2]}x{f[3]} cm")
            except EditError:
                lines.append("  free: none")
        out = "\n".join(lines)
        print(out)
        return out

    def render(self, out, slides=None, sheet: bool = True, before=None) -> list[Path]:
        """Pictures of slides to look at (PowerPoint needed): one PNG per slide in out, plus
        sheet.png with them side by side and numbered, so a whole deck is one picture. before: an
        earlier version of the deck; then compare.png puts each slide before and after side by side."""
        out = Path(out)
        out.mkdir(parents=True, exist_ok=True)
        want = set(slide_numbers(str(slides), len(self.prs.slides))) if slides else None
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td) / "now.pptx"
            self.prs.save(tmp)
            now = _render_file(tmp, want, out / "now" if before else out)
            if before:
                old = _render_file(Path(before), None, out / "before")
        if before:
            match = _match_slides(Path(before), self.prs)
            # slides of the earlier version that no slide now came from: deleted, shown where they were
            deleted = sorted(k for k in old if k not in set(match.values()))
            pngs, labels = [], []

            def gone(upto):
                while deleted and (upto is None or deleted[0] < upto):
                    k = deleted.pop(0)
                    pngs.extend([old[k], "(deleted: not in this version)"])
                    labels.extend([f"was slide {k}", "deleted"])

            n_deleted = len(deleted)
            for n in sorted(now):
                was = match.get(n)
                if was:
                    gone(was)
                pngs += [old.get(was) if was else None, now[n]]
                labels += [f"was slide {was}" if was else "new slide", f"slide {n} now"]
            gone(None)
            made = [_sheet(pngs, labels, out / "compare.png", cols=2)]
            print(f"[deck] {out / 'compare.png'}: each slide as it was (left, found by its title and text) and now "
                  f"(right)" + (f"; {n_deleted} deleted slide(s) shown with an empty right side" if n_deleted else ""))
            return made
        made = [now[n] for n in sorted(now)]
        if sheet and made:
            sheets = []
            for k in range(0, len(made), 12):
                chunk = sorted(now)[k:k + 12]
                name = "sheet.png" if len(made) <= 12 else f"sheet-{k // 12 + 1}.png"
                sheets.append(_sheet([now[n] for n in chunk], [str(n) for n in chunk], out / name, cols=3))
            print("[deck] " + ", ".join(map(str, sheets)) + ": all slides in one picture, numbered")
            made = sheets + made
        return made

    def story(self, as_data: bool = False):
        """The deck as a story, one row per slide, and the places where it says a thing twice or
        out of order (duplicates, numbering, agenda, terms used before they are explained), as
        pptx_story.py prints them; as_data=True returns the dict instead of Markdown."""
        import pptx_story as ps
        rep = ps.story(self.prs)
        return rep if as_data else ps.to_markdown(self.path, rep)

    def check(self, slides=None, render=None, engine: str = "auto", quiet: bool = False,
              consistency: bool = False):
        """Save to a temporary copy and run pptx_check on it: text that does not fit, shapes
        drawn over each other, shapes off the slide. render: a folder for a PNG per slide
        (needs PowerPoint) to look at. consistency: also list what differs between slides of one
        layout (title placement and size, body size), fonts and colours outside the theme, and
        edges that almost line up. Prints the report and returns it."""
        import pptx_check as pc
        with tempfile.TemporaryDirectory() as td:
            # named after the deck last saved, else the file opened: what the report is about
            tmp = Path(td) / (self._saved or self.path).name
            self.prs.save(tmp)
            only = pc.parse_slides(str(slides), len(self.prs.slides)) if slides else None
            rep = pc.check(tmp, only, engine, Path(render) if render else None)
            if consistency:
                rep.advice = pc.consistency(self.prs, only)
            if not quiet:
                print(pc.to_markdown(tmp, rep))
        return rep


_THEME = {"dark1": "DARK_1", "light1": "LIGHT_1", "dark2": "DARK_2", "light2": "LIGHT_2",
          **{f"accent{i}": f"ACCENT_{i}" for i in range(1, 7)}, "hlink": "HYPERLINK"}


# -- a failed edit leaves the deck as it was -------------------------------------------------------
# Every method that changes the deck works on the deck as a whole: when it raises, the deck is put
# back as it was before the call (a bad picture path no longer leaves a half-made slide behind).
# Slide and shape objects taken from the deck before a failed call belong to the old copy: get
# them again with slide() and shape().

_CHANGES = ("add_slide", "duplicate", "delete", "move", "insert_from", "paste_shapes", "text", "picture", "table",
            "add_table", "chart", "add_chart", "add_text", "add_shape", "add_line", "order", "sections", "notes",
            "comment", "place", "style", "restore", "remove", "fit", "fit_all")


def _all_or_nothing(fn):
    import functools

    @functools.wraps(fn)
    def run(self, *args, **kw):
        if self._depth:                          # inside another change: that one keeps the copy
            return fn(self, *args, **kw)
        snap = self._snapshot()
        self._depth += 1
        try:
            return fn(self, *args, **kw)
        except BaseException:
            self._restore(snap)
            raise
        finally:
            self._depth -= 1
    return run


for _name in _CHANGES:
    setattr(Deck, _name, _all_or_nothing(getattr(Deck, _name)))


def _stretch(el, sx: float, sy: float) -> None:
    """Scale the boxes of the shapes in a master or layout (a new slide size)."""
    for x in el.iter(f"{{{_NS['a']}}}xfrm", f"{{{_NS['p']}}}xfrm"):
        off, ext = x.find("a:off", _NS), x.find("a:ext", _NS)
        if off is not None:
            off.set("x", str(int(int(off.get("x")) * sx)))
            off.set("y", str(int(int(off.get("y")) * sy)))
        if ext is not None:
            ext.set("cx", str(int(int(ext.get("cx")) * sx)))
            ext.set("cy", str(int(int(ext.get("cy")) * sy)))


def _plain_style(sh) -> None:
    """Take the theme's style off a shape python-pptx drew: it brings the theme's shadow (and a
    fill and outline the caller sets anyway)."""
    st = sh._element.find("p:style", _NS)
    if st is not None:
        sh._element.remove(st)


_JA_FONTS = ("meiryo", "yu ", "yu gothic", "yu mincho", "ms ", "biz ud", "noto sans jp", "noto serif jp",
             "noto sans cjk", "hiragino", "ipa", "udデジタル", "游", "メイリオ", "ｍｓ")


def _japanese_font(name: str) -> bool:
    """Whether a typeface has Japanese letters (by its name: a Japanese name, or a known family)."""
    low = name.strip().lower()
    return bool(_JA.search(name)) or low.startswith(_JA_FONTS)


def _text_box_args(align, anchor) -> None:
    if align not in (None, "left", "center", "right"):
        raise EditError(f"align {align!r}: give 'left', 'center' or 'right'")
    if anchor not in (None, "top", "middle", "bottom"):
        raise EditError(f"anchor {anchor!r}: give 'top', 'middle' or 'bottom'")


_JA = re.compile(r"[\u3040-\u30ff\u3400-\u9fff\uff00-\uffef]")


def _format_text(tf, align=None, margin=None, anchor=None, line_spacing=None) -> None:
    """Alignment, inner margin (cm), vertical anchor and line spacing of a new text frame; runs
    holding Japanese are marked as Japanese (lang ja-JP), which is what turns on PowerPoint's
    Japanese line-break rules for them."""
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    if margin is not None:
        m = [margin] * 4 if isinstance(margin, (int, float)) else list(margin)
        if len(m) != 4:
            raise EditError("margin: one number, or [left, top, right, bottom] in cm")
        tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (_cm(v) for v in m)
    if anchor:
        tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    for p in tf.paragraphs:
        if align:
            p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        if line_spacing:
            p.line_spacing = float(line_spacing)
        for r in p.runs:
            if _JA.search(r.text):
                r._r.get_or_add_rPr().set("lang", "ja-JP")
                r._r.get_or_add_rPr().set("altLang", "en-US")


def _set_color(color_format, value) -> None:
    from pptx.dml.color import RGBColor
    from pptx.enum.dml import MSO_THEME_COLOR
    v = str(value).strip().lstrip("#")
    if v.lower() in _THEME:
        color_format.theme_color = getattr(MSO_THEME_COLOR, _THEME[v.lower()])
    elif re.fullmatch(r"[0-9A-Fa-f]{6}", v):
        color_format.rgb = RGBColor.from_string(v.upper())
    else:
        raise EditError(f"colour {value!r}: give RRGGBB or one of {', '.join(_THEME)}")


def _signature(slide) -> tuple[str, str]:
    title = slide.shapes.title.text_frame.text.strip() if slide.shapes.title is not None else ""
    body = " ".join(sh.text_frame.text for sh in slide.shapes if sh.has_text_frame)
    return title, body


def _match_slides(before: Path, prs) -> dict[int, int]:
    """{slide now: slide it was} by title, then by shared text, nearest position on ties; slides
    added since have no entry."""
    from difflib import SequenceMatcher
    from pptx import Presentation
    old = [_signature(s) for s in Presentation(before).slides]
    new = [_signature(s) for s in prs.slides]
    scores = []
    for n, (title, body) in enumerate(new, start=1):
        for k, (t2, b2) in enumerate(old, start=1):
            sc = (1.0 if title and title == t2 else 0.0) + SequenceMatcher(None, body, b2).ratio() - abs(n - k) * 0.01
            if sc >= 0.6:
                scores.append((sc, n, k))
    out, taken = {}, set()
    for sc, n, k in sorted(scores, reverse=True):   # best pairs first, so a copy with the same title
        if n not in out and k not in taken:           # does not take the original's partner
            out[n] = k
            taken.add(k)
    return out


def _render_file(path: Path, want, out: Path) -> dict[int, Path]:
    """{slide number: PNG} through PowerPoint."""
    import pptx_check as pc
    out.mkdir(parents=True, exist_ok=True)
    measured, why = pc.measure_powerpoint(path, want, out)
    if measured is None:
        raise EditError(f"no pictures: {why}" if pe._office.available() else
                        "no pictures: rendering needs PowerPoint on Windows. Check the layout with check() instead")
    return {int(re.search(r"(\d+)\.png$", p).group(1)): Path(p) for p in measured[2]}


def _sheet(pngs: list, labels: list[str], target: Path, cols: int, width: int = 480) -> Path:
    """Pictures side by side with a label each. A missing slide is a grey box: None says it was
    not in the earlier version, a string says what to write in the box instead."""
    from PIL import Image, ImageDraw
    thumbs = []
    for p in pngs:
        if p is None or isinstance(p, str):
            thumbs.append(p or None)
            continue
        with Image.open(p) as im:
            thumbs.append(im.convert("RGB").resize((width, int(width * im.height / im.width))))
    h = max((t.height for t in thumbs if t is not None and not isinstance(t, str)), default=270)
    rows = (len(thumbs) + cols - 1) // cols
    pad, lab = 8, 22
    sheet = Image.new("RGB", (cols * (width + pad) + pad, rows * (h + lab + pad) + pad), (90, 90, 90))
    draw = ImageDraw.Draw(sheet)
    try:
        from PIL import ImageFont
        font = ImageFont.load_default(size=15)
    except TypeError:                     # Pillow before 10.1 has one size only
        font = None
    for k, (t, label) in enumerate(zip(thumbs, labels)):
        x, y = pad + (k % cols) * (width + pad), pad + (k // cols) * (h + lab + pad)
        draw.text((x + 2, y + 3), label, fill=(255, 255, 255), font=font)
        if t is None or isinstance(t, str):
            draw.rectangle([x, y + lab, x + width, y + lab + h], fill=(150, 150, 150))
            draw.text((x + 8, y + lab + 8), t or "(not in the earlier version)", fill=(0, 0, 0), font=font)
        else:
            sheet.paste(t, (x, y + lab))
    sheet.save(target)
    return target


_FOOTER_TYPES = {"dt": "date", "ftr": "footer", "sldNum": "slide number"}


def _footer_models(prs) -> dict:
    """{"title"|"other": {ph type: <p:sp>}}: the date, footer and slide number placeholders the
    deck's slides carry, from the first title slide and the first other slide that has any.
    python-pptx's add_slide leaves them out, so a new slide would be the one without a page
    number."""
    out = {}
    for slide in prs.slides:
        kind = "title" if layout_kind(slide.slide_layout) == "title_slide" else "other"
        if kind in out:
            continue
        found = {}
        for sp in slide.shapes._spTree.iterchildren(f"{{{_NS['p']}}}sp"):
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", _NS)
            if ph is not None and ph.get("type") in _FOOTER_TYPES:
                found[ph.get("type")] = copy.deepcopy(sp)
        if found:
            out[kind] = found
    return out


def _add_footers(slide, models: dict) -> list[str]:
    """Copy the deck's date / footer / slide number into a new slide, on the new layout's own
    placeholder of that kind. Returns what was added."""
    if not models:
        return []
    tree = slide.shapes._spTree
    have = {ph.get("type") for ph in tree.iter(f"{{{_NS['p']}}}ph")}
    lay_idx = {}
    for lp in slide.slide_layout.placeholders:
        t = lp._element.find("p:nvSpPr/p:nvPr/p:ph", _NS)
        if t is not None and t.get("type") in _FOOTER_TYPES:
            lay_idx[t.get("type")] = t.get("idx")
    added = []
    next_id = max([int(e.get("id")) for e in tree.iter(f"{{{_NS['p']}}}cNvPr") if (e.get("id") or "").isdigit()] + [1])
    for typ, sp in models.items():
        if typ in have or typ not in lay_idx:
            continue
        el = copy.deepcopy(sp)
        nv = el.find("p:nvSpPr/p:cNvPr", _NS)
        next_id += 1
        nv.set("id", str(next_id))
        for ext in nv.findall("a:extLst", _NS):      # its unique creation id belongs to the original
            nv.remove(ext)
        ph = el.find("p:nvSpPr/p:nvPr/p:ph", _NS)
        if lay_idx[typ] is not None:
            ph.set("idx", lay_idx[typ])
        sppr = el.find("p:spPr", _NS)
        if sppr is not None:                          # its place comes from the new layout
            for child in list(sppr):
                sppr.remove(child)
        tree.append(el)
        added.append(_FOOTER_TYPES[typ])
    return added


def _walk(shapes, depth: int = 0):
    """Shapes with their nesting depth; a group's shapes follow it."""
    for sh in shapes:
        yield sh, depth
        if sh.shape_type == 6:                      # MSO_SHAPE_TYPE.GROUP
            yield from _walk(sh.shapes, depth + 1)


def _groups_of(el) -> list:
    """The <p:grpSp> elements around a shape, innermost first."""
    out, node = [], el.getparent()
    while node is not None and node.tag == f"{{{_NS['p']}}}grpSp":
        out.append(node)
        node = node.getparent()
    return out


def _xfrm_of(el):
    for path in ("p:spPr/a:xfrm", "p:xfrm", "p:grpSpPr/a:xfrm"):
        x = el.find(path, _NS)
        if x is not None:
            return x
    return None


def _group_map(g):
    """(off x, off y, ext cx, ext cy, chOff x, chOff y, chExt cx, chExt cy) of a group."""
    x = g.find("p:grpSpPr/a:xfrm", _NS)
    vals = []
    for tag, keys in (("off", "xy"), ("ext", ("cx", "cy")), ("chOff", "xy"), ("chExt", ("cx", "cy"))):
        e = x.find(f"a:{tag}", _NS)
        vals += [int(e.get(k)) for k in keys]
    return vals


def _slide_box(el, groups) -> tuple[float, float, float, float]:
    """A shape's box on the slide (before its own turn), through every group around it, turned
    and flipped groups included."""
    x = _xfrm_of(el)
    if x is None or x.find("a:off", _NS) is None:
        return (0, 0, 0, 0)
    off, ext = x.find("a:off", _NS), x.find("a:ext", _NS)
    box = (int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")))
    for g in groups:
        box, _ = pe.box_to_parent(box, 0.0, pe.group_frame(g))
    return box


def _slide_turn(el, groups) -> float:
    """How far a shape is turned on the slide, its groups' turns included."""
    x = _xfrm_of(el)
    turn = int(x.get("rot", "0")) / 60000 if x is not None else 0.0
    box = (0, 0, 0, 0)
    for g in groups:
        box, turn = pe.box_to_parent(box, turn, pe.group_frame(g))
    return turn


def _to_local(box, groups) -> tuple[float, float, float, float]:
    """A box on the slide in the coordinates of the innermost group (the reverse of _slide_box)."""
    for g in reversed(groups):                   # outermost first
        box = pe.box_from_parent(box, pe.group_frame(g))
    return box


def _refit_group(g) -> None:
    """Make a group's frame enclose its shapes again, without moving anything on the slide."""
    boxes = []
    for child in g:
        x = _xfrm_of(child)
        if child.tag.rsplit("}", 1)[-1] in ("nvGrpSpPr", "grpSpPr") or x is None or x.find("a:off", _NS) is None:
            continue
        off, ext = x.find("a:off", _NS), x.find("a:ext", _NS)
        boxes.append((int(off.get("x")), int(off.get("y")), int(off.get("x")) + int(ext.get("cx")),
                      int(off.get("y")) + int(ext.get("cy"))))
    if not boxes:
        return
    nx, ny = min(b[0] for b in boxes), min(b[1] for b in boxes)
    nw, nh = max(b[2] for b in boxes) - nx, max(b[3] for b in boxes) - ny
    ox, oy, ex, ey, cx, cy, cw, ch = _group_map(g)
    if (nx, ny, nw, nh) == (cx, cy, cw, ch):
        return
    frame = pe.group_frame(g)
    if frame[8] % 360 or frame[9] or frame[10]:
        # the group turns about its frame's centre: a new frame would move all its shapes
        raise EditError("the shape would leave the frame of the turned or flipped group it is in; keep it "
                        "inside, or ungroup the group in PowerPoint first")
    sx, sy = ex / (cw or 1), ey / (ch or 1)
    x = g.find("p:grpSpPr/a:xfrm", _NS)
    x.find("a:off", _NS).set("x", str(int(round(ox + (nx - cx) * sx))))
    x.find("a:off", _NS).set("y", str(int(round(oy + (ny - cy) * sy))))
    x.find("a:ext", _NS).set("cx", str(int(round(nw * sx))))
    x.find("a:ext", _NS).set("cy", str(int(round(nh * sy))))
    x.find("a:chOff", _NS).set("x", str(nx))
    x.find("a:chOff", _NS).set("y", str(ny))
    x.find("a:chExt", _NS).set("cx", str(nw))
    x.find("a:chExt", _NS).set("cy", str(nh))


def _copy_tree(part, package, done: dict):
    """A part from another deck, with everything it points to, as new parts of this one."""
    if id(part) in done:
        return done[id(part)]
    new = type(part).load(pe.new_partname(package, part, done), part.content_type, package, part.blob)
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
    """Slides from the Markdown outline. What a slide cannot hold (a second picture, a second
    table) is refused with the slide's title rather than left out."""
    slides, cur = [], None
    stack: list[int] = []          # indents of the open bullet levels on this slide
    table_done = False             # a table ended on this slide; another one would merge into it
    for raw in md.splitlines():
        line = raw.rstrip()
        m = re.match(r"^(#{1,2})\s+(.*)$", line)
        if m:
            cur = {"title": m[2].strip(), "level": len(m[1]), "body": [], "picture": None, "alt": None, "table": [],
                   "notes": [], "layout": None, "chart": None}
            slides.append(cur)
            stack, table_done = [], False
            continue
        if cur is None or not line.strip() or re.fullmatch(r"-{3,}", line.strip()):
            table_done = table_done or bool(cur and cur["table"])
            continue
        cm = re.match(r"^<!--\s*chart:\s*(\w+)\s*-->$", line.strip())
        if cm:
            cur["chart"] = cm[1]          # the table that follows becomes this kind of chart
            continue
        lm = re.match(r"^<!--\s*layout:\s*(.+?)\s*-->$", line.strip())
        if lm:
            cur["layout"] = lm[1]
            continue
        im = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", line.strip())
        if im:
            if cur["picture"]:
                raise EditError(f"slide {cur['title']!r} has a second picture ({im[2]}); a slide takes one. "
                                "Put it on a slide of its own, or join the pictures into one image")
            p = Path(im[2])
            cur["picture"] = str(p if p.is_absolute() else base / p)
            cur["alt"] = im[1].strip() or None
            continue
        if line.strip().startswith("|"):
            if table_done:
                raise EditError(f"slide {cur['title']!r} has a second table; a slide takes one. "
                                "Put it on a slide of its own")
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                cur["table"].append(cells)
            continue
        table_done = table_done or bool(cur["table"])
        if line.lstrip().startswith(">"):
            cur["notes"].append(line.lstrip()[1:].strip())
            continue
        bm = re.match(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$", line)
        if bm:
            # a deeper indent than the item above opens a level, as Markdown nests lists: two
            # spaces, four, or three under "1. " all read the same
            indent = len(bm[1].replace("\t", "    "))
            while stack and indent < stack[-1]:
                stack.pop()
            if not stack or indent > stack[-1]:
                stack.append(indent)
            level = len(stack) - 1
            number = "1. " if bm[2][0].isdigit() else ""      # PowerPoint numbers the items itself
            cur["body"].append("  " * min(level, 4) + number + bm[3])
        else:
            cur["body"].append(line.strip())
    return slides


def build(template: Path, outline: Path, out: Path, keep_slides: bool = False, fit: bool = True) -> Deck:
    d = Deck(template, clear=not keep_slides)
    plan = []
    for i, s in enumerate(parse_outline(outline.read_text(encoding="utf-8"), outline.parent)):
        body = "\n".join(s["body"]) or None
        if s["level"] == 1:
            if s["table"]:
                raise EditError(f"slide {s['title']!r} is a title or section slide (#), which takes no table; "
                                "put the table on a slide of its own (##)")
            plan.append((s["title"], len(d.prs.slides) + 1))
            layout = s["layout"] or ("title_slide" if i == 0 else "section")
            n = d.add_slide(title=s["title"], subtitle=body, layout=layout, notes="\n".join(s["notes"]) or None)
            if s["picture"]:                     # a cover picture: in the slide's empty area
                d.picture(n, s["picture"], box="free", alt=s["alt"])
        else:
            chart = s["table"] if s["chart"] and s["table"] else None
            d.add_slide(title=s["title"], body=body, picture=s["picture"], alt=s["alt"],
                        table=None if chart else (s["table"] or None),
                        chart=chart, chart_type=s["chart"] or "column",
                        layout=s["layout"] or "auto", notes="\n".join(s["notes"]) or None)
    if len(plan) > 1 and plan[0][1] == 1:
        d.sections(plan)   # each "#" heading starts a section in PowerPoint's slide list
    if fit:
        d.fit_all()        # text longer than its placeholder: smaller type, never below 12 pt
    d.save(out)
    return d


# -- CLI -------------------------------------------------------------------------------------

OPS = ("add_slide", "duplicate", "delete", "move", "insert_from", "paste_shapes", "text", "picture", "table",
       "add_table", "add_chart", "chart", "add_text", "add_shape", "add_line", "order", "notes", "comment", "sections",
       "place", "restore", "style", "remove", "fit", "fit_all")


def apply(d: Deck, steps: list[dict]) -> None:
    """Run the steps in order, all or nothing: when one fails, the deck is as it was before the
    first step, and the error names the step."""
    snap = d._snapshot()
    d._depth += 1
    try:
        _apply_steps(d, steps)
    except BaseException:
        d._restore(snap)
        raise
    finally:
        d._depth -= 1


def _apply_steps(d: Deck, steps: list[dict]) -> None:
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
    p = sub.add_parser("inspect", help="a map of the deck: shapes, font sizes, problems, empty areas, theme")
    p.add_argument("file", type=Path)
    p.add_argument("--slides")
    p = sub.add_parser("render", help="PNG per slide and one numbered sheet of them all (needs PowerPoint)")
    p.add_argument("file", type=Path)
    p.add_argument("--out", type=Path, required=True)
    p.add_argument("--slides")
    p.add_argument("--before", type=Path, help="an earlier version: compare.png shows each slide before and after")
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
    p.add_argument("--no-fit", action="store_true",
                   help="leave text that does not fit as it is (default: shrink it, not below 12 pt)")
    p.add_argument("--no-check", action="store_true")
    p.add_argument("--render", type=Path, help="write a PNG per slide here (needs PowerPoint)")
    a = ap.parse_args(argv)
    try:
        if a.cmd == "inspect":
            Deck(a.file).inspect(a.slides)
            return 0
        if a.cmd == "render":
            Deck(a.file).render(a.out, a.slides, before=a.before)
            return 0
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
            d = build(a.template, a.outline, a.out, a.keep_slides, fit=not a.no_fit)
    except EditError as e:
        sys.exit(f"[deck] {e}")
    if not a.no_check:
        rep = d.check(render=a.render)
        return 1 if rep.problems else 0
    return 0


if __name__ == "__main__":
    sys.exit(main())
