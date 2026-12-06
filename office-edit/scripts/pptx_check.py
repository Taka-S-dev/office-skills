#!/usr/bin/env python3
"""Find text that does not fit its box, shapes that overlap, and shapes off the slide in a .pptx.

Run it after every edit of a deck: python-pptx never re-lays out text, so a longer sentence
spills out of its box and over the picture below without any error.

With PowerPoint (Windows), PowerPoint lays the text out and reports where it really ends, so a
"does not fit" is measured. Without it the text height is estimated from per-font character
widths and the template's spacing, and the report says so.

Usage:
    pptx_check.py deck.pptx
    pptx_check.py deck.pptx --slides 3,5-7
    pptx_check.py deck.pptx --render out/          # also slide-001.png ... to look at (PowerPoint)
    pptx_check.py deck.pptx --engine estimate      # no PowerPoint, even where it exists
    pptx_check.py deck.pptx --json
    pptx_check.py deck.pptx --consistency          # also what differs between slides (advice)

Exit code 0 when nothing is wrong, 1 when something does not fit, overlaps or leaves the slide.
"Placed on top" items (a label on a photo, a picture inset in another) are listed to look at
but do not count as problems.
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

sys.path.insert(0, str(Path(__file__).parent))
import _office  # noqa: E402

EMU_PT = 12700
TOUCH_PT = 2.0          # overlaps thinner than this are edges that touch, not overlaps
FIT_TOL_PT = 1.5        # measured text may exceed its box by this much (rounding)
EST_TOL = 0.10          # an estimate must be this much over before it is reported
SIDE_TOL_PT = 4.0       # a line this much wider than its box stays within a point or two of each edge

_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
       "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}


@dataclass
class Box:
    l: float
    t: float
    w: float
    h: float

    @property
    def r(self) -> float:
        return self.l + self.w

    @property
    def b(self) -> float:
        return self.t + self.h

    def union(self, o: "Box") -> "Box":
        l, t = min(self.l, o.l), min(self.t, o.t)
        return Box(l, t, max(self.r, o.r) - l, max(self.b, o.b) - t)

    def inter(self, o: "Box") -> tuple[float, float]:
        return min(self.r, o.r) - max(self.l, o.l), min(self.b, o.b) - max(self.t, o.t)

    def contains(self, o: "Box", tol: float = 1.0) -> bool:
        return (o.l >= self.l - tol and o.t >= self.t - tol and o.r <= self.r + tol and o.b <= self.b + tol)


@dataclass
class Item:
    slide: int
    id: int
    name: str
    kind: str                 # text, picture, table, chart, graphic, plain (no text), line
    box: Box                  # in points
    text: str = ""
    text_box: Box | None = None   # where the laid-out text really is (measured or estimated)
    need_h: float = 0.0       # height the text needs
    room_h: float = 0.0       # height the box gives it
    need_w: float = 0.0       # width of the widest line
    room_w: float = 0.0       # width the box gives a line
    wrap: bool = True         # lines wrap at the box's width; when not, a long line runs out sideways
    autosize: str = ""        # "", "shape" (box grows), "shrink" (text shrinks)
    estimated: bool = False
    group: int = 0            # id of the group it belongs to, 0 when none
    frame: bool = True        # the box itself is drawn (a fill or an outline), not only its text
    rot: float = 0.0          # degrees clockwise; boxes above are before rotation
    lines: list = field(default_factory=list)   # each laid-out line's text, as PowerPoint broke them

    @property
    def extent(self) -> Box:
        return self._turned(self.box.union(self.text_box) if self.text_box else self.box)

    @property
    def ink(self) -> Box:
        """What is drawn: a text box without fill or outline shows only its text."""
        if self.kind == "text" and not self.frame and self.text_box:
            return self._turned(self.text_box)
        return self.extent

    def _turned(self, b: Box) -> Box:
        """The area b covers once the shape is turned about its centre."""
        if not self.rot % 360:
            return b
        a = math.radians(self.rot)
        cx, cy = self.box.l + self.box.w / 2, self.box.t + self.box.h / 2
        pts = []
        for x, y in ((b.l, b.t), (b.r, b.t), (b.l, b.b), (b.r, b.b)):
            dx, dy = x - cx, y - cy
            pts.append((cx + dx * math.cos(a) - dy * math.sin(a), cy + dx * math.sin(a) + dy * math.cos(a)))
        xs, ys = [q[0] for q in pts], [q[1] for q in pts]
        return Box(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))

    def label(self) -> str:
        name = re.sub(r"[\r\n\t`|]", " ", self.name)[:60]
        return f'"{name}" (id {self.id})'


@dataclass
class Report:
    engine: str
    slides: int
    width: float
    height: float
    problems: dict[int, list[str]] = field(default_factory=dict)
    on_top: dict[int, list[str]] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)
    unchecked: list[str] = field(default_factory=list)  # shapes whose text the check cannot see
    renders: list[str] = field(default_factory=list)
    advice: list[str] = field(default_factory=list)     # --consistency: what differs between slides
    look: dict[int, list[str]] = field(default_factory=dict)   # not wrong, but worth a look: breaks, shadows

    def __repr__(self) -> str:
        n = sum(len(v) for v in self.problems.values())
        return (f"<pptx_check report: {n} problem(s) on {len(self.problems)} slide(s), "
                f"{sum(len(v) for v in self.look.values())} to look at, sizes {self.engine}>")


def section_problems(prs) -> list[str]:
    """Sections that name slides the deck does not have, or slides in no section."""
    p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
    secs = list(prs.part._element.iter(f"{{{p14}}}section"))
    if not secs:
        return []
    ids = [el.get("id") for el in prs.slides._sldIdLst]
    listed = [x.get("id") for s in secs for x in s.iter(f"{{{p14}}}sldId")]
    out = []
    gone = [i for i in listed if i not in ids]
    if gone:
        out.append(f"sections name {len(gone)} slide(s) the deck no longer has (ids {', '.join(gone)}); "
                   "open and save the deck with deck.py to bring the sections in line")
    loose = [n for n, i in enumerate(ids, start=1) if i not in listed]
    if loose:
        out.append(f"slide(s) {loose} are in no section")
    return out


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


# -- shapes as python-pptx sees them ----------------------------------------------------------

def _kind(sh) -> str:
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    el = sh._element
    tag = el.tag.rsplit("}", 1)[-1]
    if tag == "cxnSp":
        return "line"
    if getattr(sh, "is_placeholder", False) and not (sh.has_text_frame and sh.text_frame.text.strip()) \
            and tag == "sp":
        return "plain"           # an empty placeholder shows nothing in the show
    if tag == "pic" or sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return "picture"
    if getattr(sh, "has_table", False) and sh.has_table:
        return "table"
    if getattr(sh, "has_chart", False) and sh.has_chart:
        return "chart"
    if tag == "graphicFrame":
        return "graphic"         # SmartArt, an embedded object
    if sh.has_text_frame and sh.text_frame.text.strip():
        return "text"
    if tag == "sp":
        geom = el.find(".//a:prstGeom", _NS)
        if geom is not None and geom.get("prst") in ("line", "straightConnector1"):
            return "line"
    return "plain"


def _frame_drawn(sh) -> bool:
    """Whether a shape's box shows: a fill, an outline, or a theme style that gives one. A text
    box or a placeholder without them shows only its text."""
    el = sh._element
    if el.tag.rsplit("}", 1)[-1] != "sp":
        return True
    sppr = el.find("p:spPr", _NS)
    if sppr is not None:
        for f in ("a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill"):
            if sppr.find(f, _NS) is not None:
                return True
        ln = sppr.find("a:ln", _NS)
        if ln is not None and ln.find("a:noFill", _NS) is None and len(ln):
            return True
        if sppr.find("a:noFill", _NS) is not None and (ln is None or ln.find("a:noFill", _NS) is not None):
            return False
    return el.find("p:style", _NS) is not None


def _hidden(sh) -> bool:
    nv = sh._element.find(".//p:cNvPr", _NS)
    return nv is not None and nv.get("hidden") in ("1", "true")


def collect(slide, n: int) -> list[Item]:
    """Every shape of a slide with its box on the slide, groups opened (child coordinates are
    mapped through the group's transform)."""
    out: list[Item] = []

    from pptx_edit import box_to_parent, group_frame

    def walk(shapes, frames, group_id):
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        for sh in shapes:
            if _hidden(sh):
                continue
            if sh.left is None or sh.width is None:
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(sh.shapes, [group_frame(sh._element)] + frames, group_id or sh.shape_id)
                continue
            b, rot = (sh.left, sh.top, sh.width, sh.height), float(getattr(sh, "rotation", 0.0) or 0.0)
            for f in frames:                     # innermost group first: turned and flipped groups too
                b, rot = box_to_parent(b, rot, f)
            box = Box(*(v / EMU_PT for v in b))
            text = sh.text_frame.text if sh.has_text_frame else ""
            out.append(Item(n, sh.shape_id, sh.name or "", _kind(sh), box, text=text, group=group_id,
                            frame=_frame_drawn(sh), rot=rot))
            out[-1]._shape = sh
    walk(slide.shapes, [], 0)
    return out


# -- measuring the text: PowerPoint ------------------------------------------------------------

_MEASURE_PS = r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$p = $null
try {
  $p = $app.Presentations.Open($env:OFFICE_SRC, $true, $false, $false)
  'P ' + (@{ w = $p.PageSetup.SlideWidth; h = $p.PageSetup.SlideHeight } | ConvertTo-Json -Compress)
  $want = @{}
  foreach ($n in ($env:OFFICE_SLIDES -split ',')) { if ($n) { $want[[int]$n] = 1 } }
  function Emit($n, $sh) {
    $o = [ordered]@{ s = $n; id = $sh.Id; l = $sh.Left; t = $sh.Top; w = $sh.Width; h = $sh.Height }
    if ($sh.HasTable) {
      $sum = 0; foreach ($row in $sh.Table.Rows) { $sum += $row.Height }; $o.th = $sum
    } elseif ($sh.HasTextFrame -and $sh.TextFrame2.HasText) {
      $tf = $sh.TextFrame2; $r = $tf.TextRange
      $o.tl = $r.BoundLeft; $o.tt = $r.BoundTop; $o.tw = $r.BoundWidth; $o.th = $r.BoundHeight
      $o.mt = $tf.MarginTop; $o.mb = $tf.MarginBottom; $o.ml = $tf.MarginLeft; $o.mr = $tf.MarginRight
      $o.auto = $tf.AutoSize; $o.wrap = $tf.WordWrap
      $n = $r.Lines().Count
      $o.lines = @(for ($i = 1; $i -le $n; $i++) {
        [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($r.Lines($i, 1).Text)) })
    }
    'J ' + ($o | ConvertTo-Json -Compress)
    if ($sh.Type -eq 6) { foreach ($c in $sh.GroupItems) { Emit $n $c } }
  }
  $i = 0
  foreach ($s in $p.Slides) {
    $i++
    if ($want.Count -and -not $want.ContainsKey($i)) { continue }
    foreach ($sh in $s.Shapes) { Emit $i $sh }
    if ($env:OFFICE_PNG) {
      $w = 1280; $h = [int](1280 * $p.PageSetup.SlideHeight / $p.PageSetup.SlideWidth)
      $png = Join-Path $env:OFFICE_PNG ('slide-{0:D3}.png' -f $i)
      $s.Export($png, 'PNG', $w, $h); 'R ' + $png
    }
  }
} finally {
  if ($p) { $p.Close() }
  if ($env:OFFICE_USER_HAS_IT -ne '1') { $app.Quit() }   # never the user's own PowerPoint
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
  # every slide and shape handed out holds PowerPoint open until collected
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
"""


def measure_powerpoint(src: Path, slides: set[int] | None, render: Path | None):
    """{(slide, id): measured dict}, (width, height), rendered PNGs; None when PowerPoint
    could not be used (the reason second)."""
    env = {"OFFICE_SRC": str(src.resolve()), "OFFICE_SLIDES": ",".join(map(str, sorted(slides or []))),
           "OFFICE_PNG": str(render.resolve()) if render else ""}
    out, timed_out = _office.run(_MEASURE_PS, "POWERPNT", env)
    if timed_out:
        return None, "PowerPoint did not answer in time (a hidden dialog?); it was stopped"
    shapes, size, pngs = {}, None, []
    for line in out.splitlines():
        if line.startswith("J "):
            d = json.loads(line[2:])
            shapes[(int(d["s"]), int(d["id"]))] = d
        elif line.startswith("P "):
            d = json.loads(line[2:])
            size = (float(d["w"]), float(d["h"]))
        elif line.startswith("R "):
            pngs.append(line[2:].strip())
    if size is None:
        err = [ln.strip() for ln in out.splitlines() if ln.strip()]
        return None, "PowerPoint could not open the file: " + (err[0][:200] if err else "no output")
    return (shapes, size, pngs), ""


def apply_measured(items: list[Item], m: dict) -> None:
    for it in items:
        d = m.get((it.slide, it.id))
        if not d:
            continue
        it.box = Box(float(d["l"]), float(d["t"]), float(d["w"]), float(d["h"]))
        if it.kind == "table" and "th" in d:
            it.need_h, it.room_h = float(d["th"]), it.box.h
            it.text_box = Box(it.box.l, it.box.t, it.box.w, float(d["th"]))
        elif "th" in d and it.kind == "text":
            tl, tt, tw, th = float(d["tl"]), float(d["tt"]), float(d["tw"]), float(d["th"])
            turn = it.rot % 180
            if turn and abs(turn - 90) > 0.5:
                estimate(it)          # PowerPoint gives a turned text's bounds as drawn: only 90 can be undone
                continue
            if turn:                  # turned a quarter: width and height come back swapped
                cx, cy = tl + tw / 2, tt + th / 2
                tl, tt, tw, th = cx - th / 2, cy - tw / 2, th, tw
            it.text_box = Box(tl, tt, tw, th)
            it.need_h = th
            it.room_h = it.box.h - float(d.get("mt", 0)) - float(d.get("mb", 0))
            it.need_w, it.room_w = tw, it.box.w      # a line past the insets is still inside the shape
            it.wrap = int(d.get("wrap", -1) or 0) != 0
            it.autosize = {1: "shape", 2: "shrink"}.get(int(d.get("auto") or 0), "")
            import base64
            it.lines = [base64.b64decode(x).decode("utf-8", "replace") for x in (d.get("lines") or [])]


# -- measuring the text: estimate --------------------------------------------------------------

def _sz(el) -> float | None:
    """Font size in points set on a run/paragraph property element, if any."""
    if el is not None and el.get("sz"):
        return int(el.get("sz")) / 100
    return None


def level_of(p) -> int:
    """A paragraph's outline level, read without changing it (python-pptx's paragraph.level adds an
    empty a:pPr to a paragraph that has none, so reading the deck would edit it)."""
    ppr = p._p.find("a:pPr", _NS)
    return int(ppr.get("lvl", "0")) if ppr is not None else 0


def run_size(r) -> float | None:
    """A run's own size in pt, read without the a:rPr python-pptx's run.font adds."""
    return _sz(r._r.find("a:rPr", _NS))


def _style_size(sh, level: int) -> float | None:
    """The size a placeholder or text box inherits: its own list style, then the layout's and
    the master's placeholder of the same kind, then the master's title/body/other text style."""
    lvl = f"a:lvl{level + 1}pPr/a:defRPr"
    own = sh._element.find(f".//p:txBody/a:lstStyle/{lvl}", _NS)
    if _sz(own):
        return _sz(own)
    if not getattr(sh, "is_placeholder", False):
        return None
    try:
        layout_ph = sh._base_placeholder
    except Exception:
        layout_ph = None
    seen = 0
    while layout_ph is not None and seen < 3:
        e = layout_ph._element.find(f".//p:txBody/a:lstStyle/{lvl}", _NS)
        if _sz(e):
            return _sz(e)
        try:
            layout_ph = layout_ph._base_placeholder
        except Exception:
            layout_ph = None
        seen += 1
    try:
        master = sh.part.slide.slide_layout.slide_master
    except Exception:
        return None
    ph_type = str(sh.placeholder_format.type)
    style = "titleStyle" if "TITLE" in ph_type else "bodyStyle" if ("BODY" in ph_type or "OBJECT" in ph_type) else "otherStyle"
    e = master._element.find(f"p:txStyles/p:{style}/{lvl}", _NS)
    return _sz(e)


def _ppr_chain(sh, p_el, level: int) -> list:
    """Paragraph property elements that apply to a paragraph, nearest first: its own pPr, the
    shape's list style, the layout's and master's placeholder of the same kind, then the
    master's text style (placeholders) or the presentation's default text style (text boxes)."""
    lvl = f"a:lvl{level + 1}pPr"
    out = []
    own = p_el.find("a:pPr", _NS)
    if own is not None:
        out.append(own)
    e = sh._element.find(f".//p:txBody/a:lstStyle/{lvl}", _NS)
    if e is not None:
        out.append(e)
    if getattr(sh, "is_placeholder", False):
        try:
            base = sh._base_placeholder
        except Exception:
            base = None
        for _ in range(3):
            if base is None:
                break
            e = base._element.find(f".//p:txBody/a:lstStyle/{lvl}", _NS)
            if e is not None:
                out.append(e)
            try:
                base = base._base_placeholder
            except Exception:
                base = None
        try:
            master = sh.part.slide.slide_layout.slide_master
            ph_type = str(sh.placeholder_format.type)
            style = ("titleStyle" if "TITLE" in ph_type and "SUB" not in ph_type
                     else "bodyStyle" if any(k in ph_type for k in ("BODY", "OBJECT", "SUBTITLE")) else "otherStyle")
            e = master._element.find(f"p:txStyles/p:{style}/{lvl}", _NS)
            if e is not None:
                out.append(e)
        except Exception:
            pass
    else:
        try:
            pres = sh.part.package.presentation_part._element
            e = pres.find(f"p:defaultTextStyle/{lvl}", _NS)
            if e is not None:
                out.append(e)
        except Exception:
            pass
    return out


def _first(chain, fn):
    for e in chain:
        v = fn(e)
        if v is not None:
            return v
    return None


def _spacing(e, tag: str):
    """a:spcBef / a:spcAft / a:lnSpc on e as ("pt", points) or ("pct", fraction), else None."""
    s = e.find(f"a:{tag}", _NS)
    if s is None:
        return None
    pts, pct = s.find("a:spcPts", _NS), s.find("a:spcPct", _NS)
    if pts is not None:
        return ("pt", int(pts.get("val")) / 100)
    if pct is not None:
        return ("pct", int(pct.get("val")) / 100000)
    return None


LINE_HEIGHT = 1.2      # a line's height as a multiple of the font size, before line spacing


def _line_height(sh) -> float:
    return LINE_HEIGHT


# Average advance of a character, in em, by font and class, measured in PowerPoint at 20 pt:
# lower, upper, digit, space, kanji, kana, Japanese punctuation, ASCII punctuation.
# A font not listed is treated as a slightly wide Yu Gothic, so an unknown font errs towards
# reporting text as too long rather than missing it.
FONT_WIDTHS = {
    "calibri": (0.464, 0.561, 0.517, 0.225, 1.012, 1.011, 1.028, 0.377),
    "calibri light": (0.457, 0.553, 0.517, 0.225, 1.012, 1.011, 1.028, 0.369),
    "arial": (0.503, 0.689, 0.57, 0.275, 1.014, 1.014, 1.034, 0.407),
    "segoe ui": (0.498, 0.623, 0.551, 0.275, 1.014, 1.014, 1.034, 0.392),
    "游ゴシック": (0.52, 0.68, 0.571, 0.287, 1.015, 1.014, 1.036, 0.447),
    "yu gothic": (0.52, 0.68, 0.571, 0.287, 1.015, 1.014, 1.036, 0.447),
    "游ゴシック light": (0.477, 0.645, 0.552, 0.287, 1.015, 1.014, 1.036, 0.408),
    "yu gothic light": (0.477, 0.645, 0.552, 0.287, 1.015, 1.014, 1.036, 0.408),
    "yu gothic ui": (0.498, 0.623, 0.551, 0.275, 1.014, 0.765, 0.762, 0.392),
    "メイリオ": (0.554, 0.687, 0.636, 0.337, 1.018, 1.017, 1.042, 0.524),
    "meiryo": (0.554, 0.687, 0.636, 0.337, 1.018, 1.017, 1.042, 0.524),
    "meiryo ui": (0.554, 0.687, 0.636, 0.337, 1.018, 0.771, 0.77, 0.524),
    "ｍｓ ｐゴシック": (0.469, 0.625, 0.515, 0.306, 1.016, 0.892, 0.579, 0.38),
    "ms pgothic": (0.469, 0.625, 0.515, 0.306, 1.016, 0.892, 0.579, 0.38),
    "ｍｓ ゴシック": (0.509, 0.519, 0.525, 0.5, 1.026, 1.025, 1.062, 0.562),
    "ms gothic": (0.509, 0.519, 0.525, 0.5, 1.026, 1.025, 1.062, 0.562),
    "biz udpゴシック": (0.631, 0.774, 0.766, 0.331, 1.017, 0.944, 0.566, 0.528),
    "biz udゴシック": (0.509, 0.519, 0.525, 0.5, 1.026, 1.025, 1.062, 0.562),
    "游明朝": (0.491, 0.721, 0.557, 0.262, 1.014, 1.013, 1.033, 0.467),
    "yu mincho": (0.491, 0.721, 0.557, 0.262, 1.014, 1.013, 1.033, 0.467),
    "ｍｓ ｐ明朝": (0.46, 0.65, 0.515, 0.306, 1.016, 0.876, 0.579, 0.417),
    "ｍｓ 明朝": (0.509, 0.519, 0.525, 0.5, 1.026, 1.025, 1.062, 0.562),
    "times new roman": (0.45, 0.678, 0.512, 0.25, 1.013, 1.012, 1.031, 0.391),
    "century": (0.523, 0.738, 0.57, 0.275, 1.014, 1.014, 1.034, 0.4),
    "verdana": (0.57, 0.7, 0.655, 0.35, 1.018, 1.018, 1.044, 0.546),
    "tahoma": (0.497, 0.62, 0.559, 0.312, 1.016, 1.016, 1.039, 0.461),
}
_UNKNOWN = tuple(round(v * 1.04, 3) for v in FONT_WIDTHS["游ゴシック"])


def _widths(font: str | None) -> tuple:
    if not font:            # the theme leaves it to Office: Yu Gothic in current Japanese Office
        return FONT_WIDTHS["游ゴシック"]
    key = font.strip().lower()
    return FONT_WIDTHS.get(key) or _learned().get(key) or _UNKNOWN


# -- fonts not in the table: measured once in PowerPoint and remembered --------------------------

_SAMPLES = ("revenuegrewyearonyeardrivenbynewcustomersandbetterservice", "ABCDEFGHIJKLMNOPQRSTUVWXYZ",
            "01234567890123456789", "a a a a a a a a a a a a a a a a a a a a a", "aaaaaaaaaaaaaaaaaaaaa",
            "当社売上前年比増加新規顧客獲得改善寄与", "あいうえおかきくけこさしすせそアイウエオ", "、。（）「」・：", ".,()-/:%")


def _cache_file() -> Path:
    import os
    if os.environ.get("OFFICE_EDIT_FONT_CACHE"):          # tests keep their own
        return Path(os.environ["OFFICE_EDIT_FONT_CACHE"])
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".cache")
    return Path(base) / "office-edit" / "font-widths.json"


def _learned() -> dict:
    cache = getattr(_learned, "data", None)
    if cache is None:
        try:
            cache = {k: tuple(v) for k, v in json.loads(_cache_file().read_text(encoding="utf-8")).items()}
        except (OSError, ValueError):
            cache = {}
        _learned.data = cache
    return cache


def fonts_in(prs) -> set[str]:
    """Typefaces a deck names: the theme's, and those set on text in its slides, layouts and masters."""
    names = set()
    parts = [s.part for s in prs.slides] + [l.part for m in prs.slide_masters for l in m.slide_layouts] \
        + [m.part for m in prs.slide_masters]
    for part in parts:
        for tag in ("latin", "ea"):
            for e in part._element.iter(f"{{{_NS['a']}}}{tag}"):
                t = (e.get("typeface") or "").strip()
                if t and not t.startswith("+"):
                    names.add(t)
    for m in prs.slide_masters:
        try:
            names.update(v for v in _theme_fonts_of(m).values() if v)
        except Exception:
            pass
    return names


def learn_fonts(prs) -> list[str]:
    """Measure, in PowerPoint, the fonts of this deck that the width table does not have, and
    remember them for later runs. Returns the fonts measured; [] without PowerPoint."""
    unknown = sorted(f for f in fonts_in(prs) if f.lower() not in FONT_WIDTHS and f.lower() not in _learned())
    if not unknown or not _office.available():
        return []
    import tempfile
    from pptx import Presentation
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.util import Cm, Pt
    deck = Presentation()
    keys, slide, k = [], None, 0
    for font in unknown:
        for i, text in enumerate(_SAMPLES):
            if k % 25 == 0:
                slide = deck.slides.add_slide(deck.slide_layouts[6])
            tb = slide.shapes.add_textbox(Cm(0.2), Cm(0.2 + (k % 25) * 0.7), Cm(45), Cm(1))
            tf = tb.text_frame
            tf.word_wrap, tf.auto_size = False, MSO_AUTO_SIZE.NONE
            r = tf.paragraphs[0].add_run()
            r.text, r.font.size, r.font.name = text, Pt(20), font
            rpr = r._r.get_or_add_rPr()
            rpr.append(rpr.makeelement(f"{{{_NS['a']}}}ea", {"typeface": font}))
            keys.append((len(deck.slides), tb.shape_id, font, i))
            k += 1
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "fonts.pptx"
        deck.save(path)
        measured, _ = measure_powerpoint(path, None, None)
    if not measured:
        return []
    widths = {}
    for n, sid, font, i in keys:
        d = measured[0].get((n, sid))
        if d and "tw" in d:
            widths.setdefault(font, {})[i] = float(d["tw"]) / 20
    learned = _learned()
    done = []
    for font, w in widths.items():
        if len(w) < len(_SAMPLES):
            continue
        a = w[4] / len(_SAMPLES[4])
        space = (w[3] - _SAMPLES[3].count("a") * a) / _SAMPLES[3].count(" ")
        learned[font.lower()] = (round(w[0] / len(_SAMPLES[0]), 3), round(w[1] / 26, 3), round(w[2] / 20, 3),
                                 round(max(space, 0.1), 3), round(w[5] / len(_SAMPLES[5]), 3),
                                 round(w[6] / len(_SAMPLES[6]), 3), round(w[7] / len(_SAMPLES[7]), 3),
                                 round(w[8] / len(_SAMPLES[8]), 3))
        done.append(font)
    if done:
        f = _cache_file()
        try:
            f.parent.mkdir(parents=True, exist_ok=True)
            tmp = f.with_suffix(".tmp")
            tmp.write_text(json.dumps(learned, ensure_ascii=False, indent=0), encoding="utf-8")
            tmp.replace(f)
        except OSError:
            pass
    return done


def _char_class(c: str) -> int | None:
    """Index into a FONT_WIDTHS entry, or None for a character the East Asian font draws."""
    o = ord(c)
    if "a" <= c <= "z":
        return 0
    if "A" <= c <= "Z":
        return 1
    if "0" <= c <= "9":
        return 2
    if c == " ":
        return 3
    if o < 0x2E80:
        return 7 if c in ".,:;!?()[]{}-_/%'\"&*+=<>@#$^|~`" else 0
    return None


def _east_class(c: str) -> int:
    o = ord(c)
    if 0x3040 <= o <= 0x30FF or 0xFF66 <= o <= 0xFF9F:
        return 5                      # kana
    if 0x3000 <= o <= 0x303F or 0xFF01 <= o <= 0xFF0F or 0xFF1A <= o <= 0xFF20:
        return 6                      # Japanese punctuation and full-width symbols
    return 4                          # kanji and other full-width characters


def char_em(c: str, latin: str | None, east: str | None) -> float:
    k = _char_class(c)
    if k is not None:
        return _widths(latin)[k]
    w = _widths(east)
    return w[_east_class(c)] if unicodedata.east_asian_width(c) in ("W", "F", "A") else w[0]


WRAP_MARGIN = 0.97     # share of a line's width the estimate fills before wrapping

# Japanese line breaking (kinsoku): these never start a line, these never end one
_NO_START = set("、。，．・：；？！‐ー～…‥）〕］｝〉》」』】ゝゞヽヾぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ％!%),.:;?]}")
_NO_END = set("（〔［｛〈《「『【([{")


def _units(pieces):
    """Group characters the way PowerPoint keeps them together on a line: a Latin word, a
    full-width character with the punctuation that may not start a line after it (and the
    opening bracket that may not end one before it). [(width, is_space, newline)]"""
    out, word, pending_open = [], 0.0, 0.0
    for c, size, lat, ea in pieces:
        if c in "\v\n":
            if word:
                out.append([word, False, False]); word = 0.0
            out.append([0.0, False, True])
            continue
        w = char_em(c, lat, ea) * size
        latin_word = _char_class(c) not in (None, 3) and c not in _NO_END
        if c == " ":
            if word:
                out.append([word, False, False]); word = 0.0
            out.append([w, True, False])
        elif latin_word:
            word += w
        else:
            if word:
                out.append([word, False, False]); word = 0.0
            if c in _NO_END:
                pending_open += w
            elif c in _NO_START and out and not out[-1][1] and not out[-1][2]:
                out[-1][0] += w
            else:
                out.append([w + pending_open, False, False]); pending_open = 0.0
    if word:
        out.append([word, False, False])
    if pending_open:
        out.append([pending_open, False, False])
    return out


def wrap_lines(pieces, line_w: float, start: float, wrap: bool) -> tuple[int, float]:
    """(lines, widest line) for a paragraph's characters in a line line_w wide. Widths are
    averages per character class, so a line that nearly fits is taken to wrap: missing an
    overflow is worse than reporting one line too many."""
    line_w *= WRAP_MARGIN
    lines, x, widest = 1, start, 0.0
    for w, space, newline in _units(pieces):
        if newline:
            widest, lines, x = max(widest, x), lines + 1, 0.0
            continue
        if wrap and x + w > line_w and x > 0 and not space:   # a space at a line's end hangs
            widest, lines, x = max(widest, x), lines + 1, 0.0
        while wrap and w > line_w:                              # a word longer than the line
            widest, lines, w = line_w, lines + 1, w - line_w
        x += w
    return lines, max(widest, x)


def _theme_fonts_of(master) -> dict:
    from lxml import etree
    theme = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme"))
    root = etree.fromstring(theme.blob, etree.XMLParser(resolve_entities=False, no_network=True))
    out = {}
    for kind, tag in (("mn", "minorFont"), ("mj", "majorFont")):
        f = root.find(f".//a:fontScheme/a:{tag}", _NS)
        if f is None:
            continue
        lat, ea = f.find("a:latin", _NS), f.find("a:ea", _NS)
        out[f"+{kind}-lt"] = lat.get("typeface") if lat is not None else None
        out[f"+{kind}-ea"] = ea.get("typeface") if ea is not None and ea.get("typeface") else None
    return out


def _theme_fonts(sh) -> dict:
    """{"+mn-lt": ..., "+mn-ea": ..., "+mj-lt": ..., "+mj-ea": ...} from the slide's theme."""
    cache = getattr(_theme_fonts, "cache", None)
    if cache is None:
        cache = _theme_fonts.cache = {}
    try:
        master = sh.part.slide.slide_layout.slide_master
    except Exception:
        try:
            master = sh.part.package.presentation_part.presentation.slide_masters[0]
        except Exception:
            return {}
    key = id(master.part)
    if key in cache:
        return cache[key]
    out = {}
    try:
        from lxml import etree
        theme = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme"))
        root = etree.fromstring(theme.blob, etree.XMLParser(resolve_entities=False, no_network=True))
        for kind, tag in (("mn", "minorFont"), ("mj", "majorFont")):
            f = root.find(f".//a:fontScheme/a:{tag}", _NS)
            if f is None:
                continue
            lat, ea = f.find("a:latin", _NS), f.find("a:ea", _NS)
            out[f"+{kind}-lt"] = lat.get("typeface") if lat is not None else None
            # An empty East Asian font means Office's own default; PowerPoint does not take the
            # theme's script="Jpan" entry for it (measured), so it stays unknown and is
            # estimated on the wide side.
            out[f"+{kind}-ea"] = ea.get("typeface") if ea is not None and ea.get("typeface") else None
    except Exception:
        pass
    cache[key] = out
    return out


def _run_fonts(sh, rpr, chain) -> tuple[str | None, str | None]:
    """(Latin font, East Asian font) of a run: its own, the paragraph style's, then the theme's
    (headings for a title placeholder, body text otherwise)."""
    def pick(tag):
        for e in ([rpr] if rpr is not None else []) + [c.find("a:defRPr", _NS) for c in chain]:
            if e is None:
                continue
            f = e.find(f"a:{tag}", _NS)
            if f is not None and f.get("typeface"):
                return f.get("typeface")
        return None
    title = getattr(sh, "is_placeholder", False) and "TITLE" in str(sh.placeholder_format.type) \
        and "SUB" not in str(sh.placeholder_format.type)
    theme = _theme_fonts(sh)
    lat, ea = pick("latin"), pick("ea")
    kind = "mj" if title else "mn"
    lat = theme.get(lat, lat) if lat and lat.startswith("+") else lat or theme.get(f"+{kind}-lt")
    ea = theme.get(ea, ea) if ea and ea.startswith("+") else ea or theme.get(f"+{kind}-ea")
    return lat, ea


def estimate(it: Item) -> None:
    """Height the text needs: each run's size and fonts (its own, else inherited, else 18 pt),
    character widths from FONT_WIDTHS (or widths learned in PowerPoint), the template's line
    and paragraph spacing and indents, whole English words and Japanese line-break rules, and
    the box's insets."""
    sh = getattr(it, "_shape", None)
    if sh is not None and it.kind == "table":
        estimate_table(it)
        return
    if sh is None or it.kind != "text":
        return
    tf = sh.text_frame
    body = tf._txBody.find("a:bodyPr", _NS)
    ins = {k: int(body.get(k)) / EMU_PT if body is not None and body.get(k) else d
           for k, d in (("lIns", 7.2), ("rIns", 7.2), ("tIns", 3.6), ("bIns", 3.6))}
    scale = 1.0
    norm = body.find("a:normAutofit", _NS) if body is not None else None
    if norm is not None and norm.get("fontScale"):
        scale = int(norm.get("fontScale")) / 100000
    wrap = body is None or body.get("wrap") != "none"
    width = max(it.box.w - ins["lIns"] - ins["rIns"], 1.0)
    need, used = 0.0, 0.0
    paras = tf.paragraphs
    line_h = _line_height(sh)
    for i, p in enumerate(paras):
        chain = _ppr_chain(sh, p._p, level_of(p))
        base = _first(chain, lambda e: _sz(e.find("a:defRPr", _NS))) or _style_size(sh, level_of(p)) or 18.0
        # each run in its own size and fonts; a line is as tall as its largest text
        pieces = []
        for child in p._p:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "br":
                pieces.append(("\n", base, None, None))
            elif tag in ("r", "fld"):
                rpr = child.find("a:rPr", _NS)
                rsize = (_sz(rpr) or base) * scale
                lat, ea = _run_fonts(sh, rpr, chain)
                t = child.find("a:t", _NS)
                pieces += [(c, rsize, lat, ea) for c in (t.text or "" if t is not None else "")]
        size = max((pc[1] for pc in pieces), default=base * scale)
        mar_l = _first(chain, lambda e: int(e.get("marL")) / EMU_PT if e.get("marL") else None) or 0.0
        first = _first(chain, lambda e: int(e.get("indent")) / EMU_PT if e.get("indent") else None) or 0.0
        line_w = max(width - mar_l, size)
        lines, widest = wrap_lines(pieces, line_w, max(0.0, first), wrap)
        used = max(used, widest + mar_l)
        ln = _first(chain, lambda e: _spacing(e, "lnSpc"))
        one = ln[1] if ln and ln[0] == "pt" else size * line_h * (ln[1] if ln else 1.0)
        need += lines * one
        if i:                                   # space before the first paragraph is not drawn
            bef = _first(chain, lambda e: _spacing(e, "spcBef"))
            need += (bef[1] if bef[0] == "pt" else bef[1] * size * line_h) if bef else 0.0
        if i < len(paras) - 1:
            aft = _first(chain, lambda e: _spacing(e, "spcAft"))
            need += (aft[1] if aft[0] == "pt" else aft[1] * size * line_h) if aft else 0.0
    it.need_h = need
    it.room_h = it.box.h - ins["tIns"] - ins["bIns"]
    it.estimated = True
    anchor = body.get("anchor") if body is not None else None
    top = it.box.t + ins["tIns"]
    if anchor == "ctr":
        top = it.box.t + it.box.h / 2 - need / 2
    elif anchor == "b":
        top = it.box.b - ins["bIns"] - need
    align = tf.paragraphs[0]._p.find("a:pPr", _NS) if tf.paragraphs else None
    algn = align.get("algn") if align is not None else None
    it.need_w, it.room_w, it.wrap = used, it.box.w, wrap   # past the insets is still inside the shape
    used = min(used, width) if wrap else used
    left = it.box.l + ins["lIns"] + {"ctr": (width - used) / 2, "r": width - used}.get(algn, 0)
    it.text_box = Box(left, top, used, need)
    if body is not None and body.find("a:spAutoFit", _NS) is not None:
        it.autosize = "shape"
    elif norm is not None:
        it.autosize = "shrink"


def _cell_need(sh, tc, width: float) -> float:
    """Height a table cell's text needs at the cell's width, insets included."""
    def ins(k, d):
        v = tc.find("a:tcPr", _NS)
        return int(v.get(k)) / EMU_PT if v is not None and v.get(k) else d
    room = max(width - ins("marL", 7.2) - ins("marR", 7.2), 1.0)
    need = 0.0
    for p in tc.iter(f"{{{_NS['a']}}}p"):
        pieces = []
        for child in p:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "br":
                pieces.append(("\n", 18.0, None, None))
            elif tag in ("r", "fld"):
                rpr = child.find("a:rPr", _NS)
                lat, ea = _run_fonts(sh, rpr, [])
                t = child.find("a:t", _NS)
                pieces += [(c, _sz(rpr) or 18.0, lat, ea) for c in (t.text or "" if t is not None else "")]
        end = p.find("a:endParaRPr", _NS)
        size = max((pc[1] for pc in pieces), default=_sz(end) or 18.0)
        lines, _ = wrap_lines(pieces, room, 0.0, True)
        need += lines * size * LINE_HEIGHT
    return need + ins("marT", 3.6) + ins("marB", 3.6)


def estimate_table(it: Item) -> None:
    """A table's height once each row has grown to fit its cells' text, as PowerPoint grows
    them: a row is never lower than set, and taller when a cell's text needs it."""
    tbl = it._shape.table._tbl
    cols = [int(g.get("w", "0")) / EMU_PT for g in tbl.findall("a:tblGrid/a:gridCol", _NS)]
    rows = tbl.findall("a:tr", _NS)
    heights = [int(tr.get("h", "0")) / EMU_PT for tr in rows]
    for r, tr in enumerate(rows):
        c = 0
        for tc in tr.findall("a:tc", _NS):
            span = int(tc.get("gridSpan", "1"))
            down = int(tc.get("rowSpan", "1"))
            if not (tc.get("hMerge") or tc.get("vMerge")):
                need = _cell_need(it._shape, tc, sum(cols[c:c + span]))
                have = sum(heights[r:r + down])
                if need > have:                   # the last row it spans grows
                    heights[min(r + down, len(heights)) - 1] += need - have
            c += 1                                # a cell covered by a merge is still listed in the row
    it.need_h, it.room_h, it.estimated = sum(heights), it.box.h, True
    it.text_box = Box(it.box.l, it.box.t, it.box.w, max(sum(heights), it.box.h))


# -- judging -----------------------------------------------------------------------------------

CONTENT = ("text", "picture", "table", "chart", "graphic")


def overflow_line(it: Item) -> str | None:
    if it.kind not in ("text", "table") or not it.text_box:
        return None
    wide = None
    if it.kind == "text" and not it.wrap and it.room_w > 0 \
            and it.need_w > (it.room_w * (1 + EST_TOL) if it.estimated else it.room_w) + SIDE_TOL_PT:
        how = "estimated" if it.estimated else "measured by PowerPoint"
        wide = (f"Text wider than its box: {it.label()} has a line {it.need_w:.0f} pt wide, the box is "
                f"{max(it.room_w, 0):.0f} pt and set not to wrap, so the line runs out sideways ({how})")
    tall = _tall_line(it)
    return "; ".join(x for x in (tall, wide) if x) or None


def _tall_line(it: Item) -> str | None:
    if it.estimated:
        if it.need_h <= it.room_h * (1 + EST_TOL):
            return None
    elif it.need_h <= it.room_h + FIT_TOL_PT:
        return None
    how = "estimated" if it.estimated else "measured by PowerPoint"
    what = "Table grows past its frame" if it.kind == "table" else "Text does not fit"
    grow = {"shape": " (the box is set to grow with its text, which PowerPoint does when the text is next edited)",
            "shrink": " (the box is set to shrink its text to fit)"}.get(it.autosize, "")
    return (f"{what}: {it.label()} needs {it.need_h:.0f} pt, the box gives {max(it.room_h, 0):.0f} pt "
            f"({how}){grow}")


def judge(items: list[Item], width: float, height: float, rep: Report) -> None:
    by_slide: dict[int, list[Item]] = {}
    for it in items:
        by_slide.setdefault(it.slide, []).append(it)
    for n, its in by_slide.items():
        probs, tops = [], []
        over: dict[int, str] = {}
        for it in its:
            msg = overflow_line(it)
            if msg:
                over[it.id] = msg
        content = [it for it in its if it.kind in CONTENT]
        runs_over: dict[int, list[str]] = {}
        for i, a in enumerate(content):
            for b in content[i + 1:]:
                # what is drawn must meet: two transparent text boxes whose frames overlap while
                # their text stays apart are fine
                ew, eh = a.ink.inter(b.ink)
                if not (ew > TOUCH_PT and eh > TOUCH_PT):
                    continue
                iw, ih = a.box.inter(b.box)
                if not (iw > TOUCH_PT and ih > TOUCH_PT):
                    # the frames are apart: only text spilling out of its box reaches the other shape
                    for x, y in ((a, b), (b, a)):
                        xw, xh = x.ink.inter(y.ink)
                        if x.text_box and not x.box.contains(x.text_box) and xw > TOUCH_PT and xh > TOUCH_PT:
                            runs_over.setdefault(x.id, []).append(y.label())
                    continue
                iw, ih = ew, eh
                outer, inner = (a, b) if a.box.contains(b.box) else (b, a) if b.box.contains(a.box) else (None, None)
                if outer is not None and outer.kind == "picture" and inner.kind in ("text", "picture"):
                    tops.append(f"{inner.label()} lies on picture {outer.label()}")
                    continue
                if outer is not None and outer.kind == "text" and inner.kind == "text" and outer.group and outer.group == inner.group:
                    continue
                probs.append(f"Overlap: {a.label()} and {b.label()} overlap by "
                             f"{min(iw, a.box.w, b.box.w):.0f} x {min(ih, a.box.h, b.box.h):.0f} pt")
        for it in its:
            if it.id in over:
                line = over.pop(it.id)
                if it.id in runs_over:
                    line += "; it runs over " + ", ".join(dict.fromkeys(runs_over[it.id]))
                probs.insert(0, line)
            elif it.id in runs_over:
                probs.insert(0, f"Text spills out of {it.label()} and runs over "
                             + ", ".join(dict.fromkeys(runs_over[it.id])))
        for it in its:
            if it.kind in ("line", "plain") and not it.text.strip():
                continue
            e = it.ink
            if e.r < 0 or e.b < 0 or e.l > width or e.t > height:
                probs.append(f"Outside the slide: {it.label()} is not on the slide at all (not shown in the show)")
                continue
            past = [(f"{-e.l:.0f} pt past the left edge", -e.l), (f"{e.r - width:.0f} pt past the right edge", e.r - width),
                    (f"{-e.t:.0f} pt past the top edge", -e.t), (f"{e.b - height:.0f} pt past the bottom edge", e.b - height)]
            past = [s for s, v in past if v > TOUCH_PT]
            if past:
                probs.append(f"Off the slide: {it.label()} reaches " + ", ".join(past))
        if probs:
            rep.problems[n] = probs
        if tops:
            rep.on_top[n] = tops


# -- worth a look: line breaks a reader trips on, shadows nobody asked for ---------------------------

_NO_LINE_START = set("、。，．・：；？！ー）」』】〕〉》］｝ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ%）,.:;?!)]}")


def _kana(c: str) -> bool:
    return "\u30a0" <= c <= "\u30ff" or c == "ー"


def line_breaks(it: Item) -> list[str]:
    """Breaks PowerPoint made that a reader stumbles on, from the lines it laid out: a line that
    starts with a mark that may not start one (、 。 ）), a katakana or Latin word cut in two, and
    a paragraph whose last line holds one or two characters. Breaks that only read badly (between
    a word and its particle) need a person; this finds the mechanical ones."""
    out = []
    paras, cur = [], []
    for line in it.lines:
        cur.append(line.rstrip("\r\n\v"))
        if line.endswith(("\r", "\n")):
            paras.append(cur)
            cur = []
    if cur:
        paras.append(cur)
    for para in paras:
        para = [x for x in para if x.strip()]
        for a, b in zip(para, para[1:]):
            a_end, b_start = a.rstrip()[-1:], b.lstrip()[:1]
            if not a_end or not b_start:
                continue
            if b_start in _NO_LINE_START:
                out.append(f"a line starts with {b_start!r}: ...{a[-8:]} / {b[:8]}...")
            elif _kana(a_end) and _kana(b_start) and not a.endswith(" "):
                out.append(f"a katakana word is cut at the line end: ...{a[-6:]} / {b[:6]}...")
            elif a_end.isascii() and a_end.isalnum() and b_start.isascii() and b_start.isalnum() and not a.endswith(" "):
                out.append(f"a word is cut at the line end: ...{a[-8:]} / {b[:8]}...")
        if len(para) > 1 and 0 < len(para[-1].strip()) <= 2:
            out.append(f"the last line holds only {para[-1].strip()!r}: ...{para[-2][-8:]} / {para[-1].strip()}")
    return [f"Line break in {it.label()}: {x}; break the line yourself where the meaning breaks, or reword"
            for x in out]


def _theme_shadow_styles(slide) -> set[int]:
    """Which of the theme's effect styles (1-based, as p:style/a:effectRef idx names them) draw a shadow."""
    from lxml import etree
    try:
        master = slide.slide_layout.slide_master
        theme = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme"))
        root = etree.fromstring(theme.blob, etree.XMLParser(resolve_entities=False, no_network=True))
    except Exception:
        return set()
    styles = root.findall(".//a:effectStyleLst/a:effectStyle", _NS)
    return {k for k, st in enumerate(styles, start=1)
            if st.find(".//a:outerShdw", _NS) is not None or st.find(".//a:prstShdw", _NS) is not None}


def shadows(slide, n: int) -> list[str]:
    """Shapes drawn with a shadow: their own, or the theme's through p:style (python-pptx gives
    every shape it draws the theme's style, shadow included). Often not meant."""
    themed = _theme_shadow_styles(slide)
    out = []
    for sh in slide.shapes:
        el = sh._element
        own = el.find("p:spPr/a:effectLst", _NS)
        if own is not None:
            if own.find("a:outerShdw", _NS) is not None or own.find("a:prstShdw", _NS) is not None:
                out.append(f"Shadow on \"{sh.name}\" (id {sh.shape_id}): set on the shape")
            continue                      # an effect list of its own, even empty, replaces the theme's
        ref = el.find("p:style/a:effectRef", _NS)
        if ref is not None and int(ref.get("idx", "0")) in themed:
            out.append(f"Shadow on \"{sh.name}\" (id {sh.shape_id}): from the theme's style; deck.py add_shape "
                       "draws without it, or remove the shape's p:style")
    return out


# -- running -----------------------------------------------------------------------------------

def check(src: Path, slides: set[int] | None = None, engine: str = "auto", render: Path | None = None) -> Report:
    from pptx import Presentation
    prs = Presentation(src)
    width, height = prs.slide_width / EMU_PT, prs.slide_height / EMU_PT
    items: list[Item] = []
    for n, slide in enumerate(prs.slides, start=1):
        if slides is not None and n not in slides:
            continue
        items += collect(slide, n)
    rep = Report(engine="estimate", slides=len(prs.slides), width=width, height=height)
    deck_level = section_problems(prs)
    if deck_level:
        rep.problems[0] = deck_level             # 0: the deck as a whole, not one slide
    measured = None
    if engine == "estimate" and _office.available():
        learned = learn_fonts(prs)     # PowerPoint is here: measure the fonts the table lacks once
        if learned:
            rep.notes.append("measured in PowerPoint and remembered: " + ", ".join(learned))
    if engine in ("auto", "office") and _office.available():
        if render:
            render.mkdir(parents=True, exist_ok=True)
        measured, why = measure_powerpoint(src, slides, render)
        if measured is None:
            rep.notes.append(why + "; text heights are estimated instead")
    elif engine == "office":
        rep.notes.append("PowerPoint is only reachable on Windows; text heights are estimated instead")
    if measured:
        shapes, (width, height), rep.renders = measured
        rep.width, rep.height, rep.engine = width, height, "powerpoint"
        apply_measured(items, shapes)
    else:
        for it in items:
            estimate(it)
        if render:
            rep.notes.append("--render needs PowerPoint; no pictures were made")
    judge(items, rep.width, rep.height, rep)
    for n, slide in enumerate(prs.slides, start=1):
        if slides is None or n in slides:
            found = shadows(slide, n)
            if found:
                rep.look.setdefault(n, []).extend(found)
    if measured:
        for it in items:
            if it.kind == "text" and it.lines:
                found = line_breaks(it)
                if found:
                    rep.look.setdefault(it.slide, []).extend(found)
    else:
        rep.notes.append("line breaks are checked only with PowerPoint, which lays the lines out")
    for it in items:
        if it.kind == "graphic":
            rep.unchecked.append(f"slide {it.slide}: {it.label()} (SmartArt or an embedded object: its text is not measured)")
        elif it.kind == "chart":
            rep.unchecked.append(f"slide {it.slide}: {it.label()} (chart: its labels are not measured)")
    return rep


# -- consistency across slides --------------------------------------------------------------------

NEAR_MIN_CM, NEAR_MAX_CM = 0.05, 0.4   # edges this far apart look misaligned rather than placed apart


def _pages(nums) -> str:
    nums = sorted(set(nums))
    return ", ".join(map(str, nums[:12])) + (f" (+{len(nums) - 12})" if len(nums) > 12 else "")


def consistency(prs, slides: set[int] | None = None) -> list[str]:
    """What differs between slides that a reader sees as untidy: titles moved or sized apart from
    the rest, body text in another size, fonts and colours outside the theme, shapes whose
    edges almost line up. Advice, not errors: a difference may be meant."""
    from collections import Counter, defaultdict
    from pptx.enum.shapes import PP_PLACEHOLDER as P
    out: list[str] = []
    title_box = defaultdict(list)     # layout name -> [(slide, box)]
    title_size, body_size = defaultdict(list), defaultdict(list)
    fonts, colours = defaultdict(set), defaultdict(set)
    theme = {}
    for m in prs.slide_masters:
        try:
            theme.update({k: v for k, v in _theme_fonts_of(m).items() if v})
        except Exception:
            pass
    theme_fonts = {v.lower() for v in theme.values()}
    palette = set()
    for m in prs.slide_masters:
        try:
            from lxml import etree
            part = next(r.target_part for r in m.part.rels.values() if r.reltype.endswith("/theme"))
            root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
            for c in root.iter(f"{{{_NS['a']}}}srgbClr", f"{{{_NS['a']}}}sysClr"):
                palette.add((c.get("lastClr") or c.get("val") or "").upper())
        except Exception:
            pass
    for n, slide in enumerate(prs.slides, start=1):
        if slides is not None and n not in slides:
            continue
        for sh in slide.shapes:
            if sh.is_placeholder and sh.placeholder_format.type in (P.TITLE, P.CENTER_TITLE) and sh.left is not None:
                title_box[slide.slide_layout.name].append((n, (sh.left, sh.top, sh.width, sh.height)))
                if sh.has_text_frame and sh.text_frame.text.strip():
                    size = next((r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size), None) \
                        or _style_size(sh, 0)
                    if size:
                        title_size[(slide.slide_layout.name, size)].append(n)
            elif sh.is_placeholder and sh.placeholder_format.type in (P.BODY, P.OBJECT) and sh.has_text_frame \
                    and sh.text_frame.text.strip():
                p0 = next((p for p in sh.text_frame.paragraphs if level_of(p) == 0 and p.text.strip()), None)
                if p0 is not None:
                    size = next((r.font.size.pt for r in p0.runs if r.font.size), None) or _style_size(sh, 0)
                    if size:
                        body_size[(slide.slide_layout.name, size)].append(n)
            for e in sh._element.iter(f"{{{_NS['a']}}}latin", f"{{{_NS['a']}}}ea"):
                t = (e.get("typeface") or "").strip()
                if t and not t.startswith("+") and t.lower() not in theme_fonts:
                    fonts[t].add(n)
            for rpr in sh._element.iter(f"{{{_NS['a']}}}rPr"):
                c = rpr.find("a:solidFill/a:srgbClr", _NS)
                if c is not None and c.get("val", "").upper() not in palette:
                    colours[c.get("val").upper()].add(n)
    for layout, boxes in title_box.items():
        common = Counter(b for _, b in boxes).most_common(1)[0][0] if boxes else None
        moved = [n for n, b in boxes if common and max(abs(x - y) for x, y in zip(b, common)) > 0.2 * 360000]
        if moved and len(boxes) > 2:
            out.append(f"Title placed differently from the other \"{layout}\" slides: slide(s) {_pages(moved)}")
    # sizes are compared between slides of one layout: a title slide's or a section's title is
    # meant to be larger than a content slide's, and two designs in one deck differ on purpose
    for label, by in (("Title", title_size), ("Body text", body_size)):
        layouts = defaultdict(dict)
        for (layout, size), ns in by.items():
            layouts[layout][size] = ns
        for layout, sizes in layouts.items():
            if len(sizes) < 2:
                continue
            main_size = max(sizes, key=lambda k: len(sizes[k]))
            others = "; ".join(f"{k:g} pt on slide(s) {_pages(v)}" for k, v in sorted(sizes.items()) if k != main_size)
            out.append(f"{label} size on \"{layout}\" slides: {main_size:g} pt on most, {others}")
    for f, ns in sorted(fonts.items()):
        out.append(f"Font outside the theme: {f} on slide(s) {_pages(ns)}")
    if colours:
        shown = sorted(colours.items(), key=lambda kv: -len(kv[1]))[:6]
        out.append("Text colours outside the theme palette: "
                   + "; ".join(f"#{c} on slide(s) {_pages(v)}" for c, v in shown))
    no_alt = defaultdict(list)
    for n, slide in enumerate(prs.slides, start=1):
        if slides is not None and n not in slides:
            continue
        for sh in slide.shapes:
            if sh._element.tag == f"{{{_NS['p']}}}pic":
                nv = sh._element.find(".//p:cNvPr", _NS)
                alt = (nv.get("descr") or nv.get("title") or "").strip()
                # python-pptx fills in the file name, which tells a listener nothing
                if not alt or re.fullmatch(r"[\w\-. ]+\.(png|jpe?g|gif|bmp|emf|wmf|tiff?|svg)", alt, re.I):
                    no_alt[n].append(sh.name)
    if no_alt:
        out.append("Pictures without alt text (what a screen reader says for them): "
                   + "; ".join(f"slide {n}: {', '.join(repr(x) for x in v)}" for n, v in sorted(no_alt.items())))
    for n, slide in enumerate(prs.slides, start=1):
        if slides is not None and n not in slides:
            continue
        for edge, a, b, gap in near_edges(slide):
            out.append(f"Slide {n}: {a.name!r} and {b.name!r} {edge} edges differ by {gap:.2f} cm "
                       "(almost aligned)")
    return out


def near_edges(slide, tolerance: float = NEAR_MAX_CM) -> list:
    """(edge, shape, shape, cm apart) for left and top edges that almost line up. A pair lined
    up another way (by their middles or their other edges, as shapes of two sizes are) is not
    listed: moving one edge onto the other would undo that."""
    shapes = [sh for sh in slide.shapes if sh.left is not None and sh.width is not None and sh.width > 360000
              and not _hidden(sh) and sh._element.tag != f"{{{_NS['p']}}}cxnSp"]
    near = NEAR_MIN_CM * 360000
    out = []
    for i, a in enumerate(shapes):
        for b in shapes[i + 1:]:
            for edge, k in (("left", 0), ("top", 1)):
                pa, sa = (a.left, a.width) if k == 0 else (a.top, a.height)
                pb, sb = (b.left, b.width) if k == 0 else (b.top, b.height)
                gap = abs(pa - pb) / 360000
                if not NEAR_MIN_CM < gap < tolerance:
                    continue
                if abs((pa + sa / 2) - (pb + sb / 2)) <= near or abs((pa + sa) - (pb + sb)) <= near:
                    continue
                out.append((edge, a, b, gap))
    return out


def to_markdown(src: Path, rep: Report) -> str:
    how = "text measured by PowerPoint" if rep.engine == "powerpoint" else "text heights estimated (no PowerPoint)"
    n_prob = sum(len(v) for v in rep.problems.values())
    scope = ("text and table sizes measured by PowerPoint" if rep.engine == "powerpoint" else
             "text and table sizes estimated from font widths, not measured: one near the limit may be off a line")
    if rep.unchecked:
        scope += f"; {len(rep.unchecked)} shape(s) not checked, listed below: look at them in the slide pictures"
    out = [f"# pptx_check: {src.name}", "",
           f"{rep.slides} slide(s), {rep.width:.0f} x {rep.height:.0f} pt, {how}.", "",
           f"**Status: {'OK' if not n_prob else f'{n_prob} problem(s) on {len(rep.problems)} slide(s)'}** ({scope})", ""]
    out += [f"- note: {x}" for x in rep.notes] + ([""] if rep.notes else [])
    for n in sorted(set(rep.problems) | set(rep.on_top) | set(rep.look)):
        out.append("## The deck" if n == 0 else f"## Slide {n}")
        out += [f"- {x}" for x in rep.problems.get(n, [])]
        out += [f"- Placed on top (check it is meant): {x}" for x in rep.on_top.get(n, [])]
        out += [f"- To look at: {x}" for x in rep.look.get(n, [])]
        out.append("")
    if rep.advice:
        out += ["## Consistency (advice: differences between slides that may or may not be meant)", ""]
        out += [f"- {x}" for x in rep.advice] + [""]
    if rep.unchecked:
        out += ["## Not checked", ""] + [f"- {x}" for x in rep.unchecked] + [""]
    if rep.renders:
        out += ["Pictures of the slides to look at:", ""] + [f"- {p}" for p in rep.renders] + [""]
    return "\n".join(out)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--slides", help="e.g. 2,4-6 (1-based); default all")
    ap.add_argument("--engine", choices=["auto", "office", "estimate"], default="auto",
                    help="auto: PowerPoint when it is there, else estimate")
    ap.add_argument("--render", type=Path, metavar="DIR", help="also write slide-NNN.png of the checked slides (PowerPoint)")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--consistency", action="store_true",
                    help="also list differences between slides: title placement and size, body text size, "
                         "fonts and colours outside the theme, edges that almost line up")
    a = ap.parse_args(argv)
    if not a.file.exists():
        sys.exit(f"[pptx_check] file not found: {a.file}")
    from pptx import Presentation
    only = parse_slides(a.slides, len(Presentation(a.file).slides))
    rep = check(a.file, only, a.engine, a.render)
    if a.consistency:
        rep.advice = consistency(Presentation(a.file), only)
    if a.json:
        print(json.dumps({"file": str(a.file), "engine": rep.engine, "slides": rep.slides,
                          "problems": rep.problems, "on_top": rep.on_top, "look": rep.look, "notes": rep.notes, "unchecked": rep.unchecked,
                          "renders": rep.renders, "consistency": rep.advice}, ensure_ascii=False, indent=1))
    else:
        print(to_markdown(a.file, rep))
    return 1 if rep.problems else 0


if __name__ == "__main__":
    sys.exit(main())
