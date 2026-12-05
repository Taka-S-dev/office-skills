#!/usr/bin/env python3
"""The story of a deck: what each slide says, in order, and the places where it says a thing
twice or out of order. Made for reviewing a deck someone (or an agent) edited: added slides
that repeat others, slides left after the summary, numbering that skips, an agenda that no
longer matches, a term used before the slide that explains it.

Usage:
    pptx_story.py deck.pptx            map of the slides and the findings (Markdown)
    pptx_story.py deck.pptx --json     the same as data

The map has one row per slide: number, part (section), kind, title and the first lines of the
body. Each finding names the slides, quotes the evidence and says how sure it is ("likely" or
"check"); it is a candidate to decide by reading those slides, not a verdict.

Slides are compared two ways: by the words they share, weighted so that words every slide uses
(the product name, the company) count little and words particular to two slides count much; and
line by line, since a slide that repeats another says each of its points again, while two slides
on related topics share words but not points. Lines on most slides (a footer typed into a text
box) are left out. Agenda, summary, closing, appendix and sources slides repeat the others by
design and are left out of the duplicate check. Speaker notes are not read. Exit status 1 when
there are findings.
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"

AGENDA = re.compile(r"目次|もくじ|アジェンダ|agenda|contents|本日の(内容|流れ|話)|今日の(内容|流れ)|話すこと|"
                    r"お話しすること|outline", re.I)
SUMMARY = re.compile(r"まとめ|総括|結論|おわりに|終わりに|振り返り|要点|概要|サマリ|summary|conclusion|wrap.?up|"
                     r"key takeaways|recap|overview|at a glance", re.I)
CLOSING = re.compile(r"ご清聴|ありがとうございま|thank\s*you|^thanks|質疑|質問|q\s*&\s*a|questions\??$|^おわり$|"
                     r"^以上$|^end$", re.I)
SOURCES = re.compile(r"出典|参考(文献|資料|リンク)|引用元|references?$|sources?$|bibliography|^links$", re.I)
APPENDIX = re.compile(r"^\s*[（(【\[]?参考|付録|補足|別紙|appendix|backup", re.I)
ASKING = re.compile(r"お願い|ご判断|ご承認|ご決裁|ご検討|決めてほしい|次のステップ|次の一歩|今後の進め方|アクション|"
                    r"next steps?|decision|we ask|action items?|call to action|お問い合わせ|ご相談|contact", re.I)
URLISH = re.compile(r"\s*(https?://|www\.|[\w-]+(\.[\w-]+)+/?\S*\s*$)")
CONTINUED = re.compile(r"\s*[（(](続き|続|つづき|cont(inued)?\.?|\d+\s*/\s*\d+)[)）]\s*$", re.I)
ACRONYM = re.compile(r"(?<![A-Za-z0-9])[A-Z][A-Z0-9]{1,6}(?![A-Za-z0-9])")
MONO = {"consolas", "courier", "courier new", "menlo", "monaco", "lucida console", "source code pro", "fira code",
        "cascadia code", "cascadia mono", "jetbrains mono", "roboto mono", "sf mono", "ubuntu mono",
        "dejavu sans mono", "inconsolata", "ibm plex mono", "noto sans mono", "bizudgothic", "ms gothic"}
SHELL = re.compile(r"^\s*(\$ |# |> |>>> |PS> |sudo |openssl |git |npm |npx |pnpm |yarn |pip3? |python3? |"
                   r"curl |wget |docker |kubectl |ssh |scp |cd |ls |cat |echo |export |set |go |cargo |make )")
CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
KANJI_NUM = {c: i for i, c in enumerate("〇一二三四五六七八九十", start=0)}
STOP = set("""a an the of to in on at by for from with and or but not no is are was were be been being it its
this that these those as if when then than so do does did can will would should may might must have has had
you your we our they their i he she his her them us all any each every more most some such only also into
out up down over under again once here there what which who how why where one two very just own same other
off per via vs""".split())

DUP_LIKELY = 0.6       # weighted word overlap (cosine) above which two slides say much the same
DUP_CHECK = 0.3        # ... enough when their lines also match one by one
LINE_MIN = 15          # a repeated line must be at least this long (characters, normalised)
LINE_ALIKE = 0.42      # two lines say the same point at this weighted overlap (Dice) or more
COVERED = 0.66         # a slide is said elsewhere when this share of its lines has a line alike elsewhere
PAIR_COVER = 0.75      # two slides repeat each other when this share of the shorter one's lines match


def norm(text: str) -> str:
    """For comparing: width and case folded, spaces and punctuation dropped."""
    t = unicodedata.normalize("NFKC", text).lower()
    return "".join(c for c in t if c.isalnum())


def bigrams(text: str) -> set[str]:
    t = norm(text)
    return {t[i:i + 2] for i in range(len(t) - 1)}


KANJI = "㐀-鿿々"
KATA = "ァ-ヺー"


def tokens(text: str) -> list[str]:
    """Words for comparing slides: Latin words (no stop words) and numbers of two digits or more;
    katakana words whole; kanji compounds whole and in two-character pieces, so that 停電 matches
    停電時 (k:); and verbs written kanji-kana-kanji by their kanji (切り替わる → s:切替), since
    hiragana is otherwise mostly particles and endings and only separates."""
    t = unicodedata.normalize("NFKC", text).lower()
    out = []
    for w in re.findall(r"[a-z][a-z0-9+#'-]*[a-z0-9+#]|\d{2,}", t):
        if w not in STOP:
            out.append("w:" + w)
    for word in re.findall(f"[{KATA}]{{2,}}", t):
        out.append("r:" + word)
    for run in re.findall(f"[{KANJI}]{{2,}}", t):
        if len(run) == 2:
            out.append("k:" + run)
        else:
            out.append("r:" + run)
            out += ["k:" + run[i:i + 2] for i in range(len(run) - 1)]
    okuri = "[" + "".join(c for c in map(chr, range(0x3041, 0x3097)) if c not in "でにをはがのとへもやかよねな") + "]"
    for stem in re.findall(f"(?<![{KANJI}])[{KANJI}](?:{okuri}{{1,2}}[{KANJI}])+", t):
        out.append("s:" + re.sub("[ぁ-ゖ]", "", stem))
    return out


def _shown(tok: str) -> str:
    return tok.split(":", 1)[1]


def _kanji(s: str) -> int | None:
    if s.isdigit():
        return int(s)
    if s == "十":
        return 10
    if len(s) == 2 and s[0] == "十":
        return 10 + KANJI_NUM.get(s[1], 0)
    if len(s) == 2 and s[1] == "十":
        return KANJI_NUM.get(s[0], 0) * 10
    if len(s) == 3 and s[1] == "十":
        return KANJI_NUM.get(s[0], 0) * 10 + KANJI_NUM.get(s[2], 0)
    return KANJI_NUM.get(s)


# -- reading the deck ---------------------------------------------------------------------------

def _sections(prs) -> dict[int, str]:
    """Slide number -> PowerPoint section name."""
    ids = [el.get("id") for el in prs.slides._sldIdLst]
    out = {}
    for sec in prs.part._element.iter(f"{{{P14}}}section"):
        for x in sec.iter(f"{{{P14}}}sldId"):
            if x.get("id") in ids:
                out[ids.index(x.get("id")) + 1] = sec.get("name") or ""
    return out


def _shapes(shapes):
    for sh in shapes:
        if sh.shape_type == 6:          # group
            yield from _shapes(sh.shapes)
        else:
            yield sh


def _latin(r) -> str:
    """A run's own Latin font, lower case, read without the a:rPr python-pptx's run.font adds."""
    f = r._r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr/"
                  "{http://schemas.openxmlformats.org/drawingml/2006/main}latin")
    return (f.get("typeface") or "").lower() if f is not None else ""


def level_of(p) -> int:
    """A paragraph's outline level, read without adding the a:pPr python-pptx's paragraph.level adds."""
    ppr = p._p.find("{http://schemas.openxmlformats.org/drawingml/2006/main}pPr")
    return int(ppr.get("lvl", "0")) if ppr is not None else 0


def _looks_like_code(line: str) -> bool:
    """A command or code line: mostly ASCII, with a shell prompt or command first or two or more
    -options. A sentence about a command (git add で変更を選ぶ) is prose."""
    text = line.strip()
    if not text or sum(ord(c) < 128 for c in text) < 0.8 * len(text):
        return False
    return bool(SHELL.match(text)) or len(re.findall(r"(?<!\w)--?[a-z][\w-]*", text)) >= 2


def _section_layout(layout, slide_height) -> bool:
    """A layout with a title and one short text placeholder under it: a section header."""
    from pptx.enum.shapes import PP_PLACEHOLDER as PH
    types = [ph.placeholder_format.type for ph in layout.placeholders]
    content = [ph for ph in layout.placeholders
               if ph.placeholder_format.type in (PH.BODY, PH.OBJECT, PH.PICTURE, PH.CHART, PH.TABLE)]
    return (PH.TITLE in types and len(content) == 1 and content[0].placeholder_format.type == PH.BODY
            and content[0].height is not None and content[0].height < slide_height * 0.25)


def read(prs) -> list[dict]:
    """Per slide: title, body lines (top-level ones marked), table rows, chart data, kind, part."""
    from pptx.enum.shapes import PP_PLACEHOLDER as PH
    skip = {PH.SLIDE_NUMBER, PH.FOOTER, PH.DATE}
    sections = _sections(prs)
    out = []
    for n, slide in enumerate(prs.slides, start=1):
        title, lines, top, tables, charts, code = "", [], [], [], [], set()
        title_slide = False
        for sh in _shapes(slide.shapes):
            ph = sh.placeholder_format.type if sh.is_placeholder else None
            if ph in skip:
                continue
            if ph in (PH.TITLE, PH.CENTER_TITLE) and not title:
                title = " ".join(sh.text_frame.text.split())
                title_slide = title_slide or ph == PH.CENTER_TITLE
                continue
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    t = "".join(r.text for r in p.runs).strip()
                    if t:
                        lines.append(t)
                        if level_of(p) == 0:
                            top.append(t)
                        fonts = {_latin(r) for r in p.runs if r.text.strip()}
                        if (fonts and fonts <= MONO) or _looks_like_code(t):
                            code.add(t)
            if getattr(sh, "has_table", False) and sh.has_table:
                rows = [[c.text.strip() for c in r.cells] for r in sh.table.rows]
                tables.append(rows)
                lines += [" | ".join(r) for r in rows]
            if getattr(sh, "has_chart", False) and sh.has_chart:
                try:
                    plot = sh.chart.plots[0]
                    charts.append((tuple(plot.categories), tuple((s.name, tuple(s.values)) for s in plot.series)))
                except Exception:
                    pass
        short = len("".join(lines)) < 80
        layout = slide.slide_layout
        kind = ("title" if title_slide or (n == 1 and not lines[2:] and short) else
                "closing" if CLOSING.search(title) else
                "agenda" if AGENDA.search(title) else
                "summary" if SUMMARY.search(title) else
                "sources" if SOURCES.search(title) else
                "appendix" if APPENDIX.search(title) else
                "section" if short and (_section_layout(layout, prs.slide_height)
                                        or re.search(r"section|セクション", layout.name or "", re.I)
                                        or (sections.get(n) and norm(sections[n]) == norm(title))) else
                "content")
        out.append({"n": n, "section": sections.get(n, ""), "kind": kind, "title": title,
                    "lines": lines, "top": top, "tables": tables, "charts": charts, "code": sorted(code),
                    "hidden": slide._element.get("show") in ("0", "false")})
    # the part each slide belongs to: PowerPoint's sections, else the section header slides
    if any(s["section"] for s in out):
        for s in out:
            s["part"] = s["section"]
    else:
        part = ""
        for s in out:
            if s["kind"] == "section":
                part = s["title"]
            s["part"] = part
    return out


# -- comparing slides ------------------------------------------------------------------------------

BODY_KINDS = ("content",)


def _boilerplate(slides: list[dict]) -> set[str]:
    """Lines on most slides (a footer or a label typed into a text box on every slide)."""
    count = Counter(k for s in slides for k in {norm(x) for x in s["lines"]})
    many = max(3, len(slides) // 2)
    return {k for k, c in count.items() if c >= many and k}


def _vectors(slides: list[dict], skip: set[str]) -> dict[int, dict[str, float]]:
    """TF-IDF over the given slides: the title counts twice, boilerplate lines not at all."""
    docs = {}
    for s in slides:
        text = [s["title"], s["title"]] + [x for x in s["lines"] if norm(x) not in skip]
        docs[s["n"]] = Counter(tokens("\n".join(text)))
    df = Counter(t for c in docs.values() for t in c)
    n = len(docs)
    vecs = {}
    for k, c in docs.items():
        v = {t: (1 + math.log(f)) * (math.log((n + 1) / (df[t] + 1)) + 1) for t, f in c.items()}
        length = math.sqrt(sum(x * x for x in v.values())) or 1.0
        vecs[k] = {t: x / length for t, x in v.items()}
    return vecs


def cosine(a: dict, b: dict) -> float:
    if len(a) > len(b):
        a, b = b, a
    return sum(x * b.get(t, 0.0) for t, x in a.items())


def _idf(slides: list[dict], skip: set[str]) -> dict[str, float]:
    df = Counter(t for s in slides for t in set(tokens("\n".join(x for x in s["lines"] if norm(x) not in skip))))
    n = len(slides)
    return {t: math.log((n + 1) / (c + 1)) + 1 for t, c in df.items()}


def _line_sets(s: dict, skip: set[str]) -> list[tuple[str, set[str]]]:
    """The lines of a slide worth matching one by one: long enough to say something."""
    out = []
    code = set(s.get("code", ()))
    for x in s["lines"]:
        # commands repeat their words on every step of a tutorial; they are not repeated points
        if norm(x) in skip or len(norm(x)) < 8 or x in code:
            continue
        toks = set(tokens(x))
        if len(toks) >= 2:
            out.append((x, toks))
    return out


def _units(toks: set[str]) -> set[str]:
    """Shared words counted once: a two-character piece of a shared compound is not another word."""
    whole = [t[2:] for t in toks if t[0] in "rws"]
    return {t for t in toks if not (t.startswith("k:") and any(t[2:] in w for w in whole))}


def line_alike(a: set[str], b: set[str], idf: dict[str, float]) -> float:
    """How alike two lines are: their weighted shared words against both (Dice), and nothing when
    they share fewer than two words, since one shared name (ブランチ) is a topic, not a point."""
    shared = a & b
    if len(_units(shared)) < 2:
        return 0.0
    w = lambda ts: sum(idf.get(t, 1.0) for t in ts)
    return 2 * w(shared) / ((w(a) + w(b)) or 1.0)


def _shared_words(a: dict, b: dict, k: int = 6) -> list[str]:
    """The words that make two slides alike, whole words before their pieces."""
    common = sorted(((a[t] * b[t], t) for t in a if t in b), reverse=True)
    shown, out = set(), []
    for _, t in common:
        if t.startswith("b:") and any(t[2:] in _shown(x) for x in out):
            continue
        w = _shown(t)
        if w not in shown:
            shown.add(w)
            out.append(t)
        if len(out) >= k:
            break
    return [_shown(t) for t in out]


def _affinity(s: dict, partner: int, body: list[dict], vecs: dict) -> float:
    """How alike a slide is to the other slides of its own part (its partner left out)."""
    mates = [o for o in body if o["part"] == s["part"] and o["n"] not in (s["n"], partner)]
    return max((cosine(vecs[s["n"]], vecs[o["n"]]) for o in mates), default=0.0)


# -- checks ---------------------------------------------------------------------------------------

def duplicates(slides: list[dict], vecs: dict, skip: set[str]) -> list[dict]:
    found = []
    body = [s for s in slides if s["kind"] in BODY_KINDS]
    idf = _idf(body, skip)
    lines = {s["n"]: _line_sets(s, skip) for s in body}

    def aligned(na: int, nb: int) -> tuple[float, list[tuple[str, str]]]:
        """Share of the shorter slide's lines that have a line alike on the other slide."""
        la, lb = lines[na], lines[nb]
        if len(la) > len(lb):
            la, lb = lb, la
        if not la or not lb:
            return 0.0, []
        pairs = []
        for x, tx in la:
            best = max(lb, key=lambda y: line_alike(tx, y[1], idf))
            if line_alike(tx, best[1], idf) >= LINE_ALIKE:
                pairs.append((x, best[0]))
        return len(pairs) / len(la), pairs

    sims = {}
    for i, a in enumerate(body):
        for b in body[i + 1:]:
            sims[(a["n"], b["n"])] = cosine(vecs[a["n"]], vecs[b["n"]])
    by_n = {s["n"]: s for s in body}
    pairs = set()
    for (na, nb), sim in sorted(sims.items(), key=lambda x: -x[1]):
        a, b = by_n[na], by_n[nb]
        ta, tb = norm(CONTINUED.sub("", a["title"])), norm(CONTINUED.sub("", b["title"]))
        same_title = bool(ta) and ta == tb
        continued = CONTINUED.search(a["title"]) or CONTINUED.search(b["title"])
        cover, matched = aligned(na, nb)
        if continued and same_title and sim < DUP_LIKELY:
            continue
        enough = min(len(lines[na]), len(lines[nb])) >= 2      # one line matching is not a slide repeated
        if sim >= DUP_LIKELY or (sim >= DUP_CHECK and enough and cover >= PAIR_COVER):
            sure = "likely"
        elif same_title and not continued:
            sure = "check"
        else:
            continue
        shared = [x for x in a["lines"] if len(norm(x)) >= LINE_MIN and norm(x) not in skip
                  and norm(x) in {norm(y) for y in b["lines"]}]
        words = _shared_words(vecs[na], vecs[nb])
        why = (f"{sim:.0%} alike by their words, {cover:.0%} of the lines have a match"
               + ("; same title" if same_title else ""))
        f = {"kind": "duplicate", "sure": sure, "slides": [na, nb],
             "message": f"Slides {na} and {nb} may say the same thing ({why}): {a['title']!r} / {b['title']!r}",
             "evidence": ([f"same line: {x}" for x in shared[:3]]
                          + [f"alike: {x!r} ~ {y!r}" for x, y in matched if norm(x) != norm(y)][:3]
                          + ([f"shared words: {', '.join(words)}"] if words else []))}
        if a["part"] != b["part"]:
            fa, fb = _affinity(a, nb, body, vecs), _affinity(b, na, body, vecs)
            away, home = (a, b) if fa < fb else (b, a)
            f["misplaced"] = away["n"]
            f["message"] += (f"; slide {away['n']} also sits in the part {away['part'] or '(first)'!r}, away from "
                             f"the part {home['part']!r} where slide {home['n']} is")
        found.append(f)
        pairs.add((na, nb))
    # a slide whose lines are nearly all said on other slides, spread over several
    covered = []
    for s in body:
        own = lines[s["n"]]
        if len(own) < 2 or any(s["n"] in p for p in pairs):
            continue
        where, said = Counter(), []
        for x, tx in own:
            best_n, best_v, best_y = None, 0.0, ""
            for o in body:
                if o["n"] == s["n"]:
                    continue
                for y, ty in lines[o["n"]]:
                    v = line_alike(tx, ty, idf)
                    if v > best_v:
                        best_n, best_v, best_y = o["n"], v, y
            if best_v >= LINE_ALIKE:
                where[best_n] += 1
                said.append((x, best_n, best_y))
        if len(said) / len(own) >= COVERED and len(where) >= 2:
            covered.append((len(said) / len(own), len(said), s, where, said, len(own)))
    told: list[tuple[int, set]] = []
    for _, _, s, where, said, total in sorted(covered, key=lambda c: (-c[0], -c[1])):
        if any(n in where and s["n"] in w for n, w in told):
            continue                     # the slide it repeats was already reported as repeating this one
        told.append((s["n"], set(where)))
        found.append({"kind": "duplicate", "sure": "check", "slides": [s["n"]] + sorted(where),
                      "message": f"Most of slide {s['n']} {s['title']!r} ({len(said)} of {total} lines) is "
                                 f"already said on slides {', '.join(map(str, sorted(where)))}",
                      "evidence": [f"{x!r} ~ slide {n}: {y!r}" for x, n, y in said[:4]]})
    seen: dict[str, list[int]] = {}
    text: dict[str, str] = {}
    for s in body:
        for x in s["lines"]:
            k = norm(x)
            if len(k) >= LINE_MIN and k not in skip and s["n"] not in seen.setdefault(k, []):
                seen[k].append(s["n"])
                text.setdefault(k, x)
    for k, ns in seen.items():
        if len(ns) > 1 and not any((a, b) in pairs for a in ns for b in ns if a < b):
            found.append({"kind": "duplicate", "sure": "check", "slides": ns,
                          "message": f"The same line is on slides {', '.join(map(str, ns))} (fine if meant, "
                                     "such as one note on every step)", "evidence": [text[k]]})
    for what, key in (("table", "tables"), ("chart data", "charts")):
        where_: dict = {}
        for s in body:
            for t in s[key]:
                sig = json.dumps(t, ensure_ascii=False, default=str)
                if s["n"] not in where_.setdefault(sig, []):
                    where_[sig].append(s["n"])
        for sig, ns in where_.items():
            if len(ns) > 1 and not any((a, b) in pairs for a in ns for b in ns if a < b):
                found.append({"kind": "duplicate", "sure": "likely", "slides": ns,
                              "message": f"The same {what} is on slides {', '.join(map(str, ns))}", "evidence": []})
    return found


def placement(slides: list[dict]) -> list[dict]:
    """Slides out of their place in the story: after the summary or closing slide, or titled
    like another part. (A slide that repeats one in another part is told with the duplicate.)"""
    found = []
    flagged = set()
    pos = {s["n"]: i for i, s in enumerate(slides, start=1)}     # place in the talk, hidden slides left out
    late = [s for s in slides if pos[s["n"]] > len(slides) / 2]
    summary = next((s for s in late if s["kind"] == "summary"), None)
    closing = next((s for s in late if s["kind"] == "closing"), None)
    for s in slides:
        if s["kind"] not in ("content", "section"):
            continue
        if closing and s["n"] > closing["n"]:
            end = closing                    # nothing belongs after the closing slide
        elif summary and s["n"] > summary["n"] and not ASKING.search(s["title"]):
            end = summary                    # the ask may follow the summary, nothing else
        else:
            continue
        found.append({"kind": "order", "sure": "likely", "slides": [s["n"]],
                      "message": f"Slide {s['n']} {s['title']!r} comes after the {end['kind']} slide "
                                 f"({end['n']} {end['title']!r})",
                      "evidence": ["move it to the part it belongs to, or title it as an appendix "
                                   "(参考, 付録) if it is one"]})
        flagged.add(s["n"])
    parts = [p for p in dict.fromkeys(s["part"] for s in slides) if p]
    if len(parts) < 2:
        return found
    names = {p: norm(p) for p in parts}
    for s in slides:
        if s["kind"] not in BODY_KINDS or s["n"] in flagged:
            continue
        t = norm(CONTINUED.sub("", s["title"]))
        other = next((p for p, k in names.items() if p != s["part"] and len(k) >= 3 and t == k), None)
        if other:
            first = next(x["n"] for x in slides if x["part"] == other)
            found.append({"kind": "order", "sure": "likely", "slides": [s["n"]],
                          "message": f"Slide {s['n']} {s['title']!r} is in the part "
                                     f"{s['part'] or '(before the first part)'!r}, but has the name of the part "
                                     f"{other!r} (from slide {first})", "evidence": []})
    return found


NUMBERING = [
    ("①②③", re.compile(f"([{CIRCLED}])"), lambda m: CIRCLED.index(m.group(1)) + 1),
    ("Step N", re.compile(r"(?:step|ステップ)\s*(\d+)", re.I), lambda m: int(m.group(1))),
    ("手順 N", re.compile(r"手順\s*(\d+)"), lambda m: int(m.group(1))),
    ("Phase N", re.compile(r"(?:phase|フェーズ)\s*(\d+)", re.I), lambda m: int(m.group(1))),
    ("Part N", re.compile(r"(?:part|パート)\s*(\d+)", re.I), lambda m: int(m.group(1))),
    ("Chapter N", re.compile(r"chapter\s*(\d+)", re.I), lambda m: int(m.group(1))),
    ("Day N", re.compile(r"day\s*(\d+)|(\d+)\s*日目", re.I), lambda m: int(m.group(1) or m.group(2))),
    ("第N章", re.compile(r"第?\s*([0-9〇一二三四五六七八九十]+)\s*章"), lambda m: _kanji(m.group(1))),
    ("第N節", re.compile(r"第\s*([0-9〇一二三四五六七八九十]+)\s*節"), lambda m: _kanji(m.group(1))),
    ("第N部", re.compile(r"第\s*([0-9〇一二三四五六七八九十]+)\s*部"), lambda m: _kanji(m.group(1))),
    ("N. title", re.compile(r"^\s*(\d{1,2})\s*[.．、)）]\s*\S"), lambda m: int(m.group(1))),
]


def numbering(slides: list[dict]) -> list[dict]:
    found = []
    for name, rx, value in NUMBERING:
        seq = []
        for s in slides:
            if s["kind"] in ("agenda", "title"):
                continue
            m = rx.search(unicodedata.normalize("NFKC", s["title"]) if name != "①②③" else s["title"])
            if m and value(m) is not None:
                seq.append((s["n"], value(m)))
        if len(seq) < 2:
            continue
        issues = []
        if seq[0][1] != 1:
            issues.append(f"starts at {seq[0][1]} (slide {seq[0][0]})")
        for (n1, v1), (n2, v2) in zip(seq, seq[1:]):
            if v2 == v1:
                issues.append(f"{v1} twice (slides {n1}, {n2})")
            elif v2 < v1:
                issues.append(f"goes back from {v1} to {v2} (slides {n1} → {n2})")
            elif v2 > v1 + 1:
                gap = ", ".join(map(str, range(v1 + 1, v2)))
                issues.append(f"{gap} missing between slides {n1} and {n2}")
        if issues:
            found.append({"kind": "numbering", "sure": "likely", "slides": [n for n, _ in seq],
                          "message": f"Titles numbered {name}: " + "; ".join(issues),
                          "evidence": [f"slide {n}: {next(s['title'] for s in slides if s['n'] == n)}" for n, _ in seq]})
    groups: dict[str, list] = {}
    for s in slides:
        m = re.search(r"[（(]\s*(\d+)\s*/\s*(\d+)\s*[)）]", unicodedata.normalize("NFKC", s["title"]))
        if m:
            base = norm(CONTINUED.sub("", s["title"]))
            groups.setdefault(base, []).append((s["n"], int(m.group(1)), int(m.group(2))))
    for base, seq in groups.items():
        total = seq[0][2]
        nums = [v for _, v, _ in seq]
        ns = [n for n, _, _ in seq]
        if nums != list(range(1, total + 1)) or ns != list(range(ns[0], ns[0] + len(ns))):
            found.append({"kind": "numbering", "sure": "likely", "slides": ns,
                          "message": f"Continued slides out of step: parts {nums} of {total} on slides {ns}",
                          "evidence": []})
    return found


def agenda(slides: list[dict]) -> list[dict]:
    found = []
    for ag in [s for s in slides if s["kind"] == "agenda"]:
        later = [s for s in slides if s["n"] > ag["n"]]
        targets = []      # (slide, name) a listed item can match: titles and part names
        for s in later:
            targets.append((s["n"], s["title"]))
            if s["part"]:
                targets.append((s["n"], s["part"]))
        placed, missing = [], []
        for item in ag["top"]:
            key = norm(re.sub(r"^\s*(\d+[.．、)]|[①-⑳]|[-・•])\s*", "", item))
            if len(key) < 2:
                continue
            best, hit = 0.0, None
            for n, name in targets:
                k2 = norm(CONTINUED.sub("", name))
                if not k2:
                    continue
                if key == k2:
                    score = 1.0
                elif key in k2 or k2 in key:
                    score = 0.9
                else:
                    ga, gb = bigrams(key), bigrams(k2)
                    score = len(ga & gb) / min(len(ga), len(gb)) if ga and gb else 0.0
                if score > best + 1e-9:
                    best, hit = score, n
            if best >= 0.6:
                placed.append((item, hit))
            else:
                missing.append(item)
        listed = {n for _, n in placed}
        names = {}
        for s in later:
            if s["part"] and s["part"] not in names:
                names[s["part"]] = s["n"]
        unlisted = [(name, n) for name, n in names.items()
                    if placed and not listed & {x["n"] for x in later if x["part"] == name}
                    and not SUMMARY.search(name) and not CLOSING.search(name)]
        if missing and len(missing) == len(unlisted):
            # as many items without a part as parts without an item: most likely renamed ones
            for item, (name, n) in zip(missing, unlisted):
                found.append({"kind": "agenda", "sure": "likely", "slides": [ag["n"], n],
                              "message": f"Agenda (slide {ag['n']}) lists {item!r}, but the part at that place is "
                                         f"named {name!r} (from slide {n}): renamed on one side only?",
                              "evidence": []})
            missing, unlisted = [], []
        for item in missing:
            found.append({"kind": "agenda", "sure": "likely", "slides": [ag["n"]],
                          "message": f"Agenda (slide {ag['n']}) lists {item!r}, but no later slide or part has "
                                     "that title", "evidence": []})
        for (i1, n1), (i2, n2) in zip(placed, placed[1:]):
            if n2 < n1:
                found.append({"kind": "agenda", "sure": "likely", "slides": [ag["n"], n2, n1],
                              "message": f"Agenda (slide {ag['n']}) lists {i1!r} (slide {n1}) before {i2!r} "
                                         f"(slide {n2}); the slides are in the other order", "evidence": []})
        for name, n in unlisted:
            found.append({"kind": "agenda", "sure": "check", "slides": [ag["n"], n],
                          "message": f"Part {name!r} (from slide {n}) is not in the agenda on slide {ag['n']}",
                          "evidence": []})
    return found


def _defines(line: str, term: str) -> bool:
    t = re.escape(term)
    m = re.search(rf"(^|[\s「『(（・]){t}\s*([（(]|[:：]|とは|＝|=|って何)", line)
    if m and m.group(2) in ":：":
        rest = line[m.end():]
        if re.match(r"\s*[\d$¥€£+\-]", rest):
            return False                 # "初期費用: 80 万円" gives a value, not a meaning
        body = norm(rest)
        # "Acme: acme.example.com/pricing" names a source, "結合テスト: 70%" reports a status
        # and "追加メモリ: O(log n)" a value: a meaning takes a phrase
        return (len(body) >= 10 and sum(c.isdigit() for c in body) < len(body) / 2
                and not URLISH.match(rest))
    return bool(m) or bool(re.search(rf"[（(]\s*{t}\s*[)）]", line))


def terms(slides: list[dict]) -> list[dict]:
    """A term (an abbreviation, or the word before 'X: ...' / 'X とは' at the start of a line) used
    well before the slide that explains it: in an earlier part, or three or more slides before.
    A section header or the slide just before may name what the next slides explain."""
    candidates: set[str] = set()
    for s in slides:
        for line in s["lines"] + [s["title"]]:
            candidates.update(ACRONYM.findall(line))
            m = re.match(r"^\s*([^\s:：、。]{2,15}?)\s*(?:[:：]|とは)", line)
            if m and _defines(line, m.group(1)):
                candidates.add(m.group(1))
    found = []
    content = [s for s in slides if s["kind"] == "content"]
    order = list(dict.fromkeys(s["part"] for s in slides))
    for term in sorted(candidates):
        rx = re.compile(rf"(?<![A-Za-z0-9]){re.escape(term)}(?![A-Za-z0-9])")
        # a command or its output ("Peer certificate: CN=localhost") gives values, it does not explain
        defined = next(((s, x) for s in content for x in s["lines"] + [s["title"]]
                        if x not in s.get("code", ()) and _defines(x, term)), None)
        if not defined:
            continue
        used = next((s for s in content if s["n"] < defined[0]["n"]
                     and any(rx.search(x) for x in s["lines"] + [s["title"]])), None)
        if not used:
            continue
        other_part = used["part"] != defined[0]["part"] and order.index(used["part"]) < order.index(defined[0]["part"])
        if not (other_part or defined[0]["n"] - used["n"] >= 3):
            continue
        first = next(x for x in used["lines"] + [used["title"]] if rx.search(x))
        found.append({"kind": "term", "sure": "likely" if other_part else "check",
                      "slides": [used["n"], defined[0]["n"]],
                      "message": f"{term!r} is used on slide {used['n']} before slide {defined[0]['n']} explains it",
                      "evidence": [f"slide {used['n']}: {first}", f"slide {defined[0]['n']}: {defined[1]}"]})
    return found


KINDS = ("order", "duplicate", "numbering", "agenda", "term")


def answer_up_front(slides: list[dict]) -> int | None:
    """An opening slide that gives the answer first (結論から), whatever its title: one of the first
    two content slides, before the first part opens, whose lines several later slides go on to
    explain. A problem slide whose numbers come back on the effect slide is not one: it sits in a
    part, and its points go to one slide, not several."""
    content = [s for s in slides if s["kind"] == "content"]
    skip = _boilerplate(slides)
    idf = _idf(content, skip)
    first_section = next((s["n"] for s in slides if s["kind"] == "section"), len(slides) + 1)
    opening = content[0]["n"] if content else 0
    if any(s["kind"] == "summary" and s["n"] < max(first_section, opening + 1) for s in slides):
        return None                      # the deck already opens with its summary (今月の要点)
    for s in content[:2]:
        if s["n"] > first_section:
            break
        terms_ = [x for x in s["top"] if re.match(r"^\s*([^\s:：、。]{2,15}?)\s*[:：]", x)
                  and _defines(x, re.match(r"^\s*([^\s:：、。]{2,15}?)\s*[:：]", x).group(1))]
        if s["top"] and len(terms_) >= len(s["top"]) / 2:
            continue                   # a slide of terms and their meanings sets up the talk, it does not answer it
        own = _line_sets(s, skip)
        told, where = 0, set()
        for _, tx in own:
            hits = {o["n"] for o in content if o["n"] > s["n"]
                    for _, ty in _line_sets(o, skip) + [(o["title"], set(tokens(o["title"])))]
                    if line_alike(tx, ty, idf) >= 0.35}
            if hits:
                told += 1
                where.add(min(hits))
        if len(own) >= 2 and told / len(own) >= 0.5 and len(where) >= 2:
            return s["n"]
    return None


def story(prs, with_hidden: bool = False) -> dict:
    """Findings on the deck's story. Hidden slides (backup slides kept out of the show) are left
    out of the order, numbering, agenda and term checks, which follow the talk as shown, unless
    with_hidden; they are still compared for duplicates, with a note, since a backup slide often
    repeats a shown one on purpose."""
    slides = read(prs)
    flow = slides if with_hidden else [s for s in slides if not s["hidden"]]
    up = answer_up_front(flow)
    for s in slides:
        if s["n"] == up:
            s["kind"] = "summary"      # it repeats the body by design, like the summary at the end
    skip = _boilerplate(slides)
    vecs = _vectors([s for s in slides if s["kind"] in BODY_KINDS], skip)
    hidden = {s["n"] for s in slides if s["hidden"]}
    dups = duplicates(slides, vecs, skip)
    for f in dups:
        among = sorted(hidden & set(f["slides"]))
        if among:
            f["sure"] = "check"
            f["evidence"].append(f"slide(s) {', '.join(map(str, among))} hidden: a backup slide may repeat a "
                                 "shown one on purpose")
    findings = dups + placement(flow) + numbering(flow) + agenda(flow) + terms(flow)
    findings.sort(key=lambda f: (f["sure"] != "likely", KINDS.index(f["kind"])))
    return {"slides": slides, "findings": findings, "hidden": sorted(hidden), "with_hidden": with_hidden,
            "left_out": [(s["n"], s["kind"]) for s in slides
                         if s["kind"] in ("agenda", "summary", "closing", "sources", "appendix")],
            "boilerplate": sorted(skip)}


# -- output ----------------------------------------------------------------------------------------

ADVICE = {
    "order": "move the slide to the part it belongs to, or mark it as an appendix",
    "duplicate": "keep one where the story needs it, carry over what only the other says, delete the other "
                 "(or make the two say different things)",
    "numbering": "renumber, or move the slides into the numbered order",
    "agenda": "make the agenda and the slide order agree: move slides, or rewrite the agenda",
    "term": "explain the term where it is first used, or move the explaining slide before it",
}


def _says(s: dict, width: int = 60) -> str:
    text = " / ".join(s["top"][:2]) if s["top"] else ""
    return (text[:width - 1] + "…") if len(text) > width else text


def to_markdown(src: Path, rep: dict) -> str:
    cell = lambda x: str(x).replace("|", "\\|")
    likely = sum(f["sure"] == "likely" for f in rep["findings"])
    out = [f"# pptx_story: {src.name}", "",
           f"{len(rep['slides'])} slide(s), {len(rep['findings'])} finding(s) ({likely} likely). Findings are "
           "candidates: read the slides named and decide.", ""]
    if rep.get("hidden"):
        out += [f"Hidden slide(s) {', '.join(map(str, rep['hidden']))}: "
                + ("checked with the others (--with-hidden)." if rep.get("with_hidden") else
                   "left out of the order, numbering, agenda and term checks, which follow the talk as shown "
                   "(--with-hidden to include them); compared for duplicates."), ""]
    out += ["## Story", "", "| # | Part | Kind | Title | Says |", "|---|---|---|---|---|"]
    for s in rep["slides"]:
        kind = s["kind"] + (", hidden" if s.get("hidden") else "")
        out.append(f"| {s['n']} | {cell(s['part'])} | {kind} | {cell(s['title'])} | {cell(_says(s))} |")
    out.append("")
    if rep["findings"]:
        out += ["## Findings", ""]
        for kind in KINDS:
            items = [f for f in rep["findings"] if f["kind"] == kind]
            if not items:
                continue
            out += [f"### {kind.capitalize()} ({len(items)}) — to fix: {ADVICE[kind]}", ""]
            for f in items:
                out.append(f"- ({f['sure']}) {f['message']}")
                out += [f"  - {e}" for e in f["evidence"]]
            out.append("")
    if rep["left_out"]:
        out.append("Left out of the duplicate check (they repeat other slides by design): "
                   + ", ".join(f"slide {n} ({k})" for n, k in rep["left_out"]))
        out.append("")
    if rep["boilerplate"]:
        out.append(f"Lines on most slides, not compared: {len(rep['boilerplate'])}")
        out.append("")
    return "\n".join(out)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--with-hidden", action="store_true",
                    help="check the order, numbering, agenda and terms with the hidden slides too (the deck as "
                         "handed out, not as shown)")
    a = ap.parse_args(argv)
    if not a.file.exists():
        sys.exit(f"[pptx_story] file not found: {a.file}")
    from pptx import Presentation
    rep = story(Presentation(a.file), with_hidden=a.with_hidden)
    if a.json:
        print(json.dumps({"file": str(a.file), "slides": rep["slides"], "findings": rep["findings"],
                          "left_out": rep["left_out"], "hidden": rep["hidden"]},
                         ensure_ascii=False, indent=1, default=str))
    else:
        print(to_markdown(a.file, rep))
    return 1 if rep["findings"] else 0


if __name__ == "__main__":
    sys.exit(main())
