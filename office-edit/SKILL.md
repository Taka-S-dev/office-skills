---
name: office-edit
description: >-
  Edit, fill in, or create Excel, Word and PowerPoint files (.xlsx .xlsm .docx .pptx) safely, and
  do PDF page operations (merge, split, extract, rotate, bookmarks/しおり, convert Office files to
  PDF), without any licensed skill. Use this whenever the user wants an office file changed in
  any way: replace text across a document or deck, update cells or formulas, add rows or a sheet,
  fill a template, insert a table or picture, add, delete or copy in slides, build slides from an
  outline in the user's template, or produce a new .xlsx/.docx/.pptx deliverable. Also use for
  Japanese phrasing like "書き換えて", "更新して", "修正して", "差し替えて", "追記して", "作って" when an office file is
  the target. Covers recalculating formulas and checking for #REF! errors after an edit, and
  checking a deck for text that overflows its box or overlaps a picture (はみ出し, 重なり, かぶる) or
  repeats itself and runs out of order (重複, 順番, 目次とずれ), and reviewing whether a deck's story gets
  its message across (伝わる構成か, 流れを見て). For reading only, use office-read instead.
---

# office-edit

Editing an office file is easy to get mostly right and easy to break in the remaining cases:
formulas that show as blank to the next script, macros that vanish, a company name that was
split across two runs and never got replaced, a tracked-changes document edited untracked.
This skill is the checklist plus four scripts that handle the recurring cases.

Scripts live in `scripts/` relative to this skill. Dependencies:
`pip install openpyxl python-docx python-pptx pypdf` (MIT/BSD licensed). Run with plain `python`,
not `python -I`: `-I` hides user-site packages, and these scripts only read the target file as
data, so the usual caution about running interpreters on downloaded files does not apply.

Replace scripts report hits per location (body / tables / header / footer, or per slide). When
the user says 「本文の」 and the dry run shows header or footer hits, pass `--scope body,tables`
rather than guessing.

## The procedure

0. **Check for a profile.** office-read's `profiles/` (and the project's `.office-profiles/`)
   may hold a note for this kind of file: protected cells, the standard procedure for the request,
   formatting rules for new rows. If a profile matches, its rules override your defaults.
   When the user teaches you a rule mid-task ("D10 は触らないで"), offer to record it there
   (`office2md.py FILE --profile --out profiles/<name>.md`, then fill the TODO lines) so the next
   session does not have to be told again.

1. **Read before writing.** Dump the file with office-read's `office2md.py --outline` (and the
   relevant sheet/slide) so you know what is there: hidden sheets, formulas, headers, notes.
   For Excel, the `--outline` output ends with an `Objects:` line that lists charts, images,
   macros, pivots and the like found in the file, because openpyxl drops some of those on save
   (see `references/pitfalls.md`, Excel section). `xlsx_set.py` does not use openpyxl to save:
   it changes only the cells it is given, so those objects stay. If you write your own openpyxl
   script for a book whose line says anything other than "none", edit through Excel COM instead,
   or verify those objects survived after saving.

2. **Never edit the only copy.** Work on a copy or let the scripts write a `.bak`. If the user
   has the file open in Office, saving fails with `PermissionError`; ask them to close it.

3. **Prefer the bundled scripts for the common edits.** They handle the traps and print what
   they changed, which doubles as the report to the user.

   | Task | Command |
   |---|---|
   | Replace text in Word (body, tables, text boxes, header/footer, footnotes, run-spanning) | `python <skill>/scripts/docx_replace.py file.docx --replace "旧=新" --dry-run` then without `--dry-run` |
   | Same, as tracked changes the reader accepts or rejects in Word (変更履歴を残して) | `docx_replace.py file.docx --replace "旧=新" --track [--author 名前]` |
   | Replace text in PowerPoint (slides, tables, groups, notes, SmartArt, chart titles) | `python <skill>/scripts/pptx_replace.py deck.pptx --replace "旧=新" [--slides 2,5-7]` |
   | PowerPoint: list slides and shapes (ids, placeholders, positions in cm) | `python <skill>/scripts/pptx_edit.py deck.pptx list [--slides 3]` |
   | PowerPoint: duplicate (pictures, charts, SmartArt included), delete, move slides | `pptx_edit.py deck.pptx duplicate 3 [--to 4]`, `delete 5,7`, `move 6 --to 2` |
   | PowerPoint: set a shape's text keeping the template's formatting (two spaces of indent = one bullet level; `--markup` reads `**bold**`, `*italic*`, links and `1. ` numbering; `--plain` keeps each line exactly as given, blank lines and leading spaces too) | `pptx_edit.py deck.pptx text 3 --shape ph:1 --file lines.txt` |
   | PowerPoint: place a picture inside a shape's box or a box in cm, proportions kept; or swap a picture's image (写真を差し替えて), its box, crop, rotation, outline and effects kept | `pptx_edit.py deck.pptx picture 3 chart.png --into 5` / `--box 2,4,12,7` / `--replace 6` (`--refit` to fit the new picture in the box at its own proportions instead) |
   | PowerPoint: shrink a shape's text until it fits | `pptx_edit.py deck.pptx fit 3 --shape 4 [--min-size 10]` |
   | PowerPoint: update a chart's numbers, categories or series (グラフの数値を更新); the chart keeps its look and each series its number format (a % series stays %); every row needs one value per series | `pptx_edit.py deck.pptx chart 4 --shape 4 --show`, then `--data new.csv` |
   | PowerPoint: fill a table from rows, adding or removing rows in the table's own format | `pptx_edit.py deck.pptx table 2 --shape 3 --data rows.csv [--keep-header]` |
   | PowerPoint: text that does not fit its box, shapes drawn over each other, shapes off the slide | `python <skill>/scripts/pptx_check.py deck.pptx [--render out/]` |
   | PowerPoint: what makes a deck look untidy (見栄えをそろえて): titles moved or sized apart from the other slides of their layout, another body size, fonts and colours outside the theme, edges that almost line up, pictures without alt text | `pptx_check.py deck.pptx --consistency`; put titles back with `deck.py` `restore`, sizes with `style`, edges with `snap` |
   | PowerPoint: a deck that says a thing twice or out of order (重複・順番を確認して): a topic said again in other words, a slide whose points are already spread over others, slides left after the summary or closing slide, ①②④ or Step numbering that skips, an agenda that does not match the slides, a term used well before the slide that explains it | `python <skill>/scripts/pptx_story.py deck.pptx`; the steps are under "Duplicates and order" below |
   | PowerPoint: whether a deck's story gets its message across (伝わる構成か見て, 流れを良くして): titles read alone, titles that only name a topic, where the conclusion is, what the deck asks for, problem before solution, a summary the body does not back, slides that carry too much | `python <skill>/scripts/pptx_review.py deck.pptx [--type proposal|report|explainer]`, then follow `references/story-review.md` |
   | Set cells or formulas in Excel (shapes, charts, pivots and macros in the book stay) | `python <skill>/scripts/xlsx_set.py book.xlsx --set "売上!D6==SUM(D2:D5)"` |
   | Insert or delete rows / columns in Excel, formulas and tables following (行を追加して); then fill them with xlsx_set | `python <skill>/scripts/xlsx_rows.py book.xlsx insert "売上!6" --count 2 --dry-run`, then without `--dry-run` (add `--extend` when the new rows belong to the list above a total) |
   | Recalculate and check formula errors | `python <skill>/scripts/recalc.py book.xlsx` |
   | PDF: merge / split / extract pages / rotate | `python <skill>/scripts/pdf_tool.py merge out.pdf a.pdf b.pdf`, `split a.pdf --at 4,9 --outdir parts/`, `extract a.pdf --pages 2,5-7 --out x.pdf` |
   | PDF: set bookmarks (しおり) from a text outline | `python <skill>/scripts/pdf_tool.py bookmarks a.pdf --set toc.txt --out b.pdf` (format in the script's help) |
   | PDF: build that outline from a long document | `python <skill>/scripts/pdf_headings.py a.pdf --out toc.txt` (auto: printed TOC, else built-in chapter/section patterns); `--sample` to see heading-like lines per page, then `--pattern REGEX` to apply the style you recognised to every page |

   **Bookmarks for a long PDF: never build the list by reading the pages.** A 600-page PDF does
   not fit in one reading, so a hand-built list stops partway and the job needs several rounds.
   Instead: run `pdf_headings.py a.pdf --out toc.txt` first. If its summary reports page ranges
   with no heading, or the list looks wrong, run `--sample` (one line per heading-like line,
   with page and font size, for the whole document), decide what this document's headings look
   like, and rerun with `--pattern` (a regex; named group `num` such as `1.2.3` sets nesting,
   `--level N` forces one). Matching ignores the spaces extraction scatters inside Japanese
   headings. Then run `pdf_headings.py a.pdf --check toc.txt`: it lists numbering gaps (第2章
   followed by 第4章, 3.1 then 3.3), heading-like lines that are not in the list, and long
   stretches with no entry. Decide which of those are real headings, add a `--pattern` for
   their style, rerun with every pattern so far (they combine), and check again. Stop when the
   check is empty or only lists things you decided to leave out, such as the title page or a
   level below `--max-level`. Only then pass toc.txt to `pdf_tool.py bookmarks --set`.
   | Word / Excel / PowerPoint → PDF | `python <skill>/scripts/pdf_tool.py topdf report.docx` (Office COM on Windows, else LibreOffice) |
   | Excel → PDF for visual review | default `--fit width`: each sheet one page wide, rows never split across pages; `--fit page` for small sheets; `--fit none` to keep the author's print setup when the PDF itself is the deliverable |

   PDF text itself cannot be edited here. When the user wants wording changed in a PDF, edit
   the source .docx/.pptx and run `topdf` again; if there is no source, say so.

   Always run the replace scripts with `--dry-run` first. A pattern with 0 hits means the text
   is spelled differently than you think (full-width digits, a space), lives in a chart,
   SmartArt or a field, or does not exist; find out before
   writing.

4. **For anything the scripts do not cover, write a short openpyxl / python-docx / python-pptx
   script** in the scratchpad. Before writing it, read the matching section of
   `references/pitfalls.md`. It is short and lists exactly the things that go wrong
   (`keep_vba`, dates as strings, missing styles in Japanese templates, no duplicate-slide API,
   insert_rows not updating formulas).

5. **Verify after saving.** Run office-read's `scripts/office_diff.py <backup> <result>`: it lists
   every changed cell, paragraph or slide, so unintended changes (a dropped text box, a shifted
   formula) show up next to the intended ones; for a deck it also lists changes in how shapes
   look (a picture's image or crop, a position, a fill, text formatting, a link). Then check:
   - the sheets / headings / slide count match the original plus your intended change,
   - for Excel, `recalc.py` reports no `#REF!` / `#DIV/0!` / `#NAME?`,
   - for PowerPoint, `pptx_check.py` reports no problems. python-pptx never lays text out
     again, so a longer sentence spills out of its box and over the picture below without any
     error; this check is the only place it shows. Fix each problem (shorten the text, resize or
     move the shape, `pptx_edit.py fit`) and run it again until the status is OK. Where
     PowerPoint is installed it measures the text; elsewhere the heights are estimated from the
     fonts' character widths, the template's spacing and Japanese line-break rules (checked
     against PowerPoint: never more than a few percent short, sometimes a line over, so an
     estimated problem near the limit may be a false alarm, but a missed one is unlikely). A
     font the width table lacks (a company font) is measured once in PowerPoint where it is
     installed and remembered; elsewhere it is estimated a little wide. Table cells are estimated
     the same way, and a line in a box set not to wrap is checked for running out sideways. The
     status line says whether sizes were measured or estimated and lists what it could not check
     (SmartArt, a chart's labels): an OK covers only what it checked. "To look at" lines are not
     problems but often worth fixing: a shadow from the theme's style, and (with PowerPoint) a
     line break inside a katakana or English word, before 、 or 。, or one leaving a character
     or two alone on the last line. Breaks that only read badly (between a word and its particle)
     it cannot judge: look at the pictures, and break titles where the meaning breaks. Look at the `--render` picture of every slide you changed and of every
     "placed on top" item before saying the deck is done,
   - nothing you did not touch disappeared (charts, images, macros).
   Then tell the user what changed, cell by cell or pattern by pattern, and what you verified.

## Creating new files

- **Excel:** openpyxl from scratch is fine. Write numbers as numbers, dates as `datetime`,
  formulas as strings starting with `=`. Set column widths and a bold header row; Excel users
  notice when a sheet is unformatted. Run `recalc.py` at the end if the sheet has formulas.
- **Word:** start from the user's template (`Document("template.docx")`) whenever one exists,
  so styles, fonts and headers match the company look. From a blank `Document()` the fonts are
  Calibri and Japanese text looks wrong; set East Asian fonts explicitly (pitfalls.md).
- **PowerPoint:** see the next section. Start from the user's template or an existing deck so
  the slides carry its fonts, colours and logo; never from a blank `Presentation()` when a
  template exists. With no template at all, `Deck.new("out.pptx", size="16:9")` gives a plain
  deck of that size whose layouts fit it.

## PowerPoint: build and edit freely with deck.py

`scripts/deck.py` holds every PowerPoint operation as a safe building block, so you can do what
the request needs instead of what one command allows.

**Work in a loop: map, change, look.**

1. `deck.py inspect deck.pptx [--slides 2-5]`: one map of the deck. Per slide its layout, every
   shape with id, kind, box in cm, font size and text, what the layout check finds (`!` lines),
   and `free:`, the largest empty area. On top, the theme's colours and fonts. Plan from this
   instead of reading the XML or guessing coordinates.
2. Change it (below). Put new things where `free` says (`box="free"`) or on the grid
   (`box={"cols": "7-12"}`: the right half of the content area), line them up with `align` and
   `distribute` instead of computing cm, and colour them with theme names (`"accent1"`) so they
   match the template.
3. `deck.py render new.pptx --out png/` writes `sheet.png`, every slide numbered in one picture:
   read that one image to see the whole deck. `--before old.pptx` writes `compare.png` with
   each slide as it was beside how it is now (paired by title and text, so inserted slides do
   not shift the pairs; a deleted slide shows where it was, with an empty right side): read it
   to confirm you changed what you meant and nothing else.
   Rendering needs PowerPoint; without it, rely on `inspect` and say the deck was not seen.
   The scripts end the hidden PowerPoint they start (one left behind would take the next file
   the user opens and show nothing), and when the user has PowerPoint open they use it without
   closing it or their presentations.

Pick the way in that fits:

- **An outline of new slides** (「この内容でスライドを作って」): write Markdown and build it in
  the user's template. `# 題` is the title slide (later `#` are section slides), `## 題` a slide,
  `- ` bullets (nested by indent, as Markdown does), `1. ` numbered items, `**太字**`, `*斜体*`,
  `[文字](https://...)` links, `![](fig.png)` a picture beside the text, `| a | b |` a table (one of each per slide)
  (`<!-- chart: column -->` on the line before turns it into a chart: column, bar, stacked,
  stacked_bar, line, pie, doughnut, area),
  `> ...` speaker notes, `<!-- layout: 名前 -->` to choose a layout. The same markup works in
  `add_slide(body=...)` and `text(...)` (pass `markup=False` for text that must keep its `*`).
  `python <skill>/scripts/deck.py layouts template.pptx` shows the layouts first;
  `deck.py build template.pptx outline.md --out new.pptx --render png/`. Text longer than its
  placeholder is set smaller to fit, never below 12 pt; what was shrunk, and what is still too
  long at 12 pt, is printed: shorten those or split the slide (`--no-fit` to keep sizes).
- **A list of edits to an existing deck**: a JSON list of steps, each `{"op": <method>, ...}`;
  `deck.py apply deck.pptx steps.json --out new.pptx --render png/`. All or nothing: when a
  step fails, the error names it and nothing is written.
- **Anything else**: your own Python script in the scratchpad that imports the class. `d.prs`
  is the python-pptx Presentation for whatever the methods do not cover. Each method is all or
  nothing too: one that raises leaves the deck exactly as it was, so a script can catch the
  error and go on. Slide and shape objects taken before a failed call belong to the copy put
  aside; take them again with `d.slide(n)` and `d.shape(n, sel)`.

  ```python
  import sys; sys.path.insert(0, r"<skill>/scripts")
  from deck import Deck
  d = Deck("template.pptx", clear=True)   # clear: start without the template's sample slides
  # no template: d = Deck.new("out.pptx", size="16:9")
  n = d.add_slide(title="売上の推移", body="前年比 12% 増\n新規顧客が牽引", picture="chart.png", notes="...")
  d.save("out.pptx"); d.check(render="png/")
  ```

| Method (slide numbers from 1, positions in cm) | Does |
|---|---|
| `add_slide(title, body, layout="auto", at, subtitle, picture, table, notes, markup=True, plain=False)` | a slide in the template's layout for the content (title slide, content, two content, section, title only, or a layout name), filled; unused placeholders removed; `markup=False` keeps `*` in code as written, `plain=True` keeps blank lines and leading spaces too |
| `insert_from(path, slides="2-4", at, keep_design=False)` | slides of another deck with their pictures and charts, on this deck's layout of the same name or kind; `keep_design=True` keeps the other deck's look (its master, the layouts used and its theme come along); another slide size is scaled and centred |
| `paste_shapes(n, path, from_slide=1, shapes=None, box=None / into=shape)` | shapes of another deck's slide (a diagram drawn elsewhere, a figure block) onto slide n, with their pictures, charts and links; ids made unique, connectors stay attached; with a box (or `"free"`, or a shape's box) they are scaled together to fit, text sizes too; theme colours take this deck's theme |
| `duplicate(n, to)`, `delete("5,7")`, `move(n, to)` | as in pptx_edit |
| `text(n, shape, text, markup=True, plain=False)`, `notes(n, text)` | text in the template's formatting, the string taken as it is (`\` stays a backslash); `plain=True`: each line one paragraph exactly as given, blank lines and leading spaces kept, so it reads back as given; speaker notes |
| `comment(n, text, shape=None, at=None, author=None)` | a review comment (レビューコメント) PowerPoint lists in its Comments pane, on a shape or at a point; author defaults to this PC's Office user |
| `picture(n, path, into=shape / box=[l,t,w,h] / replace=shape, alt=..., refit=False)` | proportions kept; `replace` swaps the image and keeps how the picture is shown; `alt` is what a screen reader says (代替テキスト; in an outline, the text in `![...]`) |
| `sections([(name, first slide), ...])` | PowerPoint's sections in the slide list (an outline makes one at each `#` heading); `sections()` reads them |
| `add_table(n, rows, box)`, `table(n, shape, rows, keep_header)` | new table in the deck's style; fill a table |
| `add_chart(n, rows, kind, box, title, legend, legend_position, labels, x_title, y_title, gridlines)`, `chart(n, shape, rows)` | a new chart PowerPoint can edit, in the theme's colours (rows: corner + series names, then category + values); replace a chart's data |
| `add_text(n, text, box, size, bold, color, align, font, east_asian, margin, anchor, line_spacing)` | a text box; `margin=0` lines its text up with the box edge (as a title's); `anchor` "top"/"middle"/"bottom"; a Latin-only `font` (Consolas) leaves Japanese in the theme's font; Japanese is marked ja-JP so PowerPoint keeps 、。 off a line's start |
| `add_shape(n, kind, box, fill="light2", line=None, text=...)`, `add_line(n, start, end, color, width, arrow="end", dash)` | a shape (rect, round, oval, diamond, triangle, chevron, arrow, callout) or a line, drawn without the theme's shadow, in theme colours; a line's ends are (x, y) in cm or shapes it is attached to, at the connection point PowerPoint uses on the side facing the other end; when a shape moves (place, align, ...) its lines are redrawn to follow |
| `order(n, shape, "front" / "back" / "forward" / "backward")` | stacking order: a background box behind the text on it |
| `place(n, shape, box / left / top / width / height)`, `style(n, shape, size, bold, color, font)`, `remove(n, shape)`, `fit(n, shape)`, `fit_all(slides, min_size=12)` | move or resize (a shape inside a group too: positions are on the slide), restyle, delete (its animations go with it), shrink to fit |
| `align(n, shapes, to, relative)` | line shapes up as drawn: `to` left, center, right, top, middle or bottom; `relative` "shapes" (default for two or more), "first" (the others come to it), "slide" or "area" (default for one) |
| `distribute(n, shapes, "horizontal" / "vertical", gap=None, within=None)` | equal space between neighbours: the first and last stay, or `gap` cm apart, or spread across `within="area"` / `"slide"` |
| `match_size(n, shapes, width=True, height=True, like=None)` | the size of the first shape (or of `like`); for pictures match one side only, or they stretch |
| `grid(n, cols=12, rows=6, gap=0.5)`, `grid_box(n, cols, rows)` | the content area (the master's body placeholder, the same on every slide) as a grid; every `box` argument takes cells: `{"cols": "1-6"}` left half, `{"cols": "7-12", "rows": "1-3"}` top right quarter, `{"cols": "2", "grid": [3, 1]}` the middle third |
| `snap(slides, tolerance=0.4)` | edges that almost line up (what `--consistency` lists) brought together, to the template's edge if one is among them; shapes lined up by their middles are left alone |
| `restore(n, shape)` | a moved placeholder back to its layout's position and size |
| `inspect(slides)`, `layouts()`, `shapes(n)`, `theme()` | the map above; layouts and their kind; shapes as data; theme colours and fonts |
| `free_area(n)` | the largest empty rectangle `[l, t, w, h]`; pass `box="free"` to `picture`, `add_table`, `add_text`, `add_shape`, `add_chart` |
| `check(slides, render)`, `render(out, slides, before)` | the layout check, named after the deck last saved; slide pictures, one sheet of all, before/after |
| `story(as_data=False)` | the deck as a story and its duplicates, numbering, agenda and term-order findings (as `pptx_story.py`) |

Colours are `"RRGGBB"` or a theme colour: `accent1` to `accent6`, `dark1`, `light1`, `dark2`, `light2`.

Shapes are named by id, exact name, `"title"` or `"ph:N"` (`shapes(n)` or `pptx_edit.py list`).

**Saving refuses a broken deck.** `save` (and every pptx_edit command) writes nothing when the
edits left the deck broken inside: a link, connector or animation naming a slide or shape that is
gone, a part twice in the file. Deleting a slide removes the links to it (their text stays), and
removing a shape lets go of the connectors attached to it, so this only fires for your own XML
edits: fix what it names.

**Look at what you made.** After every build or round of edits run the check with `--render`
(or `d.check(render=...)`), fix each problem it lists, and look at the pictures of the slides
you touched before saying the deck is done: the check finds text that spills out and shapes on
top of each other, but only your eyes find a slide that is crowded, unbalanced or off-message.
Then change what you need and check again. Without PowerPoint there are no pictures; say so.

**Duplicates and order (重複や順番を確認して直して).** Edits add slides that repeat a topic the
deck already covers, and put new slides where the story does not need them. When asked to check
for this, or after adding or moving slides yourself:

1. Run `pptx_story.py deck.pptx`. It prints the deck as a story, one row per slide (part,
   kind, title, the first lines), and the findings, each with the slides it names, the
   evidence (the lines that say the same thing, the words two slides share) and how sure it is:
   `likely` or `check`. Findings are candidates, not verdicts: read the slides named
   (`deck.py inspect deck.pptx --slides 4,9`) before deciding. `check` findings are often meant
   (a problem slide and the slide with its fix share words); dismiss those with a reason.
   Hidden slides are marked and left out of the order, numbering, agenda and term checks, which
   follow the talk as shown; `--with-hidden` checks the deck as handed out.
2. Decide each one, using the story map to see where the topic belongs:
   - two slides on one topic: keep the one at the place the story needs it (when the finding
     says one of them sits away from its part, keep the other), carry over every line, figure
     and speaker note only the other has (`text`, `paste_shapes`, `notes`), then delete the
     other. Never delete a slide whose content you have not carried over. If both are meant,
     make their titles and points tell them apart.
   - a slide whose points are already on several others: fold what is new into those slides
     and delete it, or keep it when it is meant as an overview and title it so (概要, まとめ).
   - a slide after the summary or closing slide: move it into the part it belongs to, or title
     it as an appendix (参考, 付録) when that is what it is.
   - numbering that skips or goes back: renumber the titles, or `move` the slides into order.
   - agenda out of step: make the slides follow the agenda (`move`), or rewrite the agenda when
     the new order is better. Fix the sections (`sections`) to match.
   - a term used before it is explained: explain it where it is first used, or move the slide
     that explains it earlier.
   A repeated line can be meant (the same complexity line on two methods, a note repeated on
   every command slide): leave it and say so.
3. Run `pptx_story.py` again until it reports nothing you have not decided to keep, then
   `deck.py render new.pptx --before old.pptx` and read `compare.png` to see that nothing was
   lost.
4. Tell the user each finding and what you did with it: merged slides 5 and 9 (kept 5, moved
   the cost table from 9), renumbered ④ to ③, left the repeated line on 5 and 7 because ...

When you add a slide yourself, look at the story map first: if a slide already covers the topic,
change that slide instead, and pass `at=` so the new one lands where it belongs. `add_slide`
says when another slide already has the same title.

**Story review (伝わる構成か見て, ストーリーを良くして).** Read `references/story-review.md`
first: it holds the structures that work for a proposal, a report and an explainer, and how to
write the review. In short: settle the purpose and the audience (ask when `pptx_review.py` says
`unsure`), run `pptx_story.py` and `pptx_review.py`, read the titles alone, compare with the
structure for the purpose, then give the user the deck's message in one sentence, the findings
in order of importance and the proposed storyline as old and new title lists side by side. Change
nothing until the user agrees, and never invent a number to make a title say something.

## What to say to the user

- What changed, with locations (`売上!D6`, "slide 3 title", "header").
- Any 0-hit patterns and your best guess why.
- Any feature the save may have dropped (macros, charts, pivot caches) and whether you checked.
- If the document has tracked changes and they asked for edits: whether your edits are
  tracked. `docx_replace.py` says when a file already has tracked changes; for a contract, a
  reviewed draft or anything someone else will check, use `--track` so every edit shows as a
  change in Word. Edits you write with your own python-docx code are not tracked.
