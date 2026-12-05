# Reviewing whether a deck tells its story well

Use this when the user asks whether a deck gets its message across (伝わる構成か, ストーリーを見て,
流れを良くして), or asks you to restructure one. `pptx_story.py` finds what is broken (a slide
said twice, numbering that skips); this is about what is weak: the order of the argument, titles
that do not say anything, a deck that ends without asking for anything.

The judgement is yours, made for a purpose and an audience. `pptx_review.py` gathers the facts it
rests on; it does not decide. A signal that does not fit the purpose is dismissed with a reason.

## 1. Settle the purpose and the audience first

Every rule below depends on them. Before judging, write down in one line each:

- **What the deck is for**: to get a decision (a proposal, a pitch), to inform about a state
  (a report), or to teach (an explainer, a course).
- **Who listens**: decision makers with little time, peers who know the subject, newcomers.
- **What the audience should think or do afterwards**, in one sentence. If you cannot write it,
  the deck probably does not know it either: that is the first finding.

`pptx_review.py` guesses the purpose from the deck's words and says which words. When the guess
is `unsure`, when the deck is short of clues, or when the guess contradicts what the user said,
ask the user instead of guessing; then rerun with `--type`.

## 2. Gather the facts

```bash
python <skill>/scripts/pptx_story.py deck.pptx      # what is broken: repeats, order, numbering, agenda, terms
python <skill>/scripts/pptx_review.py deck.pptx     # what is weak: titles, conclusion, ask, order, density
```

Fix what `pptx_story` reports first, or at least know it: a duplicated slide distorts every
judgement about the flow.

## 3. Read the titles alone

`pptx_review.py` prints the titles in order. Read them as if they were the whole talk (the
"ghost deck" test). In a good deck they tell the story on their own; the slides only prove it.

- **Horizontal logic**: does each title follow from the one before? Where does the reader
  have to guess why the next slide comes?
- **Vertical logic**: does each slide's body support its title? A title that claims
  "3 日に短縮できる" needs the evidence under it, not a description of the system.
- One point per slide. A slide that makes two points is two slides, or one point and detail
  for the notes.

## 4. Compare with the structure that fits the purpose

### A proposal or pitch: persuade, then ask

1. **The answer first**: one slide with what you propose, why, what it brings and costs, and
   what you ask. A decision maker may stop listening after it. (結論から)
2. **The problem the audience feels**, with numbers: what it costs them today.
3. **The cause**: why the problem happens. The solution must answer this cause.
4. **The solution**: how it removes the cause. Not a feature list.
5. **The effect and the cost**, each with a comparison: before and after, against the plan or
   the alternative. A number without a comparison does not persuade.
6. **Risks and how they are handled**.
7. **The plan**: the first step should be small and safe (a trial).
8. **The ask**: what to decide, by when, at what cost. (ご判断いただきたいこと)

Check with SCQA: Situation, Complication, Question, Answer. If the complication (why act now)
is missing, the audience has no reason to listen to the answer.

### A report: answer, evidence, next steps

1. **The answer first**: on track or not, in one line, with the two or three facts behind it.
2. **Evidence by area**: results against the plan or the last period, each with its number.
3. **Issues and risks**: each with an owner and what is being done.
4. **Next steps and what is needed from the audience**: who does what by when; the decisions or
   help you need from them.

Titles say the finding ("帳票の差異は 12 件まで減った"), not the area ("帳票の確認状況").

### An explainer or course: why, what, how, recap

1. **Why it matters to the audience**: what they will be able to do afterwards.
2. **The big picture**: a map of what comes, so each part has a place.
3. **Concepts and steps in the order they depend on each other**: explain a term before it is
   used (`pptx_story` reports terms used early).
4. **An example or exercise** for each key step.
5. **Common mistakes** and how to notice them.
6. **A recap**: three points to remember, and where to go next.

Topic titles are acceptable here ("ブランチとは"), but the recap must state the points.

## 5. Write the review

Give the user, in this order:

1. **The deck's message in one sentence**, as you read it, and whether the titles carry it.
2. **The findings, most important first**, each with the slides it concerns and what to do.
   Order by effect on the audience: a missing answer or ask matters more than a long title.
   Say which signals you dismissed and why (a reference slide may keep a topic title).
3. **The proposed storyline** as two lists side by side: the current titles in order, and the
   proposed ones (rewritten titles, slides moved, merged, split, added, removed), so the user
   sees the whole new flow at once:

   ```
   now                                   proposed
   1  経費精算の電子化のご提案              1  経費精算の電子化のご提案
   -                                     2  (new) 精算を 12 日から 3 日にし、経理の作業を 3 分の 1 にする
   2  本日の内容                          3  本日の内容
   4  ① 紙の申請に時間がかかる              4  申請から支払いまで 12 日かかっている
   ...
   14 まとめ                              15 (new) 営業部での試行（1 か月）をご承認ください
   ```

4. **What you need from the user**: facts only they have (the number behind a claim, the
   decision date) and their agreement before you change anything.

Do not invent numbers, results or decisions to make a title say something: ask, or write the
title with a placeholder the user fills (「〇〇 を △△ に短縮」). Keep the author's facts and
voice; change the order, the titles and the emphasis.

## 6. Apply, once the user agrees

- Rewrite titles with `deck.py` `text(n, "title", ...)`; move slides with `move`; add the
  summary and the ask with `add_slide(..., at=)`; merge with `text` / `paste_shapes` / `notes`
  and then `delete`; split by `duplicate` and trimming each copy.
- Then run `pptx_story.py` (nothing broken by the moves), `pptx_review.py` (the signals you
  meant to fix are gone), `pptx_check.py --render` (titles that now wrap or overflow) and
  `deck.py render new.pptx --before old.pptx` to show the user the before and after.

## What each signal usually means

| Signal | Usually | Fix |
|---|---|---|
| `topic_titles` | the argument lives in the speaker's head, not on the slides | rewrite each title as the point of its slide; for reference slides, leave it and say so |
| `conclusion_late` | the audience waits until the end to learn what you want | add an answer-first slide after the title (or the agenda) |
| `no_ask` / `no_next` | the deck ends without a decision or an action | end on what to decide or do, by whom, by when |
| `solution_first` | the audience hears the answer before feeling the problem | move the problem and its cost before the solution |
| `summary_unsupported` | the summary claims something the body never shows | prove it in the body, or drop it from the summary |
| `summary_order` | the recap jumps around | follow the order of the slides |
| `dense` | a slide makes several points, or is a wall of text | one point per slide; detail to the notes or a figure |
| `balance` | one part is a single slide, another a long list | merge the thin part into its neighbour; split or move detail to an appendix |
| `long_titles` | titles that need two readings | cut to the point; the rest goes into the body |
| `no_summary` | an explainer ends without what to remember | add a recap of three points |
| `no_why` | the audience does not learn why the topic matters to them | open with what they will be able to do |
