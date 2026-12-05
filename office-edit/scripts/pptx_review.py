#!/usr/bin/env python3
"""What to look at when judging whether a deck tells its story well: the facts a reviewer needs,
gathered so that the judgement (which is about the audience and the purpose, and stays a
reader's) can be made quickly and on evidence.

Usage:
    pptx_review.py deck.pptx           the review sheet (Markdown)
    pptx_review.py deck.pptx --json    the same as data
    pptx_review.py deck.pptx --type proposal|report|explainer
                                       when the guess of what the deck is for is wrong

The sheet has:
  - what the deck seems to be for (a proposal or pitch, a report, an explainer or course), with
    the words that made the guess; the checks below are weighed by it
  - the titles read alone, in order: a deck whose titles tell the story on their own is easy to
    follow ("ghost deck")
  - titles that only name a topic (費用, Background) instead of saying the point
  - where the conclusion is, and what the deck asks of its audience at the end
  - whether the problem comes before the solution
  - summary lines that no slide supports, or that follow another order than the slides
  - slides that carry a lot, parts much longer or shorter than the others, titles too long to
    take in at a glance

Each item is a signal for the reader to weigh, not a verdict. The review method that goes with
it (the structures that work for each kind of deck and how to propose changes) is in
references/story-review.md.
"""
from __future__ import annotations

import argparse
import json
import re
import statistics
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pptx_story as ps  # noqa: E402

try:
    sys.stdout.reconfigure(encoding="utf-8")  # Windows console defaults to cp932
except AttributeError:
    pass

# -- titles: a point or a topic -------------------------------------------------------------------

JA = re.compile(r"[぀-ヿ㐀-鿿]")
NUMBERING = re.compile(r"^\s*([①-⑳]|\d{1,2}\s*[.．、)）:]|(?:step|ステップ|手順|phase|part)\s*\d+\s*[:：.．]?|"
                       r"第\s*[0-9一二三四五六七八九十]+\s*[章節部])\s*", re.I)
BRACKETS = re.compile(r"\s*[（(【\[][^）)】\]]*[）)】\]]\s*$")
# a title that ends in one of these nouns names a topic: 進め方, 流れ, 結果, 費用 ...
LABEL_HEAD = re.compile(
    r"(流れ|方法|仕組み|しくみ|手順|書き方|決め方|使い方|進め方|選び方|見分け方|考え方|読み方|扱い|特徴|特長|概要|比較|"
    r"一覧|目安|観点|内容|結果|状況|中身|部品|注意|注意点|試算|事例|ポイント|こと|もの|動き|進み具合|予定|課題|対策|効果|"
    r"費用|価格|保証|背景|目的|構成|体制|全体像|紹介|機能|種類|違い|関係|役割|定義|用語|質問|ファイル|設定|準備|方針|"
    r"推移|現状|スケジュール|取り組み|検討事項|規模|声|結果|分析|計画|提案|報告|実績|要件|範囲|前提|条件|方針|まとめ)$")
# a title that ends in a verb-like noun and has a subject or object says what happens: 3 日に短縮
PRED_NOUN = re.compile(r"(短縮|削減|増加|減少|向上|改善|達成|完了|確定|実現|廃止|交換|連携|回収|成功|失敗|拡大|縮小|"
                       r"半減|倍増|解消|低下|上昇|節約|不足|超過|遅延|増|減|不要|必要|可能|不可|重要|十分|原因|"
                       r"見込み|予定どおり|一致|維持|開始|終了|移行|導入)$")
PRED_END = re.compile(r"(る|た|い|う|く|す|つ|む|ぶ|ぐ|ぬ|だ|へ|ず|ない|ある|です|ます|ません|ました|よう)$")
FRAGMENT_END = re.compile(r"(とは|について|と|ば|たら|なら|ので|から|けど|か|には|では|に|の)$")
QUESTION = re.compile(r"[?？]$")
EN_VERBS = set("""is are was were be been will would can could should must may might has have had do does did
rose fell grew grow grows cut cuts catches catch takes take took makes make made gives give wins win won beats
doubled halved improves improved improve reduces reduced reduce increases increased increase drops dropped drop
shows show showed works work worked fails failed fail comes come came saves save saved keeps keep kept lets let
gets get got runs run ran needs need needed costs cost pays pay paid falls fall leads lead led helps help helped
means mean meant lowers lowered raises raised stays stay stayed remains remain beat outperforms outperformed
merge read add use avoid never always start stop choose pick move""".split())
# verbs that are rarely nouns in a title, with their -s and -ed forms
for _v in """want drive spend buy sell prefer expect require deliver depend reach exceed matter scale lose hold create
enable allow prevent solve replace become happen rely ship rise slow outpace outweigh begin go grow double halve triple
attract retain convert boost hurt block delay speed simplify reduce cause explain depend struggle ignore miss succeed
outgrow overtake surpass trail lag peak recover rebound stall shrink widen narrow close churn open achieve approve disrupt
accelerate add adopt affect agree aim align apply arrive ask assume attend avoid break bring call carry change check
claim clear collect combine come commit compare compete complete concentrate confirm connect consider contain continue
contribute control convince count cover cross decide decline define demand deploy describe destroy determine develop
differ disappear discover drag ease eliminate emerge encourage end ensure enter equal escape establish evolve exist
expand explore extend face fail feel fill find finish fit fix flatten focus follow force form free gain generate give
guarantee handle hire hope identify impact imply include indicate influence inform involve join jump justify know last
launch learn leave let limit link live look lower maintain manage meet mislead motivate notice obtain occur offer
operate outlast outperform outrun outsell overcome own pass perform plateau point prepare present produce promise
protect prove provide publish pull push put raise rank realise realize receive recommend record reflect remove repeat
represent resist resolve respond restore return reveal rise risk save see seem send serve settle shift shorten skip
spread stand stay steal step strengthen suffer suggest supply surge sustain switch target tend thrive tighten track
trade transform trigger triple turn understand unlock vary wait waste weaken widen win worsen""".split():
    EN_VERBS.update({_v, _v + "s", _v + "es", _v + "d", _v + "ed", _v.rstrip("e") + "ed", _v.rstrip("y") + "ies",
                     _v.rstrip("y") + "ied"})
EN_VERBS.update("began begun went gone spent bought sold lost held became rose risen grew grown shrank".split())
EN_QUESTION = re.compile(r"^(why|what|how|when|who|which|where)\b", re.I)


def _core(title: str) -> str:
    """The title without its numbering, a trailing (note), and the label before a dash."""
    t = unicodedata.normalize("NFKC", title).strip()
    t = NUMBERING.sub("", t)
    t = BRACKETS.sub("", t).strip()
    return t


def title_kind(title: str) -> str:
    """'point' when the title says something (a claim, a result, an action), 'topic' when it only
    names what the slide is about, '' when there is nothing to judge."""
    t = _core(title)
    if not t:
        return ""
    parts = [p.strip() for p in re.split(r"\s+[—–-]{1,2}\s+|：|: ", t) if p.strip()]
    if any(_says(p) for p in parts[1:]) or _says(t):    # "マージソート — 分けて混ぜ合わせる" says it after the dash
        return "point"
    return "topic"


EN_FUNCTION = set("""a an the of to in on at by for from with and or but as per via vs than into over under about
across after before between during within without our your their its this that these those my we you they it he
she i me us them his her not no all any each every more most less least some many much few other such very just
also only even still now then here there what which who how why when where one two three four five six seven
eight nine ten several many few top key""".split())
EN_PREP_AFTER_NOUN = {"by", "of", "for", "per", "in", "on", "at", "from", "across", "with", "vs", "and", "or", "to"}
EN_PLURAL_MODIFIERS = {"sales", "operations", "news", "analytics", "logistics", "systems", "services", "goods",
                       "savings", "earnings", "communications", "results", "customers", "partners", "products",
                       "users", "jobs", "rights", "accounts", "payments", "contracts", "materials", "parts"}


def _english_clause(low: list[str]) -> bool:
    """A verb found by position when the word list does not know it: after a plural noun
    ("customers answer", "firms churn"), or an -s word after a singular noun that goes on to an
    object ("checkout lifts conversion"; but "tickets by category" is a plural noun)."""
    adverbs = {"still", "now", "already", "also", "often", "never", "always", "rarely", "usually", "only", "just"}
    low = [w for w in low if w not in adverbs] if len(low) > 3 else low     # "weather still disrupts"
    for i in range(1, len(low) - 1):
        prev, w, nxt = low[i - 1], low[i], low[i + 1]
        if w in EN_FUNCTION or prev in EN_FUNCTION or w.endswith("ing") or not w.isalpha():
            continue
        plural_prev = prev.endswith("s") and not prev.endswith(("ss", "us", "is", "ics")) and len(prev) > 3
        if plural_prev and prev not in EN_PLURAL_MODIFIERS and not w.endswith("s"):
            return True
        if (not plural_prev and w.endswith("s") and not w.endswith(("ss", "us", "is", "ics")) and len(w) > 3
                and nxt not in EN_PREP_AFTER_NOUN):
            return True
    return False


def _says(t: str) -> bool:
    if JA.search(t):
        t = re.sub(r"[。．.!！]+$", "", t).strip()
        if QUESTION.search(t) or FRAGMENT_END.search(t):
            return False
        if re.search(r"[぀-ヿ㐀-鿿\w]は[^\s].{1,}", t) and not re.search(r"(では|には|とは)", t):
            return True                      # 「問い合わせの 6 割は操作方法」: A は B is a claim
        if LABEL_HEAD.search(t) and not re.search(r"(ない|ある|いる|する|できる)$", t):
            return False                     # 扱い, 違い end in い but are nouns
        if PRED_END.search(t):
            return True
        clause = re.search(r"[をがは]", t) or re.search(r"\d", t)
        if PRED_NOUN.search(t) and clause:
            return True
        if LABEL_HEAD.search(t):
            return False
        return bool(re.search(r"[がは]", t)) and len(t) >= 8     # パスワードの使い回しが最大の原因
    words = re.findall(r"[A-Za-z][A-Za-z'-]*", t)
    if not words or EN_QUESTION.match(t) or QUESTION.search(t):
        return False
    low = [w.lower() for w in words]
    det = ("a", "an", "the", "this", "that", "our", "your", "their", "its", "every", "each")
    both = {"run", "runs", "work", "works", "cost", "costs", "use", "help", "need", "needs", "lead", "pay", "show",
            "cut", "cuts", "drop", "start", "stop", "move", "read", "add", "save", "keep", "get", "make", "take", "fall",
            "win", "catch", "increase", "increases", "decrease", "improve", "merge", "choose", "pick", "cause",
            "impact", "risk", "change", "plan", "control", "target", "record", "point", "rank", "step", "trade", "track",
            "return", "close", "open", "end", "face", "form", "turn", "rise", "launch", "check", "count", "demand",
            "offer", "supply", "shift", "switch", "fit", "fix", "focus", "limit", "link", "look", "call", "cover", "gain",
            "jump", "lag", "peak", "stall", "surge", "waste", "wait", "spread", "stand", "transform", "trigger", "learn"}
    last = len(low) - 1
    # "a failed run": a word after an article is an adjective, a noun-or-verb word at the end a noun
    verb = lambda w: w in EN_VERBS or (w.endswith("s") and w[:-1] in EN_VERBS)          # starts, needs
    finite = [w for i, (prev, w) in enumerate(zip(low, low[1:]), start=1)
              if verb(w) and prev not in det and not ((w in both or w[:-1] in both) and i == last)
              and not (i == last and len(low) <= 3 and w.endswith(("ed", "en")))]   # "Lessons learned"
    imperative = (low[0] in EN_VERBS and len(low) > 1 and not low[0].endswith(("s", "ed"))
                  and (low[0] not in both or low[1] in det))        # "Read the first error", not "Open issues"
    if finite or imperative:
        return True                      # "Read the first error", "Onboarding takes under a day"
    if _english_clause(low):
        return True
    if low[0].endswith("ing"):
        return False                     # "Getting started", "Reading a failed run"
    for i, (prev, w) in enumerate(zip(["^"] + low, low)):
        # "Costs climbed after March"; not "Lessons learned", where the participle closes a noun phrase
        if prev not in ("a", "an", "the", "^") and i < len(low) - 1 and re.fullmatch(r"\w{3,}(ed|es)", w):
            return True
    return False


# -- what kind of deck ----------------------------------------------------------------------------

TYPES = {
    "proposal": re.compile(r"提案|ご提案|導入|効果|費用|投資|回収|削減|お願い|ご判断|ご承認|承認|決裁|稟議|価格|特長|"
                           r"原因|コスト|制度化|早める|減らす|増やす|改善する|"
                           r"導入事例|お問い合わせ|proposal|propose|recommend|business case|roi|pricing|investment|"
                           r"benefits?|savings?|decision|approve", re.I),
    "report": re.compile(r"報告|進捗|状況|結果|実績|月度|四半期|課題|リスク|予定|振り返り|status|report|results?|survey|"
                         r"review|progress|quarter|q[1-4]\b|findings|kpi|actuals?", re.I),
    "explainer": re.compile(r"研修|入門|基本|しくみ|仕組み|とは|勉強会|講座|学ぶ|使い方|作り方|方法|手順|比較|解説|"
                            r"手引き|ハンズオン|作る|作成する|設定する|始める|how|guide|onboarding|introduction|basics|"
                            r"tutorial|course|training|explained|step", re.I),
}


def deck_type(slides: list[dict]) -> tuple[str, dict, list[str]]:
    """The kind of deck by the words of its title slide (counted three times) and its titles."""
    score = {k: 0 for k in TYPES}
    seen: dict[str, set] = {k: set() for k in TYPES}
    for s in slides:
        weight = 2 if s["kind"] == "title" else 1
        text = s["title"] + (" " + " ".join(s["lines"][:2]) if s["kind"] == "title" else "")
        for k, rx in TYPES.items():
            hits = {m.group(0).lower() for m in rx.finditer(text)}
            if hits:
                score[k] += weight * len(hits)
                seen[k] |= hits
    steps = sum(1 for s in slides if s["kind"] == "content" and NUMBERING.match(s["title"] or ""))
    if steps >= 3:                       # ① ② ③ or Step 1, 2, 3 titles: a how-to
        score["explainer"] += 2
        seen["explainer"].add("numbered steps")
    best = max(score, key=lambda k: score[k])
    ranked = sorted(score.values(), reverse=True)
    sure = ranked[0] > 0 and ranked[0] >= ranked[1] * 1.5
    return (best if sure else "unsure"), score, sorted(seen[best])[:8]


def _maybe_persuasive(kind: str, scores: dict) -> bool:
    """Not judged a proposal or report, but close enough that the checks for one still matter."""
    top = max(scores.values()) or 1
    return kind in ("explainer", "unsure") and max(scores["proposal"], scores["report"]) >= 0.5 * top > 0


# -- the checks ---------------------------------------------------------------------------------

ASK = re.compile(r"お願い|ご判断|ご承認|ご決裁|ご検討|決めてほしい|決定してください|ご協力|次のステップ|次の一歩|"
                 r"次にやること|今後の進め方|アクション|行動|宿題|next steps?|decision|we ask|ask\b|approve|action items?|"
                 r"call to action|to do next|お問い合わせ|ご相談|contact", re.I)
PROBLEM = re.compile(r"課題|問題|現状|困|悩み|こんな方|こんなこと|ありませんか|かかる|遅い|多い|不足|リスク|障害|失敗|なぜ|背景|challenge|problem|pain|"
                     r"issue|why|today|current|risk|cost of", re.I)
SOLUTION = re.compile(r"解決|対策|提案|導入|しくみ|仕組み|機能|特長|方法|解消|改善策|solution|approach|how it works|"
                      r"we will|our plan|features?|proposal|recommend", re.I)
CONCLUSION = re.compile(r"結論|要点|要約|サマリ|概要|まとめ|ポイント|ひとことで|一枚で|1 枚で|summary|"
                        r"key (points|findings|takeaways)|at a glance|in brief|in short|in one slide|tl;?dr|"
                        r"executive|bottom line", re.I)
WHY = re.compile(r"目的|ねらい|狙い|なぜ|背景|できること|できるようになる|わかること|分かること|学べること|メリット|"
                 r"役立つ|purpose|goal|why|what you will|you will learn|benefits?|you will be able", re.I)
PARAGRAPH = 150          # one paragraph longer than this is a wall of text
OVERVIEW = re.compile(r"全体|概要|流れ|全体像|ロードマップ|overview|big picture|roadmap|at a glance|agenda", re.I)
NEXT = re.compile(r"今後|予定|対策|再発防止|防ぐ|までに|月中|週中|来月|来週|来期|次回|次の|進める|始める|取り組む|"
                  r"next|plan|will|going to|by (end of|january|february|march|april|may|june|july|august|"
                  r"september|october|november|december|q[1-4])|roadmap", re.I)
DENSE_LINES = 8          # more lines than this on one slide is a lot to take in
DENSE_CHARS = 300        # characters of body text (Japanese); English counts words x 5
LONG_TITLE_JA = 40
LONG_TITLE_EN_WORDS = 14


def _stem(tok: str) -> str:
    """steps -> step, so a summary in other word forms still finds its slides."""
    kind, w = tok.split(":", 1)
    if kind == "w" and len(w) > 3 and w.endswith("s") and not w.endswith("ss"):
        w = w[:-1]
    return kind + ":" + w


def _weight(text: str) -> int:
    """A length comparable across languages: Japanese characters (punctuation too), or English words x 5."""
    ja = len(JA.findall(text)) + len(re.findall(r"[、。，．・「」（）！？]", text))
    return ja + 5 * len(re.findall(r"[A-Za-z]+", text))


def review(prs, kind: str | None = None, with_hidden: bool = False) -> dict:
    every = ps.read(prs)
    # the story the audience sees: hidden (backup) slides are not part of it unless asked
    slides = every if with_hidden else [s for s in every if not s["hidden"]]
    guess, scores, why = deck_type(slides)
    told_type = kind is not None
    kind = kind or guess
    content = [s for s in slides if s["kind"] == "content"]
    n_all = len(slides)
    out: dict = {"type": kind, "type_guess": guess, "type_scores": scores, "type_words": why, "signals": [],
                 "hidden": [s["n"] for s in every if s["hidden"]], "with_hidden": with_hidden}
    pos = {s["n"]: i for i, s in enumerate(slides, start=1)}     # place in the talk

    def signal(name, level, message, slides_=(), items=()):
        out["signals"].append({"name": name, "level": level, "message": message,
                               "slides": list(slides_), "items": list(items)})

    # titles read alone
    out["titles"] = [{"n": s["n"], "kind": s["kind"], "part": s["part"], "title": s["title"],
                      "says": title_kind(s["title"]) if s["kind"] == "content" else ""} for s in slides]
    # an ask or contact slide is rightly titled by what it is (ご判断いただきたいこと)
    topics = [s for s in content if title_kind(s["title"]) == "topic" and not ASK.search(s["title"])]
    if content:
        share = len(topics) / len(content)
        persuasive = kind in ("proposal", "report")
        if topics and (share >= 0.5 or (persuasive and share >= 0.3)):
            signal("topic_titles", ("high" if share >= 0.5 else "medium") if persuasive else "low",
                   f"{len(topics)} of {len(content)} content titles name a topic instead of saying the point"
                   + (" — in a proposal or report the titles alone should carry the argument" if persuasive else
                      " — fine for reference slides, but a title that says what to remember helps the reader"),
                   [s["n"] for s in topics], [f"slide {s['n']}: {s['title']}" for s in topics])
    long_titles = [s for s in content if (_weight(s["title"]) > LONG_TITLE_JA if JA.search(s["title"])
                                           else len(s["title"].split()) > LONG_TITLE_EN_WORDS)]
    if long_titles:
        signal("long_titles", "low", "Titles too long to take in at a glance", [s["n"] for s in long_titles],
               [f"slide {s['n']}: {s['title']}" for s in long_titles])

    # where the conclusion is, and the ask
    concl = [s for s in slides if s["kind"] in ("summary",) or (s["kind"] == "content" and CONCLUSION.search(s["title"]))]
    first_body = next((pos[s["n"]] for s in slides if s["kind"] in ("content", "summary", "section")), 1)
    early = [s for s in concl if pos[s["n"]] <= first_body + 1]
    up = ps.answer_up_front(slides)
    if not early and up:
        early = [s for s in slides if s["n"] == up]     # an opening slide whose points the body explains
    late = [s for s in concl if pos[s["n"]] > n_all / 2]
    out["conclusion"] = {"early": [s["n"] for s in early], "late": [s["n"] for s in late]}
    cover = next((s for s in slides if s["kind"] == "title"), None)
    told = [x for x in (cover["lines"] if cover else []) if title_kind(x) == "point"]
    maybe = not told_type and _maybe_persuasive(kind, scores)
    hedge = "If this deck argues for a decision: " if maybe else ""
    if (kind in ("proposal", "report") or maybe) and not early and len(content) >= 4:
        signal("conclusion_late", "low" if maybe else "medium" if told else "high",
               hedge + "The conclusion is not up front: " + (f"the summary comes only at slide {late[0]['n']}" if late
                                                     else "there is no summary slide")
               + (f"; the title slide says {told[0]!r}, but no slide opens with the answer and why"
                  if told else "")
               + " — a busy reader of a proposal or report wants the answer first (結論から)",
               [s["n"] for s in late])
    if kind == "explainer" and not late and len(content) >= 4:
        signal("no_summary", "medium", "No summary at the end: an explainer should close on what to remember")
    tail = slides[max(0, n_all - 3):]
    asks = [s for s in tail if ASK.search(s["title"]) or any(ASK.search(x) for x in s["top"])]
    out["ask"] = [s["n"] for s in asks]
    if (kind == "proposal" or (maybe and scores["proposal"] >= scores["report"])) and not asks:
        signal("no_ask", "low" if maybe else "high",
               hedge + "The last slides do not ask for anything: say what you want the audience to decide or do "
                       "(ご判断いただきたいこと, 次の一歩)")
    ahead = [s for s in tail if NEXT.search(s["title"]) or any(NEXT.search(x) for x in s["top"])]
    if kind == "report" and not asks and not ahead:
        signal("no_next", "medium", "The report does not end on next steps or what is needed from the audience")

    # problem before solution
    def first(rx):
        for s in content:
            if rx.search(s["title"]) or (s["part"] and rx.search(s["part"])):
                return s
        return None
    prob, sol = first(PROBLEM), first(SOLUTION)
    out["problem_solution"] = {"problem": prob["n"] if prob else None, "solution": sol["n"] if sol else None}
    if kind == "proposal" and sol and (not prob or sol["n"] < prob["n"]):
        signal("solution_first", "high" if prob else "medium",
               (f"The solution (slide {sol['n']} {sol['title']!r}) comes before the problem "
                f"(slide {prob['n']} {prob['title']!r})" if prob else
                f"The solution (slide {sol['n']} {sol['title']!r}) is not preceded by a problem the audience feels")
               + " — say why change is needed before what to change", [sol["n"]] + ([prob["n"]] if prob else []))

    # the summary against the body
    skip = ps._boilerplate(slides)
    vecs = ps._vectors(content, skip)
    idf = ps._idf(content, skip)
    for summ in [s for s in slides if s["kind"] == "summary" and pos[s["n"]] > n_all / 2]:
        matches, unsupported = [], []
        before = [s for s in content if s["n"] < summ["n"]]
        known = set()
        for s in before:
            for x in s["lines"] + [s["title"]]:
                known |= {_stem(t) for t in ps.tokens(x)}
        for line in summ["top"]:
            toks = set(ps.tokens(line))
            if len(toks) < 2:
                continue
            weight = lambda ts: sum(idf.get(t, max(idf.values(), default=1.0)) for t in ts)
            covered = weight({t for t in toks if _stem(t) in known}) / (weight(toks) or 1.0)
            best, best_detail, where_detail = 0.0, 0.0, None
            for s in content:
                if s["n"] >= summ["n"]:
                    continue
                v = max([ps.line_alike(toks, set(ps.tokens(x)), idf) for x in s["lines"] + [s["title"]]] or [0.0])
                q = {t: 1.0 for t in toks}
                v = max(v, ps.cosine(vecs[s["n"]], {t: x / (len(q) ** 0.5) for t, x in q.items()}) * 1.2)
                best = max(best, v)
                if v > best_detail and not OVERVIEW.search(s["title"]):
                    best_detail, where_detail = v, s["n"]
            strong = where_detail if best_detail >= 0.45 else None   # an overview matches every line: order by detail
            if best < 0.3 and covered < 0.5:          # neither one slide nor the body as a whole says it
                unsupported.append((line, covered))
            elif strong is not None:
                matches.append((line, strong))
        if unsupported:
            new = any(c < 0.15 for _, c in unsupported)     # shares almost no words: something new, not a rewording
            signal("summary_unsupported", "medium" if new else "low",
                   f"Summary (slide {summ['n']}) says things no earlier slide explains"
                   + ("" if new else " (or says them in other words: check)"), [summ["n"]],
                   [f"{line} ({c:.0%} of its words appear earlier)" for line, c in unsupported])
        order = [n for _, n in matches]
        part_of = {s["n"]: s["part"] for s in slides}
        # only a jump between parts is a different order; within one part slides may be recapped as fits
        crossed = any(b < a and part_of.get(b) != part_of.get(a) for a, b in zip(order, order[1:]))
        if len(order) >= 3 and crossed:
            signal("summary_order", "low", f"Summary (slide {summ['n']}) follows another order than the slides",
                   [summ["n"]], [f"{line!r} → slide {n}" for line, n in matches])

    # how much each slide carries, how long each part is
    dense = []
    for s in content:
        table_rows = {" | ".join(r) for t in s["tables"] for r in t}
        # sentences only: table rows, code and the short labels of a diagram are read differently
        body = [x for x in s["lines"] if x not in table_rows and x not in s.get("code", ()) and _weight(x) >= 12]
        text = "\n".join(body)
        longest = max((_weight(x) for x in body), default=0)
        if (_weight(text) > DENSE_CHARS or (len(body) > DENSE_LINES and _weight(text) > DENSE_CHARS / 2)
                or longest > PARAGRAPH):
            dense.append((s, _weight(text), len(body)))
    if dense:
        signal("dense", "medium", "Slides that carry a lot: one point per slide is easier to follow "
                                  "(split, move detail to the notes, or show it as a figure)",
               [s["n"] for s, _, _ in dense], [f"slide {s['n']} {s['title']!r}: {w} chars in {k} sentences" for s, w, k in dense])
    parts: dict[str, int] = {}
    for s in content:
        parts[s["part"]] = parts.get(s["part"], 0) + 1
    named = {p: c for p, c in parts.items() if p}
    if len(named) >= 3:
        med = statistics.median(named.values())
        thin = [p for p, c in named.items() if c == 1 and med >= 3]
        thick = [p for p, c in named.items() if c > max(6, 2.5 * med)]
        if thin or thick:
            signal("balance", "low", "Parts of very different length: a part of one slide may belong in its "
                                     "neighbour, a long part may want splitting",
                   [], [f"{p!r}: {named[p]} slide(s)" for p in thin + thick] + [f"typical: {med:g}"])
    # explainers: is the why there before the how?
    if kind == "explainer" and content:
        why_ = next((s for s in content[:3] if PROBLEM.search(s["title"]) or WHY.search(s["title"])
                     or any(WHY.search(x) for x in s["top"])), None)
        if not why_:
            signal("no_why", "low", "The first slides do not say why the topic matters to the audience "
                                    "(目的, なぜ, what you will be able to do)")
    order_ = {"high": 0, "medium": 1, "low": 2}
    out["signals"].sort(key=lambda x: order_[x["level"]])
    return out


# -- output --------------------------------------------------------------------------------------

TYPE_NAMES = {"proposal": "a proposal or pitch (persuade, then ask)", "report": "a report (answer, evidence, next steps)",
              "explainer": "an explainer or course (why, what, how, recap)", "unsure": "unclear"}


def to_markdown(src: Path, rep: dict) -> str:
    out = [f"# pptx_review: {src.name}", ""]
    t = rep["type"]
    out.append(f"**Looks like {TYPE_NAMES.get(t, t)}**" + (f" (words: {', '.join(rep['type_words'])})"
                                                          if rep["type_words"] and t != "unsure" else "")
               + (f"; scores {rep['type_scores']}" if t == "unsure" else ""))
    out += ["Confirm the purpose and the audience before judging; rerun with --type if the guess is wrong.", ""]
    if rep.get("hidden"):
        out += [f"Hidden slide(s) {', '.join(map(str, rep['hidden']))}: "
                + ("read with the others (--with-hidden)." if rep.get("with_hidden") else
                   "left out, as the audience does not see them (--with-hidden to include them)."), ""]
    out += ["## Titles read alone", "", "Read these as if they were the whole talk. Does the story hold?", ""]
    for x in rep["titles"]:
        mark = {"topic": "  (topic only)", "point": ""}.get(x["says"], f"  [{x['kind']}]")
        if x["says"] == "topic" and ASK.search(x["title"]):
            mark = "  (the ask)"
        out.append(f"{x['n']}. {x['title']}{mark}")
    out += ["", "## Signals", ""]
    if not rep["signals"]:
        out.append("None. Still read the titles above against the purpose and the audience.")
    for sgl in rep["signals"]:
        out.append(f"- ({sgl['level']}) {sgl['message']}")
        out += [f"  - {i}" for i in sgl["items"][:12]]
        if len(sgl["items"]) > 12:
            out.append(f"  - … {len(sgl['items']) - 12} more")
    out += ["", "How to review with these: references/story-review.md", ""]
    return "\n".join(out)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file", type=Path)
    ap.add_argument("--type", choices=["proposal", "report", "explainer"])
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--with-hidden", action="store_true", help="read the hidden slides too")
    a = ap.parse_args(argv)
    if not a.file.exists():
        sys.exit(f"[pptx_review] file not found: {a.file}")
    from pptx import Presentation
    rep = review(Presentation(a.file), a.type, a.with_hidden)
    if a.json:
        print(json.dumps(rep, ensure_ascii=False, indent=1, default=str))
    else:
        print(to_markdown(a.file, rep))
    return 0


if __name__ == "__main__":
    sys.exit(main())
