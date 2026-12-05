#!/usr/bin/env python3
"""How well pptx_review gathers the facts for a story review, measured on titles and decks written for it.

Usage:
    review_bench.py              print the score; exit 1 below the bar
    review_bench.py --verbose    every title and deck with what was found

Four parts:
  - titles: 297 slide titles labelled by hand as saying a point (M) or naming a topic (L), in
    Japanese and English. TITLES was used to write the rules. HELD, HELD2, HELD3 and FINAL were
    each written after the rules of their time and labelled before running; on their first run
    they scored 92%, 90%, 80% (English only) and 92% (FINAL: Japanese 20 of 20, English 17 of
    20). Each was then used to fix what it showed, FINAL included, so none of them is unseen
    any more: every set is right now, and the first-run figures are the honest ones.
  - decks: a well-told proposal that must raise nothing loud, seven versions of it that each
    break one thing (topic titles, the conclusion only at the end, no ask, the solution before
    the problem, a summary that says something new, a wall of text, unbalanced parts), and seven
    decks written afterwards in a natural style (HELD_DECKS, HELD_DECKS2). On their first run
    two of four and one of three of those were fully right; the misses led to the structural
    checks now in pptx_review (an opening slide whose lines the later slides explain is a
    conclusion up front, deadlines count as next steps, and so on).
  - deck type: the purpose guessed for the eight clean decks of story_bench.py, and what a
    reviewer would raise on four of them.
  - after the review: the expense proposal reworked as references/story-review.md says (answer
    up front, titles that say the point, the ask after the summary) must leave nothing loud for
    pptx_review and nothing likely for pptx_story; both once complained about what the review
    added, which is how the two came to share the test for an answer up front.
"""
import contextlib
import io
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "office-edit" / "scripts"))
sys.path.insert(0, str(ROOT / "tests"))

MIN_TITLES = 0.95

# -- titles used to write the rules ------------------------------------------------------------------

TITLES = [
    # labels: topics, nouns, questions, fragments
    ("費用", "L"), ("導入の進め方", "L"), ("課題", "L"), ("今後の予定", "L"), ("リスクと対策", "L"),
    ("工程ごとの進み具合", "L"), ("データ移行リハーサルの結果", "L"), ("帳票の確認状況", "L"), ("URL の部品", "L"),
    ("リクエストの中身", "L"), ("レスポンスの中身", "L"), ("主なステータスコード", "L"), ("HTTPS と TLS", "L"),
    ("ブランチとは", "L"), ("マージと競合", "L"), ("リポジトリとコミット", "L"), ("コミットメッセージの書き方", "L"),
    ("変更を記録する流れ", "L"), ("Git で何ができるか", "L"), ("見込まれる効果", "L"), ("価格と保証", "L"),
    ("導入までの流れ", "L"), ("よくある質問", "L"), ("しくみ", "L"), ("停電のときの動き", "L"), ("電気代の試算", "L"),
    ("こんな方に", "L"), ("ソラタメ 7 の特長", "L"), ("情報漏えいが起きると", "L"), ("パスワードの決め方", "L"),
    ("多要素認証", "L"), ("フィッシングメール", "L"), ("添付ファイル", "L"), ("持ち出しと紛失", "L"),
    ("登場するファイル", "L"), ("全体の流れ", "L"), ("6 つのソートの比較", "L"), ("実測: 要素数と処理時間", "L"),
    ("使い分けの目安", "L"), ("比べる観点", "L"), ("各ツールの特徴", "L"), ("個人向けの料金（月額・米ドル）", "L"),
    ("入力したデータの扱い", "L"), ("用途別の選び方の目安", "L"), ("導入するときの注意", "L"),
    ("標準の sorted の中で起きること", "L"), ("クイックソートの処理の流れ", "L"), ("よくある失敗と見分け方", "L"),
    ("背景", "L"), ("現状", "L"), ("プロジェクト体制", "L"), ("売上の推移", "L"), ("競合との比較", "L"),
    ("アンケート結果", "L"), ("今期の取り組み", "L"), ("検討事項", "L"), ("システム構成", "L"), ("スケジュール", "L"),
    ("なぜ今なのか", "L"), ("新サービスについて", "L"), ("市場規模", "L"), ("顧客の声", "L"),
    ("Who answered", "L"), ("Actions for Q4", "L"), ("Why we use CI", "L"), ("What triggers a run", "L"),
    ("Reading a failed run", "L"), ("Step 2: Build", "L"), ("Step 1: Checkout and cache", "L"),
    ("1. Overall satisfaction", "L"), ("4. Pricing", "L"), ("Background", "L"), ("Market overview", "L"),
    ("Pricing options", "L"), ("Customer feedback", "L"), ("Next steps", "L"), ("Revenue by region", "L"),
    ("How the pipeline works", "L"), ("Getting started", "L"), ("Risks and mitigations", "L"),
    # messages: claims, findings, recommendations, actions
    ("① 紙の申請に時間がかかる", "M"), ("② 経理の確認作業が多い", "M"), ("③ スマートフォンで申請する", "M"),
    ("④ 会計システムと連携する", "M"), ("申請から支払いまでを 3 日に短縮できる", "M"), ("初期費用は 1 年半で回収できる", "M"),
    ("帳票の差異は 12 件まで減った", "M"), ("本番移行は予定どおり 3 月 20 日に行う", "M"),
    ("端数処理の方針を 12 月 10 日までに決めてほしい", "M"), ("満足度は 7.2 から 7.8 に上がった", "M"),
    ("パスワードの使い回しが最大の原因", "M"), ("秘密鍵は手元から出さない", "M"),
    ("O(n²) の 3 つは要素数が増えると急に遅くなる", "M"), ("バブルソート — 隣どうしを比べて交換", "M"),
    ("選択ソート — 最小を選んで前へ", "M"), ("マージソート — 分けて混ぜ合わせる", "M"), ("① 秘密鍵を作る", "M"),
    ("② CSR（証明書署名要求）を作る", "M"), ("③ 署名して証明書にする", "M"), ("④ 証明書を確かめる", "M"),
    ("⑤ サーバーにつないで確かめる", "M"), ("履歴を見る・戻す", "M"), ("社外から接続する", "M"),
    ("経理の作業を 3 分の 1 に削減", "M"), ("紙の申請を 4 か月目に廃止", "M"), ("移行時間は目標内の 14 時間", "M"),
    ("テスト担当者が 12 月に 2 名不足", "M"), ("売上は前年比 12% 増", "M"), ("若年層の利用が伸びている", "M"),
    ("競合より 2 割安く提供できる", "M"), ("夜間の電気代を年 6 万円節約", "M"), ("停電しても冷蔵庫と照明は使える", "M"),
    ("怪しいリンクは開かずに転送する", "M"), ("無料 Wi-Fi では必ず VPN を使う", "M"), ("API の応答が遅いのは DB が原因", "M"),
    ("Satisfaction rose to 7.8 out of 10", "M"), ("Weekend support is the top complaint", "M"),
    ("Annual billing would win enterprise customers", "M"), ("Most failures come from flaky network downloads", "M"),
    ("CI catches broken builds within minutes", "M"), ("Onboarding takes under a day for most customers", "M"),
    ("We should add weekend chat coverage", "M"), ("Revenue grew 12% year on year", "M"),
    ("Read the first error, not the last", "M"), ("Never merge code that does not build", "M"),
    ("Costs fall by a third after the move", "M"), ("The pilot cut processing time in half", "M"),
]


# -- titles run once, then used to fix ---------------------------------------------------------------

HELD = [
    ("利益率は過去最高の 18%", "M"), ("コスト構造", "L"), ("在庫が 3 割過剰", "M"), ("離職率は 2 年で半減", "M"),
    ("データで見る離職率", "L"), ("なぜ失敗したのか", "L"), ("成功の鍵は現場の巻き込み", "M"), ("次の一手", "L"),
    ("3 つの理由", "L"), ("料金体系を見直すべき 3 つの理由", "L"), ("問い合わせの 6 割は操作方法", "M"),
    ("新人の定着には最初の 1 か月が重要", "M"), ("採用の現状と課題", "L"), ("現場の声を集める", "M"),
    ("アンケートの設計", "L"), ("回答率を上げる工夫", "L"), ("回答率は 4 割を超えた", "M"),
    ("ログイン画面の改善案", "L"), ("ボタンを 1 つにまとめる", "M"), ("処理時間の内訳", "L"),
    ("待ち時間の大半はネットワーク", "M"), ("キャッシュで応答を 10 倍速くする", "M"), ("障害の時系列", "L"),
    ("原因は設定ファイルの誤り", "M"), ("再発防止策", "L"), ("変更はレビュー必須にする", "M"),
    ("本日のゴール", "L"), ("用語の整理", "L"), ("参加者の役割分担", "L"), ("全員が同じ数字を見る", "M"),
    ("売上目標と実績", "L"), ("下期は新規開拓に集中する", "M"), ("営業プロセスの全体像", "L"),
    ("失注理由の分析", "L"), ("失注の半分は価格以外", "M"), ("社内アンケートの概要", "L"),
    ("The case for automation", "L"), ("Automation pays for itself in nine months", "M"),
    ("Three reasons to switch", "L"), ("Lessons learned", "L"), ("Our customers want faster support", "M"),
    ("Churn is concentrated in month two", "M"), ("Phase 2: Rollout", "L"), ("Rollout starts in March", "M"),
    ("Security first", "L"), ("Where the time goes", "L"), ("Most time is spent waiting on the database", "M"),
    ("Team structure", "L"), ("Hiring plan for 2027", "L"), ("We need two more engineers", "M"),
    ("Key metrics", "L"), ("Conversion doubled after the redesign", "M"), ("Open questions", "L"),
    ("Support tickets by category", "L"), ("Billing questions drive half of all tickets", "M"),
    ("Architecture overview", "L"), ("The API layer scales horizontally", "M"), ("Migration timeline", "L"),
    ("Data is copied twice before the switch", "M"), ("Budget request", "L"),
]


# -- a second such set -------------------------------------------------------------------------------

HELD2 = [
    ("会員数の推移", "L"), ("会員数は 3 年で 2 倍", "M"), ("解約の主な理由", "L"), ("解約理由の 1 位は価格", "M"),
    ("店舗ごとの売上", "L"), ("駅前の 2 店舗が全体の半分を稼ぐ", "M"), ("改善の方向性", "L"),
    ("まず受付の待ち時間を減らす", "M"), ("待ち時間の測り方", "L"), ("平均待ち時間は 18 分", "M"),
    ("新しい予約システム", "L"), ("予約システムで電話対応がなくなる", "M"), ("導入スケジュール", "L"),
    ("4 月から 2 店舗で試す", "M"), ("想定されるリスク", "L"), ("最大のリスクは高齢の利用者の操作", "M"),
    ("お客様アンケートより", "L"), ("8 割が予約制を歓迎", "M"), ("ご判断いただきたいこと", "L"),
    ("試行の予算 300 万円を承認してほしい", "M"),
    ("Agenda for today", "L"), ("Where we are", "L"), ("We are two weeks behind plan", "M"),
    ("Root cause", "L"), ("The vendor changed the API without notice", "M"), ("Recovery plan", "L"),
    ("Two extra sprints close the gap", "M"), ("Impact on customers", "L"), ("No customer data was lost", "M"),
    ("What we learned", "L"), ("Contracts must require change notices", "M"), ("Team update", "L"),
    ("Sales by channel", "L"), ("Online now outsells retail", "M"), ("Forecast for next year", "L"),
    ("Growth slows to 5% next year", "M"), ("Customer segments", "L"), ("Small firms churn the most", "M"),
    ("Product roadmap", "L"), ("Mobile ships before desktop", "M"),
]


# -- English titles run once, then used to fix -------------------------------------------------------

HELD3 = [
    ("Quarterly highlights", "L"), ("Revenue beat the forecast by 4%", "M"), ("Costs by department", "L"),
    ("Marketing spend fell for the third quarter", "M"), ("Headcount plan", "L"), ("We will hire six people in Q1", "M"),
    ("Customer journey", "L"), ("Most users drop off at the payment step", "M"), ("Checkout redesign", "L"),
    ("The new checkout lifts conversion by 9%", "M"), ("Open issues", "L"), ("Two bugs still block the release", "M"),
    ("Release checklist", "L"), ("Release moves to 14 May", "M"), ("Competitive landscape", "L"),
    ("Rivals compete on price, we compete on service", "M"), ("Pricing tiers", "L"), ("The middle tier sells best", "M"),
    ("Survey method", "L"), ("Response rate", "L"), ("Younger customers answer on mobile", "M"),
    ("Support costs", "L"), ("Self-service halves support costs", "M"), ("Risk register", "L"),
    ("Supplier delays remain the biggest risk", "M"), ("Training needs", "L"), ("Managers lack coaching skills", "M"),
    ("Office move", "L"), ("The move saves 120k a year", "M"), ("Summary of findings", "L"),
]


# -- titles written last (first run 92%, then used to fix what it showed) -------------------------

FINAL = [
    ("物流費の内訳", "L"), ("物流費の 4 割は再配達", "M"), ("再配達を減らす 3 つの施策", "L"),
    ("置き配で再配達を半分にする", "M"), ("宅配ボックスの設置状況", "L"), ("設置率は都市部で 6 割", "M"),
    ("配送ルートの見直し", "L"), ("ルートを見直せば走行距離が 15% 減る", "M"), ("ドライバーの声", "L"),
    ("時間指定が負担になっている", "M"), ("費用対効果", "L"), ("初年度から黒字になる", "M"),
    ("今後の検討課題", "L"), ("天候による遅延への備えが要る", "M"), ("社内の合意形成", "L"),
    ("まずは 1 地域で試行したい", "M"), ("試行の評価方法", "L"), ("再配達率を毎週測る", "M"),
    ("体制図", "L"), ("責任者は物流部長", "M"),
    ("Executive summary", "L"), ("Delivery costs rose 11% this year", "M"), ("Cost drivers", "L"),
    ("Failed deliveries account for most of the increase", "M"), ("Options we considered", "L"),
    ("Parcel lockers cut failed deliveries in half", "M"), ("Locker rollout plan", "L"),
    ("Lockers go live in three cities first", "M"), ("Expected savings", "L"), ("Savings cover the cost within a year", "M"),
    ("Driver feedback", "L"), ("Drivers welcome fewer time slots", "M"), ("Open risks", "L"),
    ("Bad weather still disrupts the schedule", "M"), ("Decision needed", "L"), ("Approve the pilot budget today", "M"),
    ("Appendix: data sources", "L"), ("Methodology", "L"), ("Our data covers 2.3 million parcels", "M"),
    ("Thank you", "L"),
]


# -- a well-told proposal and its broken versions ----------------------------------------------------

GOOD = [
    ("title", "再配達を半分にする提案", "置き配と宅配ボックスで物流費を年 4,000 万円減らす"),
    ("結論: 置き配で再配達を半分にし、年 4,000 万円を減らす",
     "物流費の 4 割は再配達にかかっている\n置き配と宅配ボックスで再配達を半分にできる\n"
     "1 地域での試行（3 か月・300 万円）の承認をお願いしたい"),
    ("section", "なぜ今、再配達を減らすのか", ""),
    ("物流費の 4 割は再配達にかかっている", "年間の物流費 10 億円のうち 4 億円が再配達の分\n再配達率は 18% で、3 年前の 1.5 倍\n"
                                         "燃料費の上昇で、1 件あたりの費用も上がっている"),
    ("再配達の多くは不在が原因", "再配達の 7 割は受取人の不在\n時間指定をしても、その時間に家にいない人が多い\n"
                               "ドライバーは同じ家を 1 日に何度も回っている"),
    ("section", "置き配と宅配ボックスで解決する", ""),
    ("置き配で不在でも 1 回で届ける", "玄関前など指定の場所に置いて配達を終える\n盗難には補償をつけ、写真で配達を記録する\n"
                                    "他社の試行では再配達が 4 割減った"),
    ("宅配ボックスを集合住宅に置く", "オートロックの集合住宅に宅配ボックスを設置する\n管理会社と組み、設置費用は当社が持つ\n"
                                   "ボックスのある建物では再配達がほぼなくなる"),
    ("section", "効果と費用", ""),
    ("再配達が半分になり、年 4,000 万円減る", "再配達率を 18% から 9% に下げる\n削減額は年 4,000 万円（人件費と燃料費）\n"
                                          "ドライバーの残業も月 20 時間減る"),
    ("初期費用は 1 年で回収できる", "宅配ボックスの設置: 2,500 万円\n置き配のシステム改修: 800 万円\n合計 3,300 万円は 1 年以内に回収できる"),
    ("section", "進め方", ""),
    ("まず 1 地域で 3 か月試す", "4 月から 6 月に、東地区で試行する\n再配達率と盗難の件数を毎週測る\n結果を見て、全地域に広げるか判断する"),
    ("ご判断いただきたいこと", "東地区での試行（3 か月・300 万円）を承認してください\n管理会社との交渉を始めることを了承してください"),
]

# each variant: (name, slides, signals that must fire, signals that must not)
def variants():
    v = []
    topic = [GOOD[0], GOOD[1]] + [
        s if s[0] in ("title", "section") else (t, s[1]) for s, t in zip(GOOD[2:], [
            None, "物流費の現状", "再配達の原因", None, "置き配について", "宅配ボックス", None, "効果", "費用", None,
            "スケジュール", "ご判断いただきたいこと"])]
    topic = [s if s[0] != None else s for s in topic]
    v.append(("topic titles", topic, ["topic_titles"], []))
    late = [GOOD[0]] + GOOD[2:-1] + [("まとめ", "物流費の 4 割は再配達にかかっている\n置き配と宅配ボックスで再配達を半分にできる\n"
                                             "初期費用は 1 年で回収できる"), GOOD[-1]]
    v.append(("conclusion only at the end", late, ["conclusion_late"], ["summary_unsupported"]))
    v.append(("no ask", GOOD[:-1], ["no_ask"], []))
    sol_first = [GOOD[0], GOOD[1], GOOD[5], GOOD[6], GOOD[7], GOOD[2], GOOD[3], GOOD[4]] + GOOD[8:]
    v.append(("solution before problem", sol_first, ["solution_first"], []))
    unsup = GOOD[:-1] + [("まとめ", "物流費の 4 割は再配達にかかっている\n置き配で再配達を半分にできる\n"
                                   "AI による需要予測で倉庫の在庫も 2 割減らせる"), GOOD[-1]]
    v.append(("summary says something new", unsup, ["summary_unsupported"], []))
    dense = list(GOOD)
    dense[6] = (GOOD[6][0], GOOD[6][1] + "\n置き場所は宅配ボックス、玄関前、ガスメーターボックス、物置、車庫から選べる\n"
                "配達の前日にメールで置き場所を確認する\n置いた後に写真をメールで送る\n雨の日は袋に入れて置く\n"
                "高額品と冷蔵品は対象外にする\n補償の上限は 1 件 3 万円\n盗難が起きたら警察に届けを出す\n"
                "置き配を選んだ人には次回の送料を 50 円引きにする\n申し込みはアプリと電話で受け付ける")
    v.append(("one slide carries a lot", dense, ["dense"], []))
    bal = GOOD[:9] + [GOOD[9], GOOD[10]] + [GOOD[11]] + [GOOD[12]] + [
        ("section", "参考資料", ""), ("他社の事例 1", "A 社: 置き配で再配達 4 割減"), ("他社の事例 2", "B 社: 宅配ボックスで再配達 6 割減"),
        ("他社の事例 3", "C 社: 時間指定の見直しで再配達 2 割減"), ("他社の事例 4", "D 社: 受取場所の拡大で再配達 3 割減"),
        ("他社の事例 5", "E 社: アプリの通知で再配達 1 割減"), ("他社の事例 6", "F 社: コンビニ受取で再配達 2 割減"),
        ("他社の事例 7", "G 社: 駅のロッカーで再配達 3 割減"), ("他社の事例 8", "H 社: 夜間配達で再配達 1 割減")] + [GOOD[13]]
    v.append(("parts out of balance", bal, ["balance"], []))
    return v


# -- decks written after the checks were settled -----------------------------------------------------

TICKETS = [   # an English proposal with the classic faults
    ("title", "Support tooling", "Proposal for the leadership meeting"),
    ("The new ticketing tool", "Every email becomes a ticket with an owner and a due time\n"
                               "Customers can see the status of their request\nReports show response times by team"),
    ("Features", "Shared inbox with assignment rules\nKnowledge base linked to tickets\nSatisfaction survey after each ticket"),
    ("Current situation", "Requests arrive in four shared mailboxes\nNobody knows who owns a request\n"
                          "Customers chase us twice on average before we reply"),
    ("Costs", "Licences: 40 seats at 49 dollars a month\nSetup and training: 6,000 dollars once"),
    ("Timeline", "January: set up and import\nFebruary: train the team\nMarch: switch off the shared mailboxes"),
    ("Summary", "A ticketing tool gives every request an owner\nCustomers see the status without chasing\n"
                "It costs about 30,000 dollars in the first year"),
]
TICKETS_EXPECT = ({"topic_titles", "solution_first", "conclusion_late", "no_ask"}, set())

EIGYO = [     # a Japanese report that answers first but stops before what happens next
    ("title", "第 3 四半期 営業報告", "2026 年 10 月"),
    ("サマリ", "売上は計画比 104% で着地した\n新規顧客は 32 社で過去最多\n大口 2 社の失注で、下期の見通しは厳しい"),
    ("売上は計画を 4% 上回った", "計画 12.0 億円に対し、実績 12.5 億円\n既存顧客の追加発注が伸びた\n利益率は前年並みの 21%"),
    ("新規顧客は過去最多の 32 社", "展示会からの商談が 14 社につながった\nWeb からの問い合わせは前年の 2 倍"),
    ("大口 2 社を失注した", "A 社と B 社が他社に切り替えた\n理由はどちらも価格\n年間 1.8 億円の売上がなくなる"),
    ("下期の売上は計画を 1 割下回る見込み", "失注分を新規で補うには 1 年かかる\n今のままでは下期は計画比 90%"),
]
EIGYO_EXPECT = ({"no_next"}, {"topic_titles", "conclusion_late"})

PIVOT = [     # a Japanese how-to that never wraps up, with one wall of text
    ("title", "Excel ピボットテーブル入門", "集計表を 1 分で作る"),
    ("ピボットテーブルでできること", "大きな表を、項目ごとの合計や件数にまとめる\n並べ替えや絞り込みをマウスだけで変えられる"),
    ("① 元の表を整える", "1 行目に見出しを入れ、空の行や列をなくす\n結合したセルは解除しておく\n"
                       "日付は日付の形式、金額は数値の形式にそろえる"),
    ("② ピボットテーブルを挿入する", "表の中のセルを選び、挿入タブからピボットテーブルを選ぶ\n新しいシートに置くを選んで OK を押す"),
    ("③ 項目を配置する", "フィールドの一覧から、行に置く項目、列に置く項目、値に置く項目をそれぞれドラッグする。"
                       "たとえば支店ごと・月ごとの売上を見たいなら、行に支店、列に月、値に売上を置く。"
                       "値の集計方法は初めは合計になっているが、件数や平均に変えたいときは値の欄の項目をクリックして"
                       "値フィールドの設定を開き、集計の方法を選び直す。月が日付のまま並んで見づらいときは、"
                       "日付の列を右クリックしてグループ化を選び、月や四半期でまとめると表がすっきりする。"
                       "元の表にデータを足したときは、ピボットテーブルの上で右クリックして更新を選ばないと"
                       "結果に反映されないので注意する。"),
    ("④ 見やすく整える", "数値の表示形式を桁区切りにする\nデザインタブから表のスタイルを選ぶ"),
]
PIVOT_EXPECT = ({"no_summary", "dense"}, {"conclusion_late", "no_ask"})

QBR = [       # a well-told English report
    ("title", "Platform reliability, Q3", "Review for the engineering leads"),
    ("Q3 in one slide: uptime is back above target", "Uptime reached 99.95%, above the 99.9% target\n"
                                                     "Incidents fell from 9 to 4\nDatabase failover is the last big risk"),
    ("Uptime recovered after the July outage", "July: 99.71% because of the storage outage\nAugust and September: 99.99%\n"
                                               "The quarter ends at 99.95%"),
    ("Incidents more than halved", "4 incidents against 9 in Q2\nNo incident lasted longer than 40 minutes\n"
                                   "Alert noise dropped by a third after the clean-up"),
    ("Database failover is still manual", "A failover takes 25 minutes and two engineers\nIt has not been tested since March"),
    ("Next steps: automate failover by December", "Automate the failover runbook in October\nTest it monthly from November\n"
                                                  "We need one more SRE to cover on-call"),
]
QBR_EXPECT = (set(), {"topic_titles", "conclusion_late", "no_next", "no_ask", "dense", "summary_unsupported"})

HELD_DECKS = {"tickets": (TICKETS, TICKETS_EXPECT, "proposal"), "eigyo": (EIGYO, EIGYO_EXPECT, "report"),
              "pivot": (PIVOT, PIVOT_EXPECT, "explainer"), "qbr": (QBR, QBR_EXPECT, "report")}


# -- decks written after the fixes those showed ------------------------------------------------------

BENKYO = [   # a Japanese proposal that argues well but saves the point for the end and asks nothing
    ("title", "社内勉強会の制度化について", "開発部 有志"),
    ("新人が独り立ちするまで 1 年かかっている", "配属から一人で設計を任せられるまで平均 13 か月\n"
                                            "先輩に聞く時間が取れず、同じ質問が何度も出る\n他社は半年で独り立ちさせている"),
    ("原因は知識が人に閉じていること", "設計の判断理由がどこにも書かれていない\n詳しい人が異動すると知識ごとなくなる"),
    ("週 1 回、30 分の勉強会を業務として開く", "毎週木曜の夕方に、持ち回りで 1 人が話す\n資料と録画を社内に残す\n"
                                              "参加は任意だが、業務時間として扱う"),
    ("半年で独り立ちを 4 か月早める", "他部署で同じ取り組みをしたところ、立ち上がりが 4 か月早まった\n"
                                    "質問対応に使う時間が週 3 時間減った"),
    ("費用は会議室と時間だけ", "外部の講師は呼ばない\n1 回 30 分 × 10 人で、月 20 時間ほどの工数"),
    ("まとめ", "新人の独り立ちに 1 年かかっている\n週 1 回の勉強会で知識を共有する\n独り立ちが 4 か月早まる"),
]
BENKYO_EXPECT = ({"conclusion_late", "no_ask"}, {"topic_titles", "solution_first"})

DEPLOY = [   # an English explainer with topic titles but a clear why and a recap
    ("title", "How our deploys work", "For new engineers"),
    ("Why this matters to you", "You will deploy in your first week\nKnowing the steps saves you a failed release"),
    ("The pipeline", "Every merge to main builds a container image\nThe image goes to staging first"),
    ("Staging", "Staging mirrors production with masked data\nSmoke tests run automatically after each deploy"),
    ("Production release", "A release manager approves the promotion\nTraffic moves to the new version in 10% steps"),
    ("Rollback", "One command returns to the previous image\nRollbacks take under two minutes"),
    ("Recap", "Merges deploy to staging automatically\nProduction needs an approval and rolls out gradually\n"
              "Rollback is one command"),
]
DEPLOY_EXPECT = ({"topic_titles"}, {"no_summary", "no_why", "conclusion_late"})

SHOGAI = [   # a Japanese incident report that answers first and ends on what happens next
    ("title", "11 月 12 日 システム障害のご報告", "情報システム部"),
    ("概要", "受注システムが 11 月 12 日 9 時から 2 時間止まった\n原因はデータベースの容量不足\n"
             "容量の監視を入れ、再発を防ぐ"),
    ("受注システムが 2 時間止まった", "9:02 に受注画面が開かなくなった\n11:05 に復旧し、受注を再開した\n"
                                    "この間の受注 214 件は電話で受け付けた"),
    ("原因はデータベースの容量不足", "ログの表が想定の 3 倍に増えていた\n容量の残りを誰も見ていなかった"),
    ("お客様への影響は軽微", "受注の取りこぼしはなかった\n出荷の遅れは 12 件、いずれも翌日に出荷した"),
    ("容量の監視を入れて再発を防ぐ", "残りが 2 割を切ったら通知する\n古いログを毎月消す仕組みを入れる\n"
                                   "11 月中に設定を終える"),
]
SHOGAI_EXPECT = (set(), {"conclusion_late", "no_next", "topic_titles", "summary_unsupported"})

HELD_DECKS2 = {"benkyo": (BENKYO, BENKYO_EXPECT, "proposal"), "deploy": (DEPLOY, DEPLOY_EXPECT, "explainer"),
               "shogai": (SHOGAI, SHOGAI_EXPECT, "report")}


EXPECT_TYPE = {"git": "explainer", "keihi": "proposal", "migration": "report", "ci": "explainer",
               "battery": "proposal", "http": "explainer", "sec": "explainer", "survey": "report"}
# decks of story_bench.py that are tidy but not well told: what a reviewer would raise, and what not.
# keihi is the case found by using the method: its problem slide shares numbers with the effect
# slide and was once taken for an answer up front.
EXPECT_SIGNALS = {
    "keihi": ({"conclusion_late", "no_ask", "topic_titles"}, {"solution_first"}),
    "migration": ({"topic_titles"}, {"conclusion_late", "no_next"}),
    "survey": ({"conclusion_late", "topic_titles"}, {"no_next"}),
    "git": (set(), {"conclusion_late", "no_ask", "no_summary"}),
}


def reviewed_keihi(keihi):
    """keihi after the review in references/story-review.md: the answer up front under a title with
    no summary word in it, titles that say the point, and the ask after the summary. Neither
    checker may complain about what the review added."""
    out = []
    retitle = {"見込まれる効果": "精算は 3 日に、経理の作業は 3 分の 1 になる", "費用": "費用は 1 年半で回収できる",
               "導入の進め方": "営業部で 1 か月試してから全社に広げる"}
    for s in keihi:
        out.append((retitle.get(s[0], s[0]), s[1]) if s[0] in retitle else s)
        if s[0] == "本日の内容":
            out.append(("精算を 12 日から 3 日に、経理の作業を 3 分の 1 にする",
                        "紙と押印をやめ、スマートフォンでの申請と会計システムとの連携に切り替える\n"
                        "初期費用 80 万円、月額 10 万円は、削減できる作業時間から 1 年半で回収できる\n"
                        "まず営業部で 1 か月試行することをご承認いただきたい"))
    out.append(("ご判断いただきたいこと", "営業部での 1 か月の試行（設定費用 80 万円）をご承認ください\n"
                                         "試行の結果を 2 か月後の経営会議でご報告します"))
    return out


def build(template, slides, path):
    from deck import Deck
    with contextlib.redirect_stdout(io.StringIO()):
        d = Deck(template, clear=True)
        plan = []
        for s in slides:
            if s[0] == "title":
                d.add_slide(title=s[1], subtitle=s[2])
            elif s[0] == "section":
                plan.append((s[1], d.add_slide(title=s[1], subtitle=s[2] or None, layout="section")))
            else:
                d.add_slide(title=s[0], body=s[1])
        if plan:
            if plan[0][1] != 1:
                plan.insert(0, ("はじめに", 1))
            d.sections(plan)
        d.save(path, backup=False)
    return path


def main() -> int:
    import pptx_review as pr
    from pptx import Presentation
    from story_bench import DECKS as STORY_DECKS
    verbose = "--verbose" in sys.argv
    lines, ok = [], True
    every = TITLES + HELD + HELD2 + HELD3 + FINAL
    wrong = [(t, w) for t, w in every if ("M" if pr.title_kind(t) == "point" else "L") != w]
    share = 1 - len(wrong) / len(every)
    print(f"titles: {len(every) - len(wrong)}/{len(every)} = {share:.0%}")
    lines += [f"    title wrong (want {w}): {t}" for t, w in wrong]
    ok &= share >= MIN_TITLES
    with tempfile.TemporaryDirectory() as td:
        out = Path(td)
        template = out / "template.pptx"
        Presentation().save(template)
        cases = [("good proposal", GOOD, set(), {"topic_titles", "conclusion_late", "no_ask", "solution_first",
                                                   "summary_unsupported", "dense", "balance"}, "proposal")]
        cases += [(name, slides, set(must), set(must_not), "proposal") for name, slides, must, must_not in variants()]
        for group in (HELD_DECKS, HELD_DECKS2):
            cases += [(name, slides, must, must_not, kind) for name, (slides, (must, must_not), kind) in group.items()]
        right = 0
        for k, (name, slides, must, must_not, kind) in enumerate(cases):
            rep = pr.review(Presentation(build(template, slides, out / f"deck{k}.pptx")))
            fired = {s["name"] for s in rep["signals"]}
            if name == "good proposal":
                fired = {s["name"] for s in rep["signals"] if s["level"] != "low"}
            good = must <= fired and not (fired & must_not) and rep["type"] == kind
            right += good
            lines.append(f"    {'ok  ' if good else 'FAIL'} {name}: type {rep['type']}, fired {sorted(fired)}")
        print(f"decks: {right}/{len(cases)}")
        ok &= right == len(cases)
        typed = signalled = 0
        for name, slides in STORY_DECKS.items():
            rep = pr.review(Presentation(build(template, slides, out / f"type_{name}.pptx")))
            typed += rep["type"] == EXPECT_TYPE[name]
            lines.append(f"    type {name}: {rep['type']} (want {EXPECT_TYPE[name]})")
            if name in EXPECT_SIGNALS:
                must, must_not = EXPECT_SIGNALS[name]
                fired = {s["name"] for s in rep["signals"]}
                good = must <= fired and not (fired & must_not)
                signalled += good
                lines.append(f"    {'ok  ' if good else 'FAIL'} signals {name}: {sorted(fired)}")
        print(f"deck type: {typed}/{len(STORY_DECKS)}; signals on the clean decks: {signalled}/{len(EXPECT_SIGNALS)}")
        ok &= typed == len(STORY_DECKS) and signalled == len(EXPECT_SIGNALS)
        import pptx_story
        path = build(template, reviewed_keihi(STORY_DECKS["keihi"]), out / "keihi_reviewed.pptx")
        rep = pr.review(Presentation(path))
        loud = [s["name"] for s in rep["signals"] if s["level"] != "low"]
        likely = [f["message"] for f in pptx_story.story(Presentation(path))["findings"] if f["sure"] == "likely"]
        print(f"after the review: review signals {loud or 'none'}, story findings marked likely {len(likely)}")
        lines += [f"    likely: {m}" for m in likely]
        ok &= not loud and not likely
    if verbose or not ok:
        print("\n".join(lines))
    print("PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
