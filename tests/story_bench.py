#!/usr/bin/env python3
"""How well pptx_story finds what an edit breaks, measured on decks written for it.

Usage:
    story_bench.py              build the decks, run the edits, print the score; exit 1 below the bar
    story_bench.py --verbose    every scenario with what was found and missed

Eight clean decks (Japanese and English: a training, a proposal, a status report, an onboarding,
a product pitch, a technical talk, a security course, a survey report) and 27 edits as an agent
makes them: a topic added again in other words, a slide left after the summary, a step numbered
like the next one, a part renamed on one side, a term moved behind its first use. Each edit lists
what a careful reviewer would want flagged. The TUNED edits were used to set the thresholds; the
HELD_OUT ones were written afterwards and scored 8 of 8 on their first run. A later change
missed one of them and was fixed by looking at it, so they are no longer quite unseen.

Score: recall (the expected findings found), noise (findings in an edited deck that are neither
expected nor already in its clean deck) and findings on the clean decks.
"""
import contextlib
import io
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "office-edit" / "scripts"))

MIN_RECALL = 0.9       # of the expected findings, tuned and held-out together
MAX_NOISE = 3          # findings in the edited decks that nobody asked for
MAX_CLEAN = 3          # findings on the clean decks (each a "check" a reader dismisses)

# -- the decks -------------------------------------------------------------------------------------

GIT = [
    ("title", "Git の基本", "チームで変更を安全に積み重ねる"),
    ("目次", "Git とは\n基本の操作\nブランチで並行して作業する\nチームでの使い方\nまとめ"),
    ("section", "Git とは", "変更の履歴を残す道具"),
    ("Git で何ができるか", "ファイルの変更を、いつ・誰が・なぜ行ったかと一緒に記録する\n"
                          "前の状態にいつでも戻せる\n複数人の変更を 1 つにまとめられる"),
    ("リポジトリとコミット", "リポジトリ: 変更の履歴をまとめて保存する場所\n"
                          "コミット: ある時点の変更を、説明を付けて記録したもの\n"
                          "コミットを積み重ねたものが履歴になる"),
    ("section", "基本の操作", "add → commit → push"),
    ("変更を記録する流れ", "git add で記録する変更を選ぶ\ngit commit で説明を付けて記録する\n"
                         "git push でサーバーのリポジトリに送る"),
    ("履歴を見る・戻す", "git log で履歴を一覧する\ngit diff で変更の中身を見る\n"
                       "git revert で特定のコミットを打ち消す"),
    ("section", "ブランチで並行して作業する", "本流を壊さずに試す"),
    ("ブランチとは", "ブランチ: 履歴の流れを枝分かれさせたもの\n"
                   "機能ごとにブランチを作り、本流（main）とは別に作業する\n終わったら本流にマージする"),
    ("マージと競合", "マージ: 別のブランチの変更を取り込むこと\n同じ行を両方で変えていると競合になる\n"
                   "競合は、どちらを残すかを人が決めて解消する"),
    ("section", "チームでの使い方", "レビューを通してから本流へ"),
    ("プルリクエストでレビューする", "PR（プルリクエスト）: ブランチの変更を本流に入れてよいか確認を頼む仕組み\n"
                                "レビューで指摘を受けて直し、承認されたらマージする\n"
                                "CI で自動テストが通ることも条件にする"),
    ("コミットメッセージの書き方", "1 行目に何を変えたかを短く書く\n本文になぜ変えたかを書く\n"
                               "1 つのコミットには 1 つの変更だけを入れる"),
    ("まとめ", "コミットで変更を説明付きで記録する\nブランチで本流を壊さずに作業する\n"
             "PR でレビューを通してから本流に入れる"),
]

KEIHI = [
    ("title", "経費精算の電子化のご提案", "紙と押印をなくし、精算を 3 日で終える"),
    ("本日の内容", "現状の課題\n導入するしくみ\n効果と費用\n進め方"),
    ("section", "現状の課題", ""),
    ("① 紙の申請に時間がかかる", "領収書を台紙に貼り、上長の押印をもらって経理に回す\n"
                              "申請から支払いまで平均 12 日かかっている\n出張が多い部署ほど申請が月末に集中する"),
    ("② 経理の確認作業が多い", "金額と領収書の突き合わせを手作業で行っている\n経理 3 名で月 60 時間をかけている\n"
                             "差し戻しの半分は記入漏れによるもの"),
    ("section", "導入するしくみ", ""),
    ("③ スマートフォンで申請する", "領収書を撮影すると金額と日付を読み取る\n"
                                "交通費は乗換案内の経路から自動で計算する\n承認は通知からその場でできる"),
    ("④ 会計システムと連携する", "承認済みの申請を仕訳として自動で取り込む\n支払いデータを銀行に送るファイルを作る\n"
                               "電子帳簿保存法の要件を満たす形で保存する"),
    ("section", "効果と費用", ""),
    ("見込まれる効果", "申請から支払いまでを 12 日から 3 日に短縮\n経理の確認作業を月 60 時間から 20 時間に削減\n"
                     "差し戻しを半分以下にする"),
    ("費用", "初期費用: 80 万円（設定と社内説明会）\n月額: 1 人あたり 500 円、200 人で 10 万円\n"
           "削減できる作業時間から、1 年半で回収できる見込み"),
    ("section", "進め方", ""),
    ("導入の進め方", "1 か月目: 営業部で試行し、手順書を整える\n2〜3 か月目: 全部署に広げる\n"
                  "4 か月目: 紙の申請を廃止する"),
    ("まとめ", "紙と押印をなくし、精算を 3 日で終える\n経理の作業を 3 分の 1 にする\n費用は 1 年半で回収できる"),
]

MIGRATION = [
    ("title", "基幹システム移行 進捗報告", "2026 年 11 月度"),
    ("今月の要点", "データ移行のリハーサル 2 回目が完了した\n帳票の差異が 12 件残っている\n本番移行日は予定どおり 3 月 20 日"),
    ("section", "進捗", ""),
    ("工程ごとの進み具合", "要件定義: 完了\n開発: 95%（帳票 4 本が残り）\n結合テスト: 70%\nデータ移行リハーサル: 2 回目まで完了"),
    ("データ移行リハーサルの結果", "移行にかかった時間: 14 時間（目標 16 時間以内）\n件数の差異: 0 件\n"
                              "金額の差異: 3 件（端数の丸め方の違い）"),
    ("帳票の確認状況", "全 86 帳票のうち 74 帳票で新旧の出力が一致\n差異の残る 12 帳票のうち 8 帳票は仕様の確認待ち\n"
                    "残り 4 帳票は 12 月第 2 週までに修正する"),
    ("section", "課題とリスク", ""),
    ("課題", "金額の端数処理を旧システムに合わせるか決める必要がある\n"
           "利用部門のテスト担当者が 12 月に不足する"),
    ("リスクと対策", "本番移行の時間が延びるリスク: 3 回目のリハーサルで時間を測り直す\n"
                  "利用者の操作の慣れ: 1 月に部署ごとの操作説明会を開く"),
    ("section", "今後の予定", ""),
    ("今後の予定", "12 月: 結合テストの完了、帳票の修正\n1 月: 総合テスト、操作説明会\n"
                "2 月: 3 回目のリハーサル\n3 月 20 日: 本番移行"),
    ("お願いしたいこと", "端数処理の方針を 12 月 10 日までに決定してください\n12 月のテスト担当者を 2 名追加してください"),
]

CI = [
    ("title", "Onboarding: our CI pipeline", "From a push to a deployed build"),
    ("Agenda", "What the pipeline does\nThe five steps\nWhen a build fails\nSummary"),
    ("section", "What the pipeline does", ""),
    ("Why we use CI", "CI (continuous integration): every push is built and tested on a shared server\n"
                      "Problems show up minutes after the change, not days later\n"
                      "Nobody merges code that does not build"),
    ("What triggers a run", "A push to any branch runs build and test\nA pull request also runs the integration tests\n"
                            "A merge to main runs everything and deploys to staging"),
    ("section", "The five steps", ""),
    ("Step 1: Checkout and cache", "The runner checks out the commit\nDependencies come from the cache when the lock file is unchanged"),
    ("Step 2: Build", "Compile the services and the web client\nA warning in the compiler fails the build"),
    ("Step 3: Unit tests", "Run the unit tests in parallel on four runners\nCoverage below 80% fails the step"),
    ("Step 4: Integration tests", "Start the database and the message queue in containers\n"
                                  "Run the API tests against them"),
    ("Step 5: Deploy to staging", "Only on main\nCD (continuous delivery): the same artifact is promoted from staging to production\n"
                                  "A smoke test checks the health endpoints after the deploy"),
    ("section", "When a build fails", ""),
    ("Reading a failed run", "Open the failed step and read the first error, not the last\n"
                             "Re-run once if the failure is in a network download\nAsk in the build channel if it fails again"),
    ("Summary", "Every push is built and tested\nFive steps from checkout to staging\nRead the first error of a failed run"),
]

BATTERY = [
    ("title", "家庭用蓄電池 ソラタメ 7", "昼の電気を夜に使う"),
    ("こんな方に", "太陽光発電の売電価格が下がった\n停電に備えたい\n夜の電気代を抑えたい"),
    ("ソラタメ 7 の特長", "容量 7.0 kWh: 一般家庭の夜間の消費をまかなえる\n停電時は自動で切り替わり、冷蔵庫と照明を使える\n"
                       "屋外に置けて、置き場所を選ばない"),
    ("しくみ", "昼: 太陽光で作った電気のうち、使い切れない分をためる\n夜: ためた電気を家で使う\n"
             "停電時: 系統から切り離し、蓄電池から電気を送る"),
    ("停電のときの動き", "停電を検知すると 0.5 秒で自立運転に切り替わる\n使える電力は最大 2.0 kW\n"
                     "満充電から約 14 時間、冷蔵庫と照明と通信機器を使える"),
    ("電気代の試算", "4 人家族・太陽光 5 kW の場合\n売電していた昼の電気を夜に回すと、年間およそ 6 万円の節約\n"
                 "条件によって変わるため、ご家庭ごとに試算します"),
    ("価格と保証", "本体と工事費の合計: 148 万円（税込）\n自治体の補助金を使える場合がある\n保証: 15 年（容量 60% を保証）"),
    ("導入までの流れ", "1. ご自宅の電気の使い方をうかがう\n2. 試算と設置場所の確認\n3. 補助金の申請\n4. 工事（1 日）"),
    ("よくある質問", "Q: 太陽光がなくても使えますか → 夜間の安い電気をためて昼に使えます\n"
                   "Q: 寿命はどのくらいですか → 充放電 12,000 回が目安です"),
    ("まとめ", "昼の電気を夜に使い、電気代を抑える\n停電時も冷蔵庫と照明を使える\n15 年の保証で長く安心"),
    ("ご清聴ありがとうございました", "お問い合わせ: 0120-000-000"),
]

HTTP = [
    ("title", "HTTP のしくみ", "ブラウザがページを表示するまで"),
    ("今日の流れ", "URL からサーバーを見つける\nリクエストとレスポンス\n安全に通信する\nまとめ"),
    ("section", "URL からサーバーを見つける", ""),
    ("URL の部品", "https://example.com/news?id=3 を分けると\nスキーム: https\nホスト: example.com\n"
                "パス: /news、クエリ: id=3"),
    ("DNS で住所を調べる", "DNS（Domain Name System）: ホスト名から IP アドレスを調べる仕組み\n"
                        "ブラウザは結果をしばらく覚えておき、次から問い合わせを省く"),
    ("section", "リクエストとレスポンス", ""),
    ("リクエストの中身", "メソッド: GET はページを取る、POST はデータを送る\nヘッダー: ブラウザの種類や受け取れる形式\n"
                      "本文: POST で送るデータ"),
    ("レスポンスの中身", "ステータスコード: 結果を 3 桁の数字で表す\nヘッダー: 内容の形式やキャッシュの指示\n本文: HTML や画像"),
    ("主なステータスコード", "200: 成功\n301: 別の URL に移った\n404: 見つからない\n500: サーバーの中でエラー"),
    ("section", "安全に通信する", ""),
    ("HTTPS と TLS", "TLS（Transport Layer Security）: 通信を暗号化し、相手が本物か確かめる仕組み\n"
                     "HTTPS は HTTP を TLS の上で送るもの\nブラウザの鍵マークは TLS で接続していることを示す"),
    ("証明書で相手を確かめる", "サーバーは証明書を見せて、自分が example.com だと示す\n"
                            "ブラウザは信頼する認証局の署名があるかを確かめる"),
    ("まとめ", "DNS でホスト名から IP アドレスを調べる\nリクエストとレスポンスでページをやりとりする\n"
             "TLS で暗号化し、証明書で相手を確かめる"),
]

DECKS = {"git": GIT, "keihi": KEIHI, "migration": MIGRATION, "ci": CI, "battery": BATTERY, "http": HTTP}

# -- edits used to set the thresholds --------------------------------------------------------------

TUNED = []


def sc(deck, name, ops, expect, to=None):
    (TUNED if to is None else to).append({"deck": deck, "name": name, "ops": ops, "expect": expect})


# -- Git -------------------------------------------------------------------------------------------
sc("git", "branch explained again in the team part",
   [("insert", "まとめ", ("ブランチの使い方", "ブランチを使うと、本流とは別の流れで作業できる\n"
                                          "機能の開発ごとにブランチを分けると安全\n作業が終わったら main に取り込む（マージ）"))],
   [("duplicate", ["@new", "ブランチとは"]), ("order", ["@new"])])
sc("git", "setup slide appended after the summary",
   [("insert", "END", ("Git の初期設定", "git config --global user.name で名前を設定する\n"
                                       "git config --global user.email でメールアドレスを設定する\n設定は ~/.gitconfig に保存される"))],
   [("order", ["@new"])])
sc("git", "PR slide moved into the basics",
   [("move", "プルリクエストでレビューする", "section:ブランチで並行して作業する")],
   [("term", ["プルリクエストでレビューする", "マージと競合"]), ("term", ["プルリクエストでレビューする", "ブランチとは"]),
    ("order", ["プルリクエストでレビューする"])])
sc("git", "team part moved before branches",
   [("move", "section:チームでの使い方", "section:ブランチで並行して作業する"),
    ("move", "プルリクエストでレビューする", "section:ブランチで並行して作業する"),
    ("move", "コミットメッセージの書き方", "section:ブランチで並行して作業する")],
   [("agenda", ["目次"]), ("term", ["プルリクエストでレビューする", "マージと競合"]),
    ("term", ["プルリクエストでレビューする", "ブランチとは"])])

# -- 経費精算 --------------------------------------------------------------------------------------
sc("keihi", "new feature numbered like the next one",
   [("insert", "④ 会計システムと連携する", ("④ 承認ルートを柔軟に設定できる",
                                          "部署や金額に応じて承認者を自動で決める\n上長が不在のときは代理の承認者に回す"))],
   [("numbering", ["@new", "④ 会計システムと連携する"])])
sc("keihi", "effects restated in the plan part",
   [("insert", "まとめ", ("導入による効果", "精算にかかる日数を 12 日から 3 日に短縮できる\n"
                                         "経理の確認作業は月 60 時間から 20 時間に減る\n記入漏れによる差し戻しが半分以下になる"))],
   [("duplicate", ["@new", "見込まれる効果"]), ("order", ["@new"])])
sc("keihi", "cost slide moved after the summary",
   [("move", "費用", "END")],
   [("order", ["費用"])])

# -- 移行報告 --------------------------------------------------------------------------------------
sc("migration", "rounding issue repeated on its own slide",
   [("insert", "section:今後の予定", ("端数処理の扱い", "金額の端数の丸め方が新旧で違い、3 件の差異が出ている\n"
                                                  "旧システムに合わせるかどうかを決める必要がある\n12 月 10 日までに方針を決めてほしい"))],
   [("duplicate", ["@new", "課題"])])
sc("migration", "schedule moved to the front",
   [("move", "今後の予定", "section:進捗")],
   [("order", ["今後の予定"])])
sc("migration", "an appendix at the end (fine)",
   [("insert", "END", ("参考: 移行の体制", "PMO: 情報システム部 2 名\n開発: ベンダー 12 名\n利用部門: 各部 1 名"))],
   [])

# -- CI ----------------------------------------------------------------------------------------------
sc("ci", "a step added without renumbering",
   [("insert", "Step 3: Unit tests", ("Step 3: Lint", "Run the linter on the changed files\nA lint error fails the step"))],
   [("numbering", ["@new", "Step 3: Unit tests"])])
sc("ci", "CD mentioned before it is explained",
   [("edit", "What triggers a run", "A push to any branch runs build and test\nA pull request also runs the integration tests\n"
                                    "A merge to main runs CD to staging")],
   [("term", ["What triggers a run", "Step 5: Deploy to staging"])])
sc("ci", "failure advice written twice",
   [("insert", "Summary", ("Troubleshooting builds", "When a run fails, look at the first error in the failed step\n"
                                                    "Retry once if a download from the network failed\nPost in the build channel when it still fails"))],
   [("duplicate", ["@new", "Reading a failed run"])])
sc("ci", "failure part moved before the steps",
   [("move", "section:When a build fails", "section:The five steps"),
    ("move", "Reading a failed run", "section:The five steps")],
   [("agenda", ["Agenda"])])

# -- 蓄電池 ------------------------------------------------------------------------------------------
sc("battery", "case study after the closing slide",
   [("insert", "END", ("設置事例", "戸建て・屋外設置の例: 東京都 A 様邸\n集合住宅では設置できない場合がある"))],
   [("order", ["@new"])])
sc("battery", "outage feature explained twice",
   [("insert", "しくみ", ("停電時も安心", "停電すると自動で蓄電池からの給電に切り替わる\n"
                                       "冷蔵庫や照明、スマートフォンの充電に使える\n満充電なら半日以上もつ"))],
   [("duplicate", ["@new"])])     # its points are spread over 特長, しくみ and 停電のときの動き

# -- HTTP --------------------------------------------------------------------------------------------
sc("http", "DNS slide moved to the end, still used early",
   [("edit", "URL の部品", "https://example.com/news?id=3 を分けると\nスキーム: https\nホスト: example.com（DNS で IP アドレスに変換される）\n"
                          "パス: /news、クエリ: id=3"),
    ("move", "DNS で住所を調べる", "まとめ")],
   [("term", ["URL の部品", "DNS で住所を調べる"]), ("order", ["DNS で住所を調べる"])])
sc("http", "status codes listed again in the security part",
   [("insert", "まとめ", ("ステータスコード一覧", "200: 成功\n301: 別の URL に移った\n403: アクセスが禁止されている\n"
                                               "404: 見つからない\n500: サーバーの中でエラー"))],
   [("duplicate", ["@new", "主なステータスコード"]), ("order", ["@new"])])
sc("http", "section renamed, agenda not",
   [("retitle", "section:安全に通信する", "暗号化された通信")],
   [("agenda", ["今日の流れ"])])

# -- held-out decks and edits ---------------------------------------------------------------------

SEC = [
    ("title", "情報セキュリティ研修", "新しく入社した方へ"),
    ("目次", "なぜセキュリティが大事か\nパスワードと認証\nメールの危険\n社外での作業\nまとめ"),
    ("section", "なぜセキュリティが大事か", ""),
    ("情報漏えいが起きると", "取引先の信用を失い、契約を打ち切られることがある\n損害賠償や調査の費用がかかる\n"
                           "原因の多くは、技術ではなく人の操作の誤り"),
    ("section", "パスワードと認証", ""),
    ("パスワードの決め方", "12 文字以上にし、英字・数字・記号を混ぜる\n他のサービスと同じパスワードを使い回さない\n"
                         "パスワード管理ソフトに保存し、紙に書かない"),
    ("多要素認証", "MFA（多要素認証）: パスワードに加えて、スマートフォンの確認などを求める仕組み\n"
                  "パスワードが漏れても、それだけでは入られない\n社内のシステムはすべて MFA を有効にしている"),
    ("section", "メールの危険", ""),
    ("フィッシングメール", "フィッシング: 本物そっくりのメールで偽のサイトに誘い、パスワードを盗む手口\n"
                         "差出人のアドレスとリンク先のドメインを確かめる\n急がせる文面ほど疑う"),
    ("添付ファイル", "心当たりのない添付ファイルは開かない\nマクロを有効にするよう求めるファイルは開かない\n"
                   "迷ったら情報システム部に転送して確認する"),
    ("section", "社外での作業", ""),
    ("社外から接続する", "VPN（仮想専用線）: 社外から社内のネットワークに暗号化して接続する仕組み\n"
                       "カフェなどの無料 Wi-Fi では必ず VPN を使う\n画面をのぞかれない席を選ぶ"),
    ("持ち出しと紛失", "ノート PC は常に手元に置き、車内に放置しない\n紛失したら 1 時間以内に情報システム部へ連絡する\n"
                     "端末のディスクは暗号化されている"),
    ("まとめ", "パスワードは長く、使い回さない\n怪しいメールのリンクと添付は開かない\n社外では VPN を使い、端末を手放さない"),
]

SURVEY = [
    ("title", "Q3 customer survey", "What 1,240 customers told us"),
    ("Agenda", "How we ran the survey\nResults\nWhat we will do\nQuestions"),
    ("section", "How we ran the survey", ""),
    ("Who answered", "1,240 customers answered, 18% of those invited\nSmall businesses: 61%, mid-size: 30%, enterprise: 9%\n"
                     "The survey ran from 1 to 21 September"),
    ("section", "Results", ""),
    ("1. Overall satisfaction", "Satisfaction rose to 7.8 out of 10, from 7.2 in Q2\n"
                                "Mid-size customers gave the highest scores"),
    ("2. Onboarding", "Setup took under one day for 70% of new customers\nThe import wizard was the most praised feature\n"
                      "Enterprise customers asked for a dedicated onboarding contact"),
    ("3. Support", "Median first response time was 3 hours\nCustomers rated chat support above email support\n"
                   "Weekend coverage was the most common complaint"),
    ("4. Pricing", "Most small businesses find the price fair\nEnterprise customers want annual billing with a discount"),
    ("section", "What we will do", ""),
    ("Actions for Q4", "Add weekend chat coverage from November\nOffer annual billing to enterprise customers\n"
                       "Assign an onboarding contact to every enterprise account"),
    ("Summary", "Satisfaction is up and onboarding works well\nWeekend support and enterprise billing need work\n"
                "Three actions start in Q4"),
    ("Questions?", "survey-team@example.com"),
]

DECKS.update({"sec": SEC, "survey": SURVEY})

HELD_OUT = []


sc("sec", "password advice repeated in the mail part",
   [("insert", "section:社外での作業", ("パスワードの注意点", "パスワードは 12 文字以上で、英数字と記号を組み合わせる\n"
                                                         "同じパスワードを複数のサービスで使わない\n紙のメモではなく管理ソフトで保管する"))],
   [("duplicate", ["@new", "パスワードの決め方"]), ("order", ["@new"])], to=HELD_OUT)
sc("sec", "MFA slide left after the summary",
   [("move", "多要素認証", "END")],
   [("order", ["多要素認証"])], to=HELD_OUT)
sc("sec", "VPN named in the opening part",
   [("edit", "情報漏えいが起きると", "取引先の信用を失い、契約を打ち切られることがある\n損害賠償や調査の費用がかかる\n"
                                     "VPN を使わない社外での作業が原因になった例もある")],
   [("term", ["情報漏えいが起きると", "社外から接続する"])], to=HELD_OUT)
sc("sec", "part renamed, agenda not",
   [("retitle", "section:メールの危険", "不審なメールへの対応")],
   [("agenda", ["目次"])], to=HELD_OUT)
sc("sec", "a genuinely new slide in the right place (fine)",
   [("insert", "section:社外での作業", ("USB メモリの扱い", "私物の USB メモリは会社の PC に挿さない\n"
                                                      "データの受け渡しは共有フォルダを使う"))],
   [], to=HELD_OUT)
sc("survey", "a result slide numbered like the next",
   [("insert", "3. Support", ("3. Feature requests", "Customers asked most for a mobile app\nDark mode came second"))],
   [("numbering", ["@new", "3. Support"])], to=HELD_OUT)
sc("survey", "next steps added after the closing slide",
   [("insert", "END", ("Next steps", "Share the results with every team by 15 October\nRun the next survey in December"))],
   [("order", ["@new"])], to=HELD_OUT)
sc("survey", "key findings restating three result slides",
   [("insert", "section:What we will do", ("Key findings", "Satisfaction rose to 7.8 from 7.2 in Q2\n"
                                                         "Setup took under a day for 70% of new customers\n"
                                                         "Weekend coverage was the top support complaint"))],
   [("duplicate", ["@new"])], to=HELD_OUT)


def title_of(s):
    return s[1] if s[0] in ("title", "section") else s[0]


def ref(slides, r):
    if r == "END":
        return len(slides)
    if r.startswith("section:"):
        return next(i for i, s in enumerate(slides) if s[0] == "section" and s[1] == r[8:])
    hits = [i for i, s in enumerate(slides) if title_of(s) == r]
    return next((i for i in hits if slides[i][0] not in ("title", "section")), hits[0])


def mutate(slides, ops):
    slides, new = list(slides), None
    for op in ops:
        if op[0] == "insert":
            slides.insert(ref(slides, op[1]), op[2])
            new = op[2]
        elif op[0] == "move":
            s = slides.pop(ref(slides, op[1]))
            slides.insert(ref(slides, op[2]), s)
        elif op[0] == "retitle":
            i = ref(slides, op[1])
            s = slides[i]
            slides[i] = (s[0], op[2], s[2]) if s[0] in ("title", "section") else (op[2], s[1])
        elif op[0] == "edit":
            i = ref(slides, op[1])
            slides[i] = (slides[i][0], op[2])
    return slides, new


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


def findings(path):
    import pptx_story
    from pptx import Presentation
    rep = pptx_story.story(Presentation(path))
    return rep["findings"], {s["n"]: s["title"] for s in rep["slides"]}


def key(f, titles):
    return (f["kind"], frozenset(titles[n] for n in f["slides"]))


def main() -> int:
    from pptx import Presentation
    verbose = "--verbose" in sys.argv
    with tempfile.TemporaryDirectory() as td:
        out = Path(td)
        template = out / "template.pptx"
        Presentation().save(template)
        clean, clean_count, lines = {}, 0, []
        for name, slides in DECKS.items():
            got, titles = findings(build(template, slides, out / f"{name}.pptx"))
            clean[name] = {key(f, titles) for f in got}
            clean_count += len(got)
            lines += [f"[clean] {name}: {f['message']}" for f in got]
        score = {}
        for label, cases in (("tuned", TUNED), ("held-out", HELD_OUT)):
            hit = total = noise = 0
            for k, s in enumerate(cases, start=1):
                slides, new = mutate(DECKS[s["deck"]], s["ops"])
                got, titles = findings(build(template, slides, out / f"{label}{k}.pptx"))
                num = {}
                for n, t in titles.items():
                    num.setdefault(t, n)
                if new:
                    num["@new"] = max(n for n, t in titles.items() if t == title_of(new))
                used = set()
                lines.append(f"[{label} {k}] {s['deck']}: {s['name']}")
                for kind, ts in s["expect"]:
                    want = {num[t] for t in ts}
                    m = next((i for i, f in enumerate(got) if want <= set(f["slides"]) and
                              (f["kind"] == kind or (kind == "order" and f.get("misplaced") in want))), None)
                    total += 1
                    hit += m is not None
                    if m is not None:
                        used.add(m)
                    lines.append(f"    {'found' if m is not None else 'MISSED'} {kind} {ts}")
                extra = [f for i, f in enumerate(got) if i not in used and key(f, titles) not in clean[s["deck"]]]
                noise += len(extra)
                lines += [f"    noise: {f['message']}" for f in extra]
            score[label] = (hit, total, noise)
    if verbose:
        print("\n".join(lines))
    hit = sum(v[0] for v in score.values())
    total = sum(v[1] for v in score.values())
    noise = sum(v[2] for v in score.values())
    for label, (h, t, n) in score.items():
        print(f"{label}: recall {h}/{t} = {h / t:.0%}, noise {n}")
    print(f"clean decks: {clean_count} finding(s)")
    ok = hit / total >= MIN_RECALL and noise <= MAX_NOISE and clean_count <= MAX_CLEAN
    print("PASS" if ok else f"FAIL (bar: recall {MIN_RECALL:.0%}, noise {MAX_NOISE}, clean {MAX_CLEAN})")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
