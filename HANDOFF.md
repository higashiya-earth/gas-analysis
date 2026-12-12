# 引き継ぎメモ（工事受注入力システム）2026/12/01

ブランチ `claude/pensive-planck-bgzgls`（PR #1）。返事は日本語・やさしい言葉で。社員のメールアドレスは外に出さない。

## GAS は3つの入れ物・8つの機能

| 入れ物 | ファイル | 貼る場所 | メニュー | 版・テスト |
|---|---|---|---|---|
| ① 転記 GAS | `juchu_transfer_v08/juchu_transfer_v08.gs` | 確認_工事インデックス_v08 | カスタムメニュー（コピー実行／設定の確認） | v08-深夜条件・月の赤線 2026-12-01、`node juchu_transfer_v08/test/run_tests.js` 30/30 |
| ② main の GAS | `koji_index_site/site_display.gs` | 工事インデックス_main | サブメニュー（ポータル即時更新／ポータル自動更新設定／フラグ書式-再設定／請求金額更新／過去インデックス保存） | `node koji_index_site/test/run_tests.js` 22/22。Drive API サービスが必要 |
| ③ リンク一覧の GAS | `koji_index_links/links_update.gs` | 工事インデックス リンク一覧 | リンク一覧（今すぐ更新／自動更新を設定） | `node koji_index_links/test/run_tests.js` 4/4 |

機能：1 GAS_Pri（フォーム送信で File2・File4）／2 GAS_Sec（File2→3、File4→5・6・7。深夜1時台は自動転記＝有かつ File4 未コピー行に「日付あり・指示書No 空」が無いとき）／3 設定の確認／4 ポータル表示更新（深夜1時台・★×変更時、S・V・W・X列は出さない）／5 フラグ書式（S列）／6 請求金額更新（V・W列、期は7月〜翌6月）／7 過去インデックス保存（File8、900_Old_version に控え）／8 ポータル月別リンク（深夜1時台）。月の区切りの赤線は①（File4・File5 へ書いたとき）と②（B列編集・ポータル更新時）。

## 主なファイル ID

- 設定ファイル_v08：1NJEMrTL5u0Zs29uAnvP-1I7R_Z3Qn8MTWxIFHonu-Jc（G列に File1〜7 の URL を記入済み。T1「自動転記」U1 は今「無」）
- File4 確認_工事インデックス_v08：1jUl9UeVJHuky6Slmz-CzEvHrdOaDJuvigj04yWYQhs8
- File5 工事インデックス_main：1lBONB6JbPo8LRql0W3XHS2uIFJgjWQtxnTzsP1IliG0（工事Index：見出し1行目、データ4行目〜、S フラグ、V 請求金額、W 今期累計、X 保存済み〈初回保存時に作成〉）
- 工事インデックス リンク一覧：1g-5goUi7qf7z4THuJ1zBrpaj8OCjtgd5FdGavXqmCck（設定・URL一覧・2024〜2026年・2027〜2029年）
- 共有ドライブ 100_作業指示書_共有（0AK-HaAYiWUmpUk9PVA）＞ 2026年・2027年工事インデックス ＞ 2026年 工事インデックス（18mmdk0n_qoRRO7R2Rh4iaPOp6Va1J6kF、900_Old_version あり）／2027年 工事インデックス（1GC1y7Woq232cTMl1IF3hpePE9bqL8KAH）

## 2026/12/12 の変更（フラグ）

- フラグは「継続・完工・中止・重複」と空欄の5つ（未施工・継続-請無・継続-請有・完工繰越 → 継続）。空欄の行は I列（作業指示書）の文字を青 #1155cc
- 過去インデックス保存の後、保存した月までの継続の行はフラグ空欄・行を水色 #c9daf8（V・W・X列も。翌月からの行はそのまま。行の月は赤線と同じ区切り）
- main のデータも直した：フラグ名の置き換え78か所、11月までの継続78行（10月まで36行＋11月42行）を空欄・水色、S列プルダウンを4つに、X列（保存済み）は中央そろえ。控えは「工事インデックス_main_261212」

## 未完・確認待ち

- 3つの GAS の最新版を Apps Script に貼る。②は「ポータル自動更新設定」、③は「自動更新を設定」を1回押し直す（時刻を深夜1時台へ）
- 深夜1時台に3つが重なる。ポータル更新を2時台にする案（`SITE_REFRESH_HOUR`）を提案済み
- main のフラグがほぼ空欄（保存されない）。過去インデックス保存・請求金額更新は実ファイルで未実行
- 資料：説明用パワポ（全体と日常業務＋機能別 GAS 一覧、2ページ）は `docs/system_overview/` に保存（作り方は同じフォルダーの README）
