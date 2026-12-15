# 工事受注入力システム 全体の流れと日常業務（パワポ・A4横2ページ）

- 1ページ目：全体の流れ（File1〜8）／各ファイルのメニューと機能／通常の業務でやること／過去インデックスへ保存する条件
- 2ページ目：機能別 GAS 一覧（8つの機能・3つの入れ物・深夜1時台の自動処理・月の区切りの赤線）

## 作り直し方

```
cd docs/system_overview
npm install pptxgenjs@3.12.0      # 初回だけ
node build_system.js              # 工事受注入力システム_全体と日常業務.pptx ができる
python3 postfix.py 工事受注入力システム_全体と日常業務.pptx   # PowerPoint で開ける形に直す
```

GAS を変えたら、build_system.js の文言を直して作り直す。
