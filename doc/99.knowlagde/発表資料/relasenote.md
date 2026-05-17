---
marp: true
theme: default
paginate: true
size: 16:9
---

<style>
section {
  font-family: "Hiragino Sans", "Yu Gothic", "Meiryo", sans-serif;
  color: #172033;
  background: #f7fafc;
}
h1 {
  font-size: 52px;
  letter-spacing: 0;
}
h2 {
  font-size: 34px;
  letter-spacing: 0;
  color: #2563eb;
}
h3 {
  margin-top: 0;
  color: #475569;
}
strong {
  color: #0f172a;
}
code {
  background: #e2e8f0;
  border-radius: 4px;
  padding: 0 4px;
}
table {
  font-size: 22px;
}
section.title {
  background: linear-gradient(135deg, #e0f2fe 0%, #f8fafc 62%);
}
section.title h1 {
  font-size: 62px;
  color: #0f172a;
}
.lead {
  font-size: 30px;
  line-height: 1.6;
}
.muted {
  color: #64748b;
}
.big {
  font-size: 42px;
  line-height: 1.45;
}
.grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 28px;
}
.card {
  background: white;
  border: 1px solid #dbe3ee;
  border-radius: 8px;
  padding: 24px;
  min-height: 180px;
}
.card h3 {
  color: #2563eb;
  margin-bottom: 16px;
}
.flow {
  display: grid;
  grid-template-columns: repeat(5, 1fr);
  gap: 12px;
  align-items: center;
  margin-top: 30px;
}
.step {
  background: white;
  border: 1px solid #cbd5e1;
  border-radius: 8px;
  padding: 18px;
  text-align: center;
  min-height: 100px;
  font-size: 22px;
}
.arrow {
  text-align: center;
  color: #2563eb;
  font-size: 30px;
  font-weight: 700;
}
.quote {
  background: #eff6ff;
  border-left: 8px solid #2563eb;
  padding: 22px 28px;
  font-size: 30px;
  line-height: 1.6;
}
</style>

<!-- _class: title -->

# office to mdraw

## Office設計書を、AIと人間が扱いやすいコンテキストへ

<div class="lead">
Markdown / Draw.io 変換 VSCode拡張機能<br>
Excel・Word・PowerPointを変換してみた
</div>

---

<!-- _class: title -->

# 今日話すこと

1. 導入: 既存システムの設計書はコンテキストの宝庫
2. 課題解決: ちっちゃな「思ってたんと違う」を埋める
3. デモ: 右クリックで変換する
4. 変換ロジック: Officeはzipの中のXML
5. セキュリティ: ローカル処理としてケアする
6. 今後: AI用の道路整備

---

# 1. 導入

## 既存システムの設計書はコンテキストの宝庫

<div class="quote">
質も高く、量もある。<br>
ただ往々としてofficeドキュメントのためコンテキストとしては渡しづらい
</div>

- 業務フロー定義.xlsx
- 画面仕様書.docx
- データ定義書.xlsx
- テスト観点表.xlsx
- 業務説明資料.pptx

---

# MarkItDownでも、文字列情報は使える

## ただ、少しだけ「思ってたんと違う」ことがある

<div class="grid">
<div class="card">
<h3>できること</h3>

- Office文書からテキストを取り出せる
- MarkdownとしてAIに渡しやすくなる
- まず試すには十分便利

</div>
<div class="card">
<h3>惜しいところ</h3>

- オブジェクト・図形が抜けがち
- Excelのシート構造や見た目が落ちやすい
- 人間が確認するには少しつらいことがある

</div>
</div>

---

# でも、業務ではそこが意外と効く

## クリティカルではない。でも、積み重なる

- 図形の中に判断条件が入っている
- Excelの配置が意味を持っている
- PowerPointの図が説明の中心になっている
- 変換後に人間が確認・修正したい

<div class="big">
小さなズレが、AIに渡すコンテキストの品質を下げる。
</div>

---

# 2. 課題解決

## その小さな「思ってたんと違う」を解決する

<div class="quote">
office to mdraw は、Office文書を<br>
Markdown / Draw.io相当形式へ変換するVS Code拡張機能。
</div>

- Excel → Markdown / Draw.io
- Word → Markdown / Draw.io
- PowerPoint → Marp + Draw.io SVG
- split変換で、AIに渡しやすい粒度へ分割

---

# 目指す変換結果

## AIが読み込みやすい × 人間も視認・編集しやすい

![w:920](drawio/target-conversion.drawio.svg)

---

# 変換モード

| 入力 | 変換 | 出力 |
|---|---|---|
| Excel | `drowio` | 1つのDraw.io |
| Excel | `drowio split` | シート単位のDraw.io SVG |
| Excel | `md` | Markdown |
| Excel | `md split` | シート単位のMarkdown |
| Word | `drowio` | 1つのDraw.io SVG |
| Word | `drowio split` | ページ単位のDraw.io SVG |
| Word | `md` | Markdown |
| Word | `md split` | ページ単位のMarkdown |
| PowerPoint | Marp | スライド単位のDraw.io SVG |

---

# 3. デモ

## 右クリックから変換する

<div class="grid">
<div class="card">
<h3>操作</h3>

1. VS CodeでOfficeファイルを右クリック
2. `office to mdraw` の変換コマンドを選ぶ
3. 同じフォルダに変換結果が出る

</div>
<div class="card">
<h3>見せどころ</h3>

- Excelのシート分割
- Wordのページ分割
- PowerPointのMarp化
- `.drawio.svg` の表示と編集

</div>
</div>

---

# デモで見る観点

## 変換後にそのまま確認できるか

- Markdownとして読める
- 画像や図がリンク切れしない
- Draw.io相当形式として表示できる
- splitでAIに渡す単位を小さくできる

<div class="big">
「変換して終わり」ではなく、次の作業に入れる状態にする。
</div>

---

# 4. 変換ロジック

## Officeファイルは、zipの中にXMLが入っている

<div class="flow">
  <div class="step">Office<br>`.xlsx` `.docx` `.pptx`</div>
  <div class="arrow">→</div>
  <div class="step">zip展開<br>Open XML解析</div>
  <div class="arrow">→</div>
  <div class="step">Markdown<br>Draw.io SVG</div>
</div>

- テキスト、表、画像、図形、チャート参照をXMLから読む
- 内部データへ整理する
- Markdown / Draw.io XML / SVGへ再構成する

---

# 変換表のイメージ

| Office内の情報 | 変換後 |
|---|---|
| 段落・見出し | Markdown見出し・本文 |
| 表 | Markdown table / HTML table |
| 画像 | resourceフォルダ、またはSVG内に埋め込み |
| Excelシート | シート単位のMarkdown / Draw.io |
| Wordページ区切り | ページ単位のsplit |
| PowerPointスライド | Marp + `.drawio.svg` |
| 図形テキスト | Mermaid候補、構造化テキスト、Draw.io要素 |

---

# zip化したOfficeをそのままAIに渡せばいい？

## 最初はそう思った

<div class="quote">
zip化したOfficeは純然たる一次情報。<br>
なら、そのまま渡せばいいのでは？
</div>

ただし実際には、

- 読み込むXML量が多い
- 関係ファイルが多く、参照解決が必要
- AIが「使いやすい形」ではない

---

# それでも、選択肢としてはあり

## 拡張機能を使うのが不安な場合

- Officeファイルをzipとして扱う
- `xl/` `word/` `ppt/` 配下のXMLを直接見る
- 必要なXMLだけをAIに渡す

<div class="big">
この拡張機能は、その手作業を「読みやすい成果物」に整えるための道具。
</div>

---

# 5. セキュリティ的にもケア

## リリースするなら、挨拶くらいのマナー

- 通信しない
- 変換はローカル処理
- テレメトリを収集しない
- 外部relationshipは無視する
- 未信頼ワークスペースでは実行しない

---

# 変なパッケージを踏まない

## Officeファイルとして受け取る前に制限する

- ZIPエントリ数を制限
- XMLサイズを制限
- 画像サイズを制限
- 危険なパスを拒否
- symlink出力先を拒否
- npm audit / テストで確認

<div class="quote">
便利さと安全性はセットで出す。
</div>

---

# 6. 今後

## AI「そこどけ俺が通る」

<div class="big">
AIが業務に入ってくるほど、<br>
AI用の道路整備が必要になってくる。
</div>

- AIが読みやすい粒度に分割する
- 人間がレビューできる形式にする
- コンテキストの品質を保つ
- 変換結果を再編集できるようにする

---

# Markdown / Draw.io の先へ

## コンテキストに適した形式はまだある

今回は `md` と `Draw.io XML` を紹介。

今後は、用途に応じてフォーマットを選ぶ。

- `json`
- `yaml`
- `toml`
- Mermaid
- 独自の中間表現

---

<!-- _class: title -->

# まとめ

<div class="lead">
設計書は、AI活用のための強い一次情報。<br>
ただし、そのままでは少し扱いづらい。<br><br>
office to mdraw は、Office文書を<br>
AIにも人間にも扱いやすいコンテキストへ整える。
</div>
