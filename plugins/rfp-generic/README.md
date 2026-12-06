# RFP（汎用型）プラグイン `rfp-generic`

ヒアリング内容から、**そのままベンダーへ提示できる完成版RFP（Googleドキュメント）** と **専用ベンダー評価シート（Googleスプレッドシート）** を作成するプラグインです。Web制作、基幹・業務システム刷新、AI導入・DX推進、BPO・運用代行のいずれにも対応します。

## できること

| 機能 | 内容 |
|---|---|
| 書類の判定 | 検討状況からRFI／RFP／RFQのどれを出すべきかを判定 |
| ヒアリング | 5つのコア変数（案件カテゴリ・現状課題・ゴール・最重視条件・スコープ/予算）を整理。不足は仮置きし、確認は最大3点 |
| 特化型RFP生成 | 標準構成（①概要・背景 ②依頼範囲と要件 ③スケジュール・予算・条件 ④記載ルール・選定基準 ⑤その他）に、案件カテゴリ別パターン（A/B/C）と重視条件ブロックを反映 |
| 評価シート連動 | 最重視条件に応じて配点（100点満点）を自動調整。5段階×重み付け、足切り条件（K1〜K5）つき |
| Google出力 | RFP → Googleドキュメント、評価シート → Googleスプレッドシート（4シート構成・数式・入力規則つき） |

## 使い方

| コマンド | 用途 |
|---|---|
| `/rfp-create 〈案件の概要〉` | RFP一式（文面＋評価シート）を作成 |
| `/rfp-evaluation-sheet 〈カテゴリ／重視条件／社数〉` | 評価シートだけを作成 |
| `/rfi-rfp-rfq-check 〈検討状況〉` | どの書類を出すべきかを判定 |

コマンドを使わなくても、「RFPを作りたい」「ベンダー選定の採点表がほしい」などの依頼でスキルが自動的に使われます。

### 入力例
```
/rfp-create 製造業（従業員120名）。受発注をExcelと紙で管理しており、転記ミスと月末の集計作業が負担。
集計工数を半減し、外出先から承認できるようにしたい。顧客データを扱うのでセキュリティ最重視。
初期800〜1,200万円、月額15万円以内、来年10月稼働希望。ベンダー4社に配布予定。
```

## ファイル構成

```
plugins/rfp-generic/
├── .claude-plugin/plugin.json
├── README.md
├── commands/
│   ├── rfp-create.md
│   ├── rfp-evaluation-sheet.md
│   └── rfi-rfp-rfq-check.md
└── skills/rfp-generic/
    ├── SKILL.md                         … 全体フロー（Step 0〜6）と原則
    └── references/
        ├── rfi-rfp-rfq.md               … 使い分け・判定フロー・RFI/RFQひな形
        ├── hearing-parameters.md        … 作成手順5ステップ・ヒアリングシート
        ├── rfp-template.md              … 標準構成・作成のコツ・全文サンプル
        ├── category-patterns.md         … パターンA/B/C・重視条件ブロック集
        ├── evaluation-sheet.md          … 評価シート・配点プリセット・足切り条件
        └── google-workspace-output.md   … Googleドキュメント/スプレッドシート出力手順
```

## インストール

このリポジトリのルートに `.claude-plugin/marketplace.json` があります。Claude Codeで次を実行します。

```
/plugin marketplace add m-nakajima-2827-a11y/bookish-barnacle
/plugin install rfp-generic@bookish-barnacle-plugins
```

## 前提・注意

- Google出力には Google Drive／Docs／Sheets のコネクタ接続が必要です。未接続の場合は Markdown（RFP）と CSV（評価シート）で出力します。
- 根拠のない数値は作成しません。補った値は【仮置き】、未確定の値は【要確認】と表示されます。
- 「伴走力・柔軟性重視」の配点プリセットは本プラグインで追加したものです。採用時は社内で配点を確認してください。
