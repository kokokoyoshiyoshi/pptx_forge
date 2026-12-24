# 構成案検証（`outline.json`）とデータ事前プロファイル（`profile-data`）

本生成（mm 座標の設計 JSON 作成・ビルド）の前に、**データ品質の確認**と**構成案の機械検証**を行うための仕様です。対話手順と骨格レイアウト（Archetype）2案の確認ゲートは [Skill](../skills/pptx-forge/SKILL.md) を参照してください。

## 1. 全体フロー

1. **データ事前プロファイル確認**：`pptx-forge profile-data <データ>` で行数・列構成・欠損数・数値範囲・未計算式・列数不揃いを確認し、欠損の扱い（除外または注記）、単位、誤差種別をユーザーと決める。
2. **構成案の機械検証**：`outline.json` を作成し、`pptx-forge outline outline.json` で持ち時間超過と根拠欠落・言い切り要件を検証する。
3. **骨格レイアウト（Archetype）2案の確認**：中心ページ・主要ページの骨格候補を2案比較して選定し、本生成へ進む。

## 2. `outline.json` スキーマ

### トップレベル項目

| キー | 必須 | 型 | 内容 |
|---|---|---|---|
| `purpose` | 必須 | `string` | 終了時に誰に何を判断・議論・理解・実行してほしいか |
| `audience` | 必須 | `string` | 主な聞き手・意思決定者・前提知識 |
| `duration_min` | 必須 | `number` (`> 0`) | 発表・説明の持ち時間（分）。検証時は `duration_min * 60` 秒と比較 |
| `delivery` | 必須 | `string` | 利用場面（例: `"oral"`, `"handout"`, `"hybrid"`, `"口頭発表"`, `"事前配布"`） |
| `mode` | 任意 | `"standard"` \| `"brainstorm"` | 既定は `"standard"`。議論・ブレスト発散時は `"brainstorm"` を指定 |
| `slides` | 必須 | `array` (1件以上) | スライド構成の配列 |

### `slides[]` の各項目

| キー | 必須 | 型 | 内容 |
|---|---|---|---|
| `section` | 必須 | `"main"` \| `"appendix"` | 本編か付録か。持ち時間超過の判定は `"main"` のみ集計 |
| `role` | 必須 | `string` | ページの役割（例: `title`, `context`, `claim`, `comparison`, `recommendation`, `result`, `conclusion`, `question`, `hypothesis`, `workspace`, `coi`, `references`、または日本語の `表紙`, `主張`, `比較`, `推奨案`, `結果`, `結論`, `問い`, `仮説`, `追記枠` 等） |
| `statement` | 条件付き必須 | `string` | ページで伝える主張・問い・見出し。`standard` モードの主張系スライドは言い切り形式、`brainstorm` モードは問い・仮説・空欄枠を許容 |
| `evidence` | 条件付き必須 | `string` \| `string[]` | 根拠・出典・データ項目。`standard` モードの本編主張系スライドでは必須 |
| `archetype` | 任意 | `string` | 骨格レイアウト名（例: `two_column`, `comparison`, `flow_and_table`, `chart_with_takeaway`, `kpi_cards`, `matrix_2x2`, `sticky_grid`, `swimlane`） |
| `est_seconds` | `main` は必須 | `number` (`>= 0`) | 想定説明時間（秒）。`appendix` で省略時は `0` 扱い |
| `notes_draft` | 任意 | `string` | 発表者ノートの下書き・口頭補足メモ |

### 検証ルール（`standard` と `brainstorm` の違い）

| 検証項目 | `mode: "standard"`（既定） | `mode: "brainstorm"`（発散モード） |
|---|---|---|
| 持ち時間超過（`sum(main.est_seconds) > duration_min * 60`） | `warnings` に `duration_exceeded` を出力 | `warnings` に `duration_exceeded` を出力 |
| 本編の主張系スライドで `evidence` が空・未指定 | `errors` に `missing_evidence`（`ok: false`） | `warnings` に `missing_evidence`（`ok: true` を維持） |
| 構造スライド（`title`, `agenda`, `coi`, `references` 等）の `evidence` 未指定 | 許容 | 許容 |
| 疑問文（`?` / `？`）・`問い:`・`仮説:`・空欄枠（`""`, `（空欄）`, `TBD` 等） | 本編の主張系スライド等で `errors`（`missing_statement` / `non_declarative_statement`） | 許容（エラー・警告なし） |
| 型不正・必須項目欠落 | `errors`（`ok: false`） | `errors`（`ok: false`） |

### 5場面ごとの運用目安

| 場面 | 推奨 `mode` | 確認ポイント |
|---|---|---|
| 1. 学会発表・技術審査 | `standard` | 比率、COI スライド、引用規定、誤差種別（SD/SEM/95%CI）、色覚配慮 |
| 2. 幹部報告・経営会議 | `standard` | 評価軸、推奨案、想定反論、質疑用 `appendix` 分離 |
| 3. 議論・ブレスト発散 | `brainstorm` | 結論を閉じずに問い・仮説・会議中追記用の空欄枠（`sticky_grid`, `matrix_2x2` 等）を残す |
| 4. 顧客提案・社外配布 | `standard` | テンプレート継承・`--master-only` 要否、機密・コメント・ノート・作成者情報の除去要否 |
| 5. 定例進捗・月次更新 | `standard` | 前回からの数値変化、既存資料への `sync` / `patch` 適用範囲 |

### `outline.json` の例

#### 標準モード（幹部報告）

```json
{
  "purpose": "第3四半期の設備投資についてA案の承認を得る",
  "audience": "経営会議メンバー（事業責任者・財務責任者）",
  "duration_min": 5,
  "delivery": "oral",
  "mode": "standard",
  "slides": [
    {
      "section": "main",
      "role": "title",
      "statement": "第3四半期 ライン自動化投資のご提案",
      "archetype": "title",
      "est_seconds": 20
    },
    {
      "section": "main",
      "role": "recommendation",
      "statement": "投資回収1.8年のA案（既存ライン段階自動化）を推奨する",
      "evidence": ["財務試算シート v3", "工場稼働実績 2026Q1-Q2"],
      "archetype": "comparison",
      "est_seconds": 120,
      "notes_draft": "最初に推奨案と回収期間を明示し、B案との差を比較表で説明する。"
    },
    {
      "section": "appendix",
      "role": "evidence",
      "statement": "保守費・停止リスクの感度分析では悲観条件でも回収2.3年以内",
      "evidence": "感度分析モデル.xlsx（Sheet2）",
      "archetype": "flow_and_table",
      "est_seconds": 60
    }
  ]
}
```

#### ブレスト発散モード（結論を閉じない構成）

```json
{
  "purpose": "次期製品のターゲット領域と検証仮説を洗い出す",
  "audience": "開発・企画・営業の横断メンバー",
  "duration_min": 15,
  "delivery": "hybrid",
  "mode": "brainstorm",
  "slides": [
    {
      "section": "main",
      "role": "question",
      "statement": "どの顧客セグメントで導入障壁が最も低いか？",
      "archetype": "matrix_2x2",
      "est_seconds": 300
    },
    {
      "section": "main",
      "role": "workspace",
      "statement": "（空欄）",
      "archetype": "sticky_grid",
      "est_seconds": 600,
      "notes_draft": "会議中に付箋カードへ仮説と懸念点を追記する。"
    }
  ]
}
```

### 検証レポートの出力形式

```json
{
  "ok": true,
  "mode": "standard",
  "purpose": "第3四半期の設備投資についてA案の承認を得る",
  "audience": "経営会議メンバー（事業責任者・財務責任者）",
  "delivery": "oral",
  "duration_min": 5,
  "duration_seconds": 300,
  "main_seconds": 140,
  "appendix_seconds": 60,
  "slide_counts": { "total": 3, "main": 2, "appendix": 1 },
  "errors": [],
  "warnings": []
}
```

## 3. `profile-data`（データ事前プロファイル）仕様

既存 `pptx_forge.data.read_rows()` を**読取専用**で利用し、CSV / TSV / XLSX / JSON / Markdown 表の品質を本生成前に要約します。元ファイルの変更や欠損値の推測・補間は一切行いません。

### 出力項目

| キー | 内容 |
|---|---|
| `source` | 対象ファイルパス |
| `format` | 拡張子名（`csv`, `tsv`, `xlsx`, `json`, `md`） |
| `sheet` | 指定されたシート名（未指定時は `null`） |
| `row_count` | 見出し行を除いたデータ行数 |
| `column_count` | 見出し行の列数 |
| `missing_total` | 全データ行の欠損セル総数 |
| `columns[]` | 列ごとの `index`（1始まり）、`name`、`inferred_type`（`integer` / `number` / `boolean` / `string` / `mixed` / `empty`）、`non_missing_count`、`missing_count`、`min`、`max` |
| `warnings[]` | 検出された警告オブジェクトの配列 |

- `min` / `max` は列の全非欠損値が数値（`integer` または `number`）の場合のみ計算します。型混在列では `null` とし、自動変換や補間を行いません。
- XLSX の場合は対象シート XML を読取専用で確認し、`<f>`（数式）を持ちながらキャッシュ値 `<v>` を持たないセルを未計算式として検出します。

### 主な警告コード

| `code` | 検出内容 |
|---|---|
| `uncalculated_formula` | XLSX 内で `<v>` キャッシュ値を持たない数式セル（`<f>` のみ）を検出 |
| `formula_error` | XLSX 内でエラー型（`t="e"`）のセルを検出 |
| `uneven_columns` | 見出し行の列数と一致しないデータ行を検出 |
| `missing_values` | 列内に空文字・`null`・`NaN`・短行による欠落セルが存在 |
| `mixed_types` | 1つの列に数値と文字列など複数型が混在 |
| `empty_header` / `duplicate_header` | 見出しセルが空、または重複 |
| `empty_data` / `no_data_rows` | データ全体が空、または見出し行のみ |
| `non_finite_value` | `NaN` / `Inf` 等の非有限値が存在 |

## 4. CLI 使用例

```bash
# 構成案の検証（エラーがあれば終了コード 1、正常時は 0）
pptx-forge outline outline.json

# CSV / TSV / JSON / Markdown 表の事前プロファイル出力
pptx-forge profile-data examples/research.csv

# 複数シートを含む XLSX の特定シートをプロファイル出力
pptx-forge profile-data data/experiment.xlsx --sheet Results
```
