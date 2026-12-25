# 図形の JSON 仕様

`build` と `validate` は UTF-8 の JSON を読み取ります。以下の例では、2 つの工程と折れ線を 1 つのグループにまとめます。

```json
{
  "version": 1, "unit": "mm", "aspect": "16:9",
  "slides": [{"objects": [
    {"id":"g1","name":"実験フロー","type":"group","children":[
      {"id":"a","name":"混合","type":"rect","box":[20,30,48,18],"text":"混合"},
      {"id":"p","name":"矢印_混合から加熱","type":"route",
       "points":[[68,39],[84,39],[84,60],[100,60]],"end":"triangle"},
      {"id":"b","name":"加熱","type":"rect","box":[100,51,48,18],"text":"加熱"}
    ]}
  ]}]
}
```

## スライドと座標

| 項目 | 指定方法 |
|---|---|
| version | `1` を指定 |
| aspect | 既定は `16:9`。縦横比 `4:3` も使用可能。テンプレート使用時は原本の寸法を使用 |
| unit | 既定は `mm`。`in`、`pt` にも対応。フォントサイズと線幅は常に pt |
| slides | ページ順の配列。各ページの `objects` は背面から前面へ配置。各スライドに任意の `notes`、`footer`、`slide_number` を指定可能 |
| footer / slide_number | 資料直下（全スライド既定）または各スライド直下で指定。スライド側の `footer: ""`・`slide_number: false` で個別に非表示化可能 |
| box | 左端、上端、幅、高さの順。入れ子の子要素もスライド左上が原点。右と下が正方向 |

## 図形の種類

各要素にスライド内で一意の `id` と `type` を指定します。`name` は PowerPoint の選択ウィンドウに表示する名前です。省略すると ID を使います。

| type | 主な項目 |
|---|---|
| rect、round_rect、ellipse、diamond、cylinder、hexagon、parallelogram、triangle、star、circle、square | `box`、`fill`、`stroke`、`line_pt`、`text` |
| textbox | `box` と `text`。独立した文字枠 |
| group | `children` に図形を指定。外接矩形は自動計算 |
| route | `points` の点列、または [connect による接着](connectors.md)。`start` と `end` は none、triangle、stealth、oval、diamond、arrow |
| freeform | [SVG 変換と自由図形](svg.md) の `commands` を参照 |
| molecule | [有機分子構造・反応式の描画](chemistry.md) を参照（任意依存 RDKit による `asvg:svgBlip`＋PNG フォールバック） |

表・グラフ・画像は[データ入力の仕様](research.md)、既存の配置枠は[テンプレート](templates.md)を参照してください。

## 作図パターン

[4種類の作例](../examples/diagrams.json) を `pptx-forge build examples/diagrams.json -o outputs/patterns.pptx` で生成できます。各図を標準図形と独立線のグループとして配置します。図形を移動しても線は自動追従しません。

| type | 入力と配置 |
|---|---|
| `comparison` 比較図 | `columns` に比較項目の見出しと2案以上の見出しを指定。`rows` に同じ列数の文字列配列を1行以上指定。先頭列は各行の項目名。各セルを個別の長方形として描画 |
| `roadmap` ロードマップ | `items` に2段階以上を指定。各段階の `period` と `title` は必須、`detail` は任意。入力順に等間隔で配置し、期間は文字列として表示 |
| `hierarchy` 階層図 | `root` に `title` と1件以上の `children` を指定。子も同形式で、末端では children を省略。末端の数に応じて横幅を配分し、同じ深さを横一列に配置 |
| `cycle` 循環図 | `items` に3件以上の文字列を指定。上から時計回りに矢印で結ぶ。中央の文字列 `center` は任意 |

各図に `id`、`type`、`box` が必要です。`font`、`font_pt`（既定16）、`accent`（既定 007970、テーマ色も可）は省略できます。

```json
{"id":"review","type":"cycle","box":[30,30,260,140],
 "center":"品質改善","items":["計画","実施","評価","改善"],"accent":"theme:accent1"}
```

生成した図形 ID は親の ID と位置で決まります。例では `review.node1` が「計画」、`review.arrow4` が「改善」から「計画」への矢印です。項目の並べ替え後は ID の対応を再確認してください。

文字は自動縮小しません。長い項目名はプレビューで折り返しを確認し、必要に応じて box や明示的な改行を調整してください。

## 文字と配色

- `font` の既定値は Meiryo UI です。`font_pt` でサイズを直接指定できます。
- `role` の既定サイズは title が 24、statement が 20、heading が 18、body と caption が 16、note が 12 pt です。
- `bold` は真偽値、`align` は left、center、right、`valign` は top、middle（既定）、bottom から選びます。文字は折り返し、図形の高さとフォントサイズを固定します（`a:noAutofit`）。
- 文字色は `color`、塗りは `fill`、線色は `stroke` です。6 桁の RGB や `theme:accent1` などのテーマ色を使います。塗りや線を消すには `none` を指定します。

### リッチテキスト・箇条書き・リンク（`paragraphs`）

単純な文字列は従来どおり `text` で指定します。段落ごとの箇条書き・階層や、文中の部分強調・上下付き・リンクを使う場合は、`text` の代わりに `paragraphs` 配列を指定します（`text` と `paragraphs` は併用不可）。

| 層 | 主な項目 |
|---|---|
| 段落（`paragraphs[]`） | `text` / `runs` / `chem` / `math`（排他）、`align`（`left`/`center`/`right`）、`bullet`（`true`/`false`/1文字記号/`"number"`/`{"type":"arabicPeriod","start":1}`）、`level`（0〜8 の階層） |
| ラン（`runs[]`） | `text` / `chem` / `math`（排他・いずれか1つ必須）、`bold`、`italic`、`color`、`font_pt`、`font`、`script`（`"super"` / `"sub"` / `"normal"`、`text` ランのみ）、`link`（`text` / `chem` ランのみ） |

- `link` は外部 URL（`http://` または `https://`、`TargetMode="External"`）またはスライド番号への内部リンク（`{"slide": N}` または `"slide:N"`、`ppaction://hlinksldjump`）を指定できます。内部リンクは生成後の総スライド枚数（テンプレート使用時は既存スライド数を含む）の範囲内であることを検証します。

```json
{
  "id": "formula", "type": "textbox", "box": [20, 30, 220, 60],
  "align": "left", "valign": "top",
  "paragraphs": [
    {"runs": [
      {"text": "反応式: H"}, {"text": "2", "script": "sub"}, {"text": "O / 10"},
      {"text": "3", "script": "super", "bold": true, "color": "C86337"}
    ]},
    {"text": "主要論点", "bullet": true, "level": 0},
    {"runs": [{"text": "付録データを見る", "link": {"slide": 2}}], "bullet": "▪", "level": 1}
  ]
}
```

### 化学式記法（`chem`）とネイティブ数式 OMML（`math`）

図形・`textbox` 直下、`paragraphs[]` 各段落、`runs[]` 各ランで `chem`（化学式簡易記法）および `math`（PowerPoint ネイティブ Office Math / OMML）を指定できます。図形・段落レベルでは `text` / `paragraphs` / `chem` / `math` は排他です。`runs[]` 内では `{"text": ...}`、`{"chem": ...}`、`{"math": ...}` を同一段落でインライン混在できます。いずれも `a:noAutofit` を維持し、図形の高さと文字サイズは自動変更しません。

| 記法 | 主な対応構文 | 出力形式 |
|---|---|---|
| `chem` | 元素・括弧閉じ直後の自動下付き（`H2SO4`, `Ca(OH)2`, `[Fe(CN)6]4-`, `C6H12O6`）、先頭および `+`/`·`/`.`/矢印直後の係数維持（`2H2 + O2 -> 2H2O`, `CuSO4·5H2O`）、イオン・電荷・同位体・単位（`Fe3+`, `SO4^2-`, `Ca^{2+}`, `NH4+`, `e-`, `^{13}C`, `10^{-3} mol·L^{-1}`, `k_B T`, `ΔG^\ddagger`；電荷の `-` は `−`）、矢印・記号（`->`, `<=>`/`<->`, `<-`, `\cdot`, `^\circ`, `\ddagger`）、斜体接頭辞（`cis-`, `trans-`, `o-`, `m-`, `p-`, `n-`, `sec-`, `tert-`） | DrawingML ラン（`a:r` + `baseline` / `i="1"`） |
| `math` | 分数 `\frac{a}{b}`、根号 `\sqrt{x}` / `\sqrt[n]{x}`、上下付き `a^{b}` / `a_{b}` / `a_{b}^{c}`、伸縮括弧 `\left(...\right)` / `[` / `\{` / `\|`、n 項演算子 `\sum` / `\int` / `\prod`、ギリシャ文字（`\alpha`..`\omega`, `\Alpha`..`\Omega`）、演算子・矢印（`\cdot`, `\times`, `\pm`, `\mp`, `\approx`, `\le`, `\ge`, `\neq`, `\equiv`, `\propto`, `\infty`, `\partial`, `\nabla`, `\to`, `\rightarrow`, `\leftarrow`, `\rightleftharpoons`, `\circ`, `\ddagger`, `\degree`）、立体テキスト・化学式 `\text{...}` / `\mathrm{...}` / `\ce{...}`。既定フォントは `Cambria Math` | `<mc:AlternateContent>`（`a14:m` 内にディスプレイ `m:oMathPara/m:oMath` またはインライン `m:oMath`、`mc:Fallback` にプレーン文字列） |

```json
{
  "id": "kinetics", "type": "textbox", "box": [20, 30, 260, 70],
  "align": "left", "valign": "top",
  "paragraphs": [
    {"chem": "2H2 + O2 -> 2H2O"},
    {"math": "k = \\frac{k_B T}{h} \\exp\\left(-\\frac{\\Delta G^\\ddagger}{RT}\\right)"},
    {"runs": [
      {"text": "錯体 "}, {"chem": "trans-Pt(NH3)2Cl2"},
      {"text": " の平衡式: "}, {"math": "K = \\frac{[\\ce{NH3}]^2}{[\\ce{N2}][\\ce{H2}]^3}"}
    ]}
  ]
}
```

- **表（`table`）での指定**：`chem_columns` / `math_columns` に 0 始まりの列番号または見出し名の配列を指定すると、見出し行を除いたデータ行へ自動適用されます（同じ列への併用は不可）。個別セルや見出し行への適用は `highlights` / `cell_styles` 内の `"format": "chem" | "math"` を使用します。
- `italic`（真偽値）は図形・`textbox` 直下および `runs[]`、`highlights` / `cell_styles` でも指定できます。

### 発表者ノート・フッター・スライド番号

- 各スライドに `notes` 文字列を指定すると、`ppt/notesSlides/notesSlide*.xml` として発表者ノートを出力します。改行（`\n`）ごとに段落を分け、通常ビルド・テンプレート併用ビルドの双方で利用できます。
- `footer` は文字列（または `{"text", "font", "font_pt", "color", "align", "box"}`）、`slide_number` は真偽値（または `{"enabled", "show_total", "prefix", "suffix", "font", "font_pt", "color", "align", "box"}`）で指定します。スライド番号は動的フィールド（`<a:fld type="slidenum">`）として出力します。

## 編集後の扱い

`points` で指定した線は図形を移動しても元の位置に残ります。複数区間はグループ化され、個別に編集できます。図形の移動に合わせる場合は `connect` を指定します。

PowerPoint で編集した内容を残すには、最新版を [sync と patch](sync.md) で部分修正します。元の設計 JSON から再生成すると手動変更は引き継がれません。

## 遅延と後続工程への影響

```sh
pptx-forge import-gantt examples/year.mmd --start-month 2027-04 --status examples/status.json --today 2027-10-10 --delays --milestone star -o outputs/delays.pptx
```

`--delays` は表示期間にかかわらず原本の全工程を分析し、末尾に8件ずつ編集可能な表を追加します。元の予定は変更しません。進捗率を含む `--status` が必要です。基準日は `--today` で指定し、省略時は生成日の本日線を表示します。基準日より後の実績はエラーになります。

| 判定 | 計算方法（暦日） |
|---|---|
| 完了遅延 | 進捗100%で実績終了日が予定最終日より後の場合、その差。実績終了日がなければ判定を保留 |
| 期限超過 | 進捗0%以上100%未満で予定最終日を過ぎた場合、基準日までの超過日数 |
| 後続影響 | 前工程の終了が後続工程の予定開始に間に合わない場合、開始を繰り下げ、元の所要日数を保った終了日またはマイルストーン日を試算 |

`after` と開始日省略による順序をたどります。複数の前工程では最も遅い終了を使用します。開始日を明記した独立工程には波及しません。`until` と終了日指定は当初の所要日数の計算に使用します。

未完了の遅れは基準日までの分だけを反映します。実績、正の進捗率、active、done があれば着手済みとして上流の影響を引き継ぎません。進捗未報告の工程は直接の遅延判定から除外し、着手記録がなければ後続影響の試算には含めます。休日や残作業量は考慮しません。

## 進捗率と予定・実績の比較

[Mermaid 原本](../examples/year.mmd) の工程 ID に [実績 JSON](../examples/status.json) を対応させます。毎回の報告では実績ファイルだけを更新できます。

```sh
pptx-forge import-gantt examples/year.mmd --start-month 2027-04 --status examples/status.json --today 2027-09-12 --milestone star -o outputs/report.pptx
```

```json
{"make":{"progress":65,"actual":{"start":"2027-08-03","end":"2027-09-12"}}}
```

- `progress` は工程全体の進捗率（0〜100）。未指定は空欄です。経過日数から推定せず、全ページで同じ報告値を表示します。
- `actual` は開始日と終了日を含みます。作業中は確認済みの最終日を end に指定します。進捗率と実績期間は片方だけでも指定できます。工程には固定 ID を付けてください。未定義 ID とマイルストーン ID はエラーになります。
- 実績があるページでは上段の青が予定、下段の緑が実績です。予定と実績を別々に切り出すので、予定終了後も実績が続く月は残ります。
- `--today` 単独なら実行環境の当日、日付付きならその日の中央に赤線を表示します。期間外では非表示です。保存した資料の基準日は固定です。
- 単一期間の変換でも利用できます。直接設計 JSON を書く場合は gantt に `today`（YYYY-MM-DD）、tasks の各工程に `progress` と `actual` を指定できます。

## 年間・四半期・月間の一括出力

[年間の作例](../examples/year.mmd) を使って、任意の開始年月から12か月を1つの PPTX にまとめます。

```sh
pptx-forge import-gantt examples/year.mmd --start-month 2027-04 --milestone star -o outputs/annual.pptx
```

- 2027年4月から2028年3月まで、年間（月ごと）、第1〜第4四半期（2週ごと）、各月（3日ごと）の順に出力します。棒と記号は日単位です。
- 開始月から3か月が第1四半期です。10月始まりなら `--start-month 2027-10` とします。原本の日程は移動しません。
- 工程も記号もない期間は省略します。16行以上は期間ごとに改ページします。全期間に予定がなければエラーになります。
- `--start`、`--end`、`--unit` とは併用できません。出力を .json にすると各図の目盛り間隔を `tick_step`（日・週単位の正の整数）で編集できます。

## Mermaid から工程表を作る

[作例](../examples/gantt.mmd) を UTF-8 で保存し、表示する期間を指定します。入力は gantt 本文または単独の mermaid コードブロックです。

```sh
pptx-forge import-gantt examples/gantt.mmd --start 2027-04-01 --end 2027-05-31 --milestone star --deadline triangle -o outputs/plan.pptx
```

出力を `-o outputs/plan.json` に変えると、指定期間分の設計 JSON を保存できます。別の期間を作るときは元の Mermaid を再利用してください。

| 指定 | 動作 |
|---|---|
| `--start` と `--end` | 両端を含む。片方だけでも可。全工程の依存関係を解決後、範囲外の行を除き、棒を範囲内に切り詰める |
| `--unit` | 11日以内は day、77日以内は week、それ以上は month。手動指定も可。端の短い週・月では目盛りの文字が入らない場合に省略 |
| `--milestone` と `--deadline` | star、triangle、diamond、circle、square から選択。締め切りはこの変換で `crit, milestone` と定義 |
| 16行以上 | 15行ごとに同じ期間で改ページ |

[Mermaid Gantt 構文](https://mermaid.js.org/syntax/gantt.html) のうち日単位に対応します。日付は YYYY-MM-DD。期間は `5d`、`2w`、終了境界の日付、または `until ID`。4月1日から4月3日までの3日間は `2027-04-01, 3d` または `2027-04-01, 2027-04-04` と書きます。

開始は日付、先に定義した ID を使う `after a b`（遅い方の終了時点）、または期間だけの行なら直前の終了時点です。milestone は期間の中点の日に置くため、日付を固定するときは `0d` を使います。

section は工程名に付け、done、active、crit は棒の色に反映します。axisFormat、tickInterval、todayMarker、weekday は描画に使いません。休日除外、時刻、未定義 ID 参照には対応していません。

## ガントチャート

[ガントチャートの作例](../examples/gantt.json) の `tasks` を書き換えると、工程名、期間の棒、記号を日付から配置します。PowerPoint の標準図形を工程ごとにグループ化し、全体を1つのグループにまとめます。

```sh
pptx-forge build examples/gantt.json -o outputs/gantt.pptx
```

次の例は `slides[].objects` に入れる1要素です。

```json
{
  "type": "gantt", "id": "plan", "box": [16, 30, 306, 100],
  "unit": "week", "legend": true,
  "symbols": {"milestone": "star", "deadline": "triangle"},
  "tasks": [
    {"id":"design","name":"設計","start":"2027-04-01","end":"2027-04-14",
     "markers":[{"kind":"deadline","date":"2027-04-14"}]},
    {"id":"review","name":"審査会",
     "markers":[{"kind":"milestone","date":"2027-04-19","symbol":"diamond"}]}
  ]
}
```

| 設定 | 動作 |
|---|---|
| `unit` | ガント内は日 `day`、週 `week`（既定）、月 `month`。資料の最上位にある長さの単位とは独立 |
| `start`・`end` | YYYY-MM-DD。両端を含む。省略時は全工程と記号から決定。週は開始日から7日ごと、月は暦月ごとに表示し、省略した終了日は週末または月末まで広げる |
| `tasks` | 上から順に配置。`name`、安定した識別用の `id`（省略時は行番号）、期間、棒の `color`、`markers`。期間なしで記号だけの行も可 |
| `symbols` | `milestone` は既定でひし形、`deadline` は三角。候補は `triangle`（▲）、`star`（★）、`diamond`（◆）、`circle`（●）、`square`（■） |
| `markers` | 各記号に `date` と `kind`（既定は milestone）。個別の `symbol` と `color` が優先。指定日の中央に配置 |

- `legend: true` で表示期間と使用中の記号の凡例を生成します。既定は false。工程名の列幅は `label_width`、記号の大きさは `marker_size`（既定6mm）。寸法は資料の長さ単位で指定します。
- `font`、`font_pt`（既定14pt）を指定できます。目盛りや行の幅・高さが不足する場合や同一行の記号が重なる場合は、表示単位や期間、行分けを調整してください。長い工程名はプレビューで確認します。
- 再生成用の日付は設計 JSON に保存してください。既存 PPTX の修正時は `plan.task.design.bar`、`plan.task.design.marker.1` などの追跡 ID で個別に編集できます。逆変換時は標準図形の状態で取り出します。
