# グラフ・表・画像の入力

**提出用には生成したPPTXだけを渡す。** グラフごとに必要なデータだけを含むExcelブックを生成する。表はPowerPoint標準表であり、グラフの元データを変更しても隣の表は自動更新されない。

## 1. ソースから実行

Python 3.11以上で展開先のルートから実行する。下記の出力先が既に存在する場合は別名にする。既存ファイルへの書き込みは拒否する。

```powershell
$env:PYTHONPATH = (Resolve-Path .\src).Path
py -3 -m pptx_forge build examples\research.json -o outputs\research.pptx
py -3 -m pptx_forge build examples\combo.json -o outputs\combo.pptx
py -3 -m pptx_forge review examples\research.json -o outputs\trial --renderer powerpoint
```

[散布図と表](../examples/research.json) は同じ [CSV](../examples/research.csv) から取得する。[複合グラフ](../examples/combo.json) はJSON内の値を使う。

## 2. データと書式

chart と table はスライド直下に置く。図形と同じ id、name、box を使う。入力は次のどちらかを選ぶ。

| 形式 | 契約 |
|---|---|
| rows | 1行目は一意な文字列見出し。2行目からデータ。columns を省略すると全列を使用 |
| source | 設計JSONからの相対パスまたは絶対パス。**使用する列を columns に順番どおり列挙する**。全データ行が対象。提出しない行は入力前に取り除く |

- CSV・TSV・Markdown・JSONはUTF-8。Markdownは区切り行付きの単一の表。セル内の縦棒のエスケープや複数の表は未対応。JSONファイルは rows と同じ二次元配列。
- XLSXは先頭データ行を見出しとする単純な矩形表を想定。見出しセルが省略された列も後続行に値があれば読み取る。columns で選択する列には一意の見出しが必要。複数シートでは sheet にシート名を指定。セル書式・単位・日付表示は適用しない。数式は保存済みの計算結果を読むため、Excelで再計算・保存してから指定する。欠落値は補間しない。
- review は選択結果を履歴の spec.json に展開し、画像を同じ版に複製する。過去の版は原データを変更・移動しても再生成できる。元ファイルの更新を反映する際は元の入力JSONで再実行する。
- 画像のトリミングは元画像をすべて保存する。隠した部分も復元可能なので、機密部分を含む元画像は使用しない。

### chart

グラフは1つにつき1つの Excel ブックを埋め込みます。PowerPoint の「データの編集」で開くためのブックです。元の Excel ファイルとの同期や既存グラフの書式抽出には対応しません。

#### グラフの種類とデータ列

第1行に見出しを指定します。カテゴリ型は第1列が項目名、残りが数値系列です。

| kind | 入力 |
|---|---|
| `line`（既定）、`radar` | 折れ線、レーダー。カテゴリ型 |
| `column`、`bar`、`area` | 縦棒、横棒、面。先頭に `stacked_` で積み上げ、`percent_stacked_` で100%積み上げ |
| `pie`、`doughnut` | 円は1系列、ドーナツは1系列以上。各系列は非負で合計が正 |
| `scatter`、`bubble` | 散布図は数値Xと1列以上のY。バブルは数値X、Y、正のサイズの3列 |
| `stock` | 日付、高値、安値、終値。始値を含める場合は日付の次に挿入。入力順に並ぶ |
| `contour`、`surface` | 等高線、3D曲面。行名に続けて2行×2系列以上の数値 |
| `combo` | カテゴリ型。下記の系列と軸の指定を参照 |

3D は `pie`、`line`、縦棒・横棒・面の各形式の末尾に `_3d` を付けます。例は `pie_3d`、`stacked_column_3d` です。

円グラフのオブジェクト例です。スライドの `objects` に配置してください。

```json
{"type":"chart","id":"share","kind":"pie","box":[20,25,290,140],"rows":[["地域","件数"],["北",32],["南",20],["西",48]],"data_labels":"percent"}
```

#### 拡張グラフ（ChartEx）

| kind | 入力 |
|---|---|
| `histogram` | 行名、観測値の2列。階級数 `bin_count` または階級幅 `bin_size` を指定可能。行名もブックに含まれる |
| `box_whisker` | 箱ひげ図。カテゴリ、測定値の順。測定値は複数列可。同じ群の観測値は同じカテゴリ名にする |
| `waterfall` | 項目名と増減額。合計として扱う行は `subtotals` に見出しを除いた0始まりの番号で指定。例は `[0,3]`。合計行には合計額そのものを入力 |
| `treemap`、`sunburst` | 左から親、子の順に階層を並べ、最後の列に正の数を指定。例は地域、製品、数量 |

**PowerPoint での描画と再編集は未検証です。** LibreOffice での確認では拡張5種類が空白、等高線と曲面が棒グラフになりました。これらの種類は PowerPoint で直接確認してください。[統合診断](windows.md) で全35種類の作例と入力 JSON を生成できます。

#### 系列、軸、書式

- `combo` は従来どおり `"line_series":["収率"]` で右軸の折れ線を指定できます。残りは左軸の縦棒です。別の組み合わせでは `line_series` を省き、全系列を `"series":{"件数":{"kind":"column"},"単価":{"kind":"line","axis":"right"}}` の形で指定します。種類は column、stacked_column、area、stacked_area、line。軸は left（既定）か right。主軸が必須です。
- `x_title`、`y_title`、`right_title` は軸名です。通常グラフでは `{"chem":"濃度 (10^{-3} mol·L^{-1})"}` のように `chem` 簡易記法で上下付き・斜体も指定できます（拡張グラフ ChartEx は文字列のみ）。数値軸には最小値・最大値・主目盛間隔を `y_min`、`y_max`、`y_major` で指定します。散布図・バブルのX軸は `x_`、複合グラフの右軸は `right_` に置き換えます。横棒の数値軸は `y_` です。通常形式の `log_y` は正の主系列を底10の対数表示にします。
- `data_labels` は true または `"value"` で値を表示。円・ドーナツでは `"percent"` で割合、`"both"` で両方を表示します。等高線・曲面は対象外です。
- `error_y` は `{"生産量":"標準偏差"}` のように非負の対称誤差列を指定します。column、stacked_column、line、scatter、area、combo が対象です。誤差列は系列から除きます。
- `colors` はRGB配列、`legend` は b / t / l / r / none、`gridlines` は真偽値、`font` と `font_pt` は文字書式です。曲面、等高線、階層グラフ、ウォーターフォールの塗りは Office 側の配色に従います。入力は先頭列を含めて最大256列です。

#### 散布図の曲線描画と独立X系列（`kind: "scatter"` 専用）

- `scatter_style` で描画形式を指定できます。値は `marker`（既定・点のみ）、`line`（直線のみ）、`line_marker`（直線＋点）、`smooth`（平滑線のみ）、`smooth_marker`（平滑線＋点）。共有Xモード・独立Xモードの両方で使えます。
- `line_pt`（0超〜100の有限数値、既定 `2.5`）と `dash`（`solid` 既定 / `dash` / `dot` / `dash_dot` / `lg_dash`）で線の太さと破線を指定できます。チャート直下と各系列の両方で指定でき、系列指定が優先されます。
- X値やデータ点数が異なる複数系列を重ねる場合は、トップレベルの `rows`/`source`/`sheet`/`columns`/`error_y` の代わりに `series` 配列を指定します。各系列で `rows` または `source`（排他）、`columns`（`source` 時必須、`error_y` なしで2列・ありで3列）、任意の `sheet`、`name`（省略時はY列見出し・一意）、`error_y`（誤差列名）、`style`、`color`、`line_pt`、`dash` を指定できます。
- 独立Xモードでは、同一 CSV/XLSX/`rows` 内で選択列がすべて空（`None` または空白文字のみ）の行を自動スキップします。片方だけ欠損している行はエラーになります。埋め込み `Data` シートには各系列を左から横並び配置し（合計256列・各系列1,048,576行上限）、`review` 時は各系列の `source` を `rows` に展開・凍結します。

```json
{
  "type": "chart", "id": "curve", "kind": "scatter", "box": [16, 62, 171, 101],
  "scatter_style": "smooth", "x_title": "温度 (℃)", "y_title": "収率 (%)",
  "series": [
    {"name": "触媒A（理論）", "rows": [["温度", "収率"], [20, 41], [45, 68], [80, 92], [100, 88]], "line_pt": 2.0, "dash": "dash"},
    {"name": "触媒B（実測）", "source": "catalyst_b.csv", "columns": ["temp", "yield", "sd"], "error_y": "sd", "style": "marker", "color": "#C86337"}
  ]
}
```

### table と image

表は既定では等幅列・等高行。先頭行を見出しにし、`header_fill`、`font`、`font_pt`、`align`、`valign`（`top`/`middle`/`bottom`）を指定できる。さらに以下の拡張項目に対応する（個別の罫線は生成後に PowerPoint 側で調整する）。

| 項目 | 指定方法 |
|---|---|
| `col_widths` | 列数と同じ長さの正の数値配列（比率または寸法）。表の `box` 幅に合わせて正規化し、`a:gridCol` に反映 |
| `col_align` | 列数と同じ長さの揃え配列（`left` / `center` / `right`）。数値列の右揃えなどに使用 |
| `merges` | 矩形セル結合の配列。各要素は `row`、`col`、任意の `row_span`（既定 1）、`col_span`（既定 1）。2セル以上かつ範囲内・非重複であること |
| `highlights` / `cell_styles` | 列・行・特定セルへの書式配列。対象を `row`（0始まり）または `col`（0始まり番号または見出し名）で指定し、`fill`、`bold`、`color`、`align`、`valign`、`font_pt`、`font` を適用。列指定時は `include_header: false` で見出し行を除外可能。`highlights` の後に `cell_styles` を適用 |

```json
{
  "id": "cmp", "type": "table", "box": [20, 30, 260, 90],
  "rows": [["項目", "案A", "案B"], ["コスト", "100", "80"], ["納期", "3ヶ月", "2ヶ月"]],
  "col_widths": [2, 1, 1],
  "col_align": ["left", "right", "right"],
  "highlights": [{"col": "案B", "fill": "E6F4F1", "bold": true, "include_header": false}],
  "cell_styles": [{"row": 1, "col": 2, "color": "006B65", "font_pt": 18}]
}
```

```json
{"id":"photo","type":"image","name":"実験写真","source":"photo.png","box":[20,30,120,80],"crop":[5,0,5,0],"alt_text":"実験装置の全体写真"}
```

PNG・JPEGをそのまま埋め込む。`alt_text` を指定すると代替テキスト（`p:cNvPr/@descr`）として出力され、`preflight` の代替テキスト検査にも対応する。ベクタ画像を扱う場合は、PNG/JPEG フォールバックの `source` に加えて `svg_source` に `.svg` ファイルを指定すると `asvg:svgBlip` 形式で埋め込める（UTF-8 正規化と `<!DOCTYPE` / `<?xml-stylesheet` / `<script` 拒否を実施。詳細は [有機分子構造・反応式の描画](chemistry.md)）。crop は左・上・右・下を百分率で指定。残った領域を box に合わせるため、縦横比が合う寸法を指定する。単体10,000,000バイト超で警告する。自動変換・圧縮はしない。画像の形式検査は簡易判定のみ。解像度や枚数を含めた負荷判定と承認付き軽量化は今後の対象。

## 3. Windowsで確認する項目

最初は架空のサンプルだけを使用する。デスクトップ版のPowerPointとExcelを用意し、元のCSVが存在しない場所にPPTXのみをコピーする。元データを参照できない別PCでの確認が望ましい。

| 試験 | 操作と合格条件 |
|---|---|
| G1 独立性 | research.pptx を開く。修復や外部データ更新要求なし。散布図を選んで「データの編集」。Data シートのA1:C5のみ。社内メモ列も EXCLUDED も存在しない |
| G2 数値変更 | C4を89から70に変更。80℃の緑のマーカーだけが下がる。右側の表は独立して89のまま。別名保存して再起動し、70が残る |
| G3 複合グラフ | combo.pptx は棒が左軸、折れ線が右軸。D4を1.2から2.4に変更。試料Cの誤差棒だけが上下に伸びる。再保存後も確認 |
| T1 標準表 | research.pptx の右側でセルの文字変更、行の追加、幅変更が可能。グラフに影響しない |
| I1 画像 | 自分のPNG/JPEGを上例で生成し元画像のない場所で開く。トリミングを解除すると左右が復元される。別の注釈を動かしても画像は動かない |

## 4. 再現・修正箇所

| 症状 | 見る場所 |
|---|---|
| 表示されるがExcelが開かない | package.py の chart → package 関係とContent Types、chart.py の externalData、data.py の workbook |
| データ編集時だけ値や誤差が変わらない | chart.py の reference、系列・誤差列の位置、Dataシートとキャッシュの一致 |
| 表または画像が消える | drawing.py の frame / image、表の graphicData URI、画像の r:embed とスライドの参照 |
| データ抽出が違う | data.py の select / read_excel、cli.py の snapshot。再現時に新しい履歴を作り、選択行列と元データを照合 |

記録するのは試験ID、Officeビルド、修復の有無、期待値と実測値、別名保存後の結果。旧版からの診断手順は [Windows連携仕様](windows.md) を参照。PowerPoint上の手修正をJSONへ逆同期する機能は未実装。
