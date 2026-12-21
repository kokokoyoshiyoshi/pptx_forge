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

[散布図と表](../examples/research.json) は同じ [CSV](../examples/research.csv) から取得する。[複合グラフ](../examples/combo.json) はJSON内の値を使う。単体のグラフをコピーする場合は生成後のPPTXに対し `copy outputs\research.pptx --id plot` を指定する。これはクリップボードを置換する。貼り付け後のExcel編集はWindowsで確認が必要。

## 2. データと書式

chart と table はスライド直下に置く。図形と同じ id、name、box を使う。入力は次のどちらかを選ぶ。

| 形式 | 契約 |
|---|---|
| rows | 1行目は一意な文字列見出し。2行目からデータ。columns を省略すると全列を使用 |
| source | 設計JSONからの相対パスまたは絶対パス。**使用する列を columns に順番どおり列挙する**。全データ行が対象。提出しない行は入力前に取り除く |

- CSV・TSV・Markdown・JSONはUTF-8。Markdownは区切り行付きの単一の表。セル内の縦棒のエスケープや複数の表は未対応。JSONファイルは rows と同じ二次元配列。
- XLSXは先頭データ行を見出しとする単純な矩形表を想定。複数シートでは sheet にシート名を指定。セル書式・単位・日付表示は適用しない。数式は保存済みの計算結果を読むため、Excelで再計算・保存してから指定する。欠落値は補間しない。
- review は選択結果を履歴の spec.json に展開し、画像を同じ版に複製する。過去の版は原データを変更・移動しても再生成できる。元ファイルの更新を反映する際は元の入力JSONで再実行する。
- 画像のトリミングは元画像をすべて保存する。隠した部分も復元可能なので、機密部分を含む元画像は使用しない。

### chart

| 項目 | 動作 |
|---|---|
| kind | scatter は数値Xの散布図。line（既定）、column、bar、stacked_column、stacked_bar は第1列をカテゴリにする |
| combo | 左軸が縦棒。line_series に指定した系列名の配列だけ右軸の折れ線にする。両側に最低1系列が必要 |
| error_y | 例 `{"生産量":"標準偏差"}`。非負の値を対称な上下誤差として参照。誤差列は凡例・系列から除く。横棒は対象外 |
| 軸 | x_title、y_title、複合グラフの right_title。log_y は主値軸を底10の対数にする。主系列にゼロ・負値があれば停止 |
| 書式 | colors にRGBの配列。legend は b / t / l / r / none、gridlines は真偽値。font と font_pt はグラフ全体の既定文字書式 |

X列に続いて系列と誤差列を合わせて最大255列。カスタム誤差の上下別指定、X誤差、任意の系列の軸切替、軸範囲や目盛りの指定、既存グラフからの書式抽出は未対応。

### table と image

表は等幅列・等高行。先頭行を見出しにし、header_fill、font、font_pt、align を指定できる。セル結合や個別の罫線は生成後にPowerPoint側で調整する。

```json
{"id":"photo","type":"image","name":"実験写真","source":"photo.png","box":[20,30,120,80],"crop":[5,0,5,0]}
```

PNG・JPEGをそのまま埋め込む。crop は左・上・右・下を百分率で指定。残った領域を box に合わせるため、縦横比が合う寸法を指定する。単体10,000,000バイト超で警告する。自動変換・圧縮はしない。画像の形式検査は簡易判定のみ。解像度や枚数を含めた負荷判定と承認付き軽量化は今後の対象。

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
