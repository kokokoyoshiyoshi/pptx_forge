# 手動編集を残して部分修正する

**最新版の PPTX と同期 JSON を対にして使います。** PPTX に保存された図形・テーマ・グラフ・ノートを引き継ぎます。古い設計 JSON からの再生成は手動変更を失うため避けてください。

## 逆変換と再生成

`reverse` は既存の PPTX を新規フォルダーに展開し、編集用の `spec.json` と再生成に必要な部品を保存します。元の PPTX を移動した後も、フォルダー一式から再生成できます。

```sh
pptx-forge reverse existing.pptx -o outputs/extracted
pptx-forge validate outputs/extracted/spec.json
pptx-forge build outputs/extracted/spec.json -o outputs/revised.pptx
```

| 出力 | 内容 |
|---|---|
| `spec.json` | ページ順、図形・文字・位置、表とグラフの値、レイアウト、参照先、部品一覧 |
| `parts/` | 元のスライド、テーマ、マスター、ノート、参照情報などの XML および関連部品 |
| `images/`・`media/`・`charts/` | 元の画像、動画・音声、グラフ用の埋め込み Excel |
| `attachments/`・`notes/` | 埋め込みファイル、対応する OLE の中身、ページ別の発表者ノート本文 |
| `previews/`・`report.json` | 再生成版のページ別 PNG と、元資料との比較結果・抽出時の警告 |

該当するデータがある場合に各フォルダーを作成します。PowerPoint が保存した部品名と抽出先の対応は `parts`、抽出した OLE の中身はレポートの `unpacked` にあります。対応外の OLE は .bin のまま保存します。外部リンク先のファイルは取得しません。

### JSON の編集方法

1. `spec.json` の `slides` → `objects` で対象を探します。図形名や `shape_id` も使えます。
2. `text`、`name`、`box_mm`、`points_mm`、`table_cells`、`chart_cells` の必要な値を編集します。文字サイズを一律に指定する場合は `font_pt` を数値にします。編集条件は [変更指示](#変更指示-json) と共通です。
3. 混在書式の部分置換やページの複製には、最上位の `changes` に変更指示を入れます。並べ替えと同時に図形も修正する場合は、両方を `changes` にまとめます。
4. `validate` で確認し、`build` で新しい名前に保存します。Python では `from pptx_forge import reverse` で抽出し、`build` の `base_dir` に抽出フォルダーを指定します。

`pptx-forge-reverse-v1` は元の部品を使う専用形式です。`appearance` は直接指定された書式、`layouts` は元のレイアウトを確認するための項目です。テーマ・書式・SmartArt などは元の XML から復元します。元の書式を優先し、プロファイルの既定値は適用しません。

部品ファイルは抽出した状態で保管してください。グラフは `chart_cells` で更新するとブックにも反映されます。ノートのテキストと OLE から取り出した中身は閲覧用です。非表示ページや埋め込みデータも含むため、抽出フォルダーは元資料と同じ範囲で管理してください。

### 比較結果

抽出直後に未編集の JSON から一時的に再生成します。`changed_parts` は展開後の内容が異なる部品名、`changed_preview_pages` は同じ描画方法で出力した PNG ファイルが異なるページ番号です。空配列は一致、`null` は画像比較未実施を示します。

既定の `--renderer auto` は PowerPoint、LibreOffice の順で描画を試します。描画環境がなくても抽出と部品比較は行います。`--renderer none` で画像の生成と比較を省略できます。

## Python API

`pptx_forge` をインポートできる Python 環境で、手元の PPTX を直接操作できます。同期用 JSON の作成は不要です。

```python
from pptx_forge import Presentation

deck = Presentation("outputs/flow.pptx")
title = deck.find_shape(1, id="title")
plan = deck.plan([{"slide": 1, "id": title["id"], "text": "試料調製の手順"}])
print(plan.changes)

# 内容を確認してから保存する
report = plan.save_as("outputs/flow-revised.pptx")
```

- `deck.slides` はスライドごとの `objects` と `warnings` を返します。図形のテキストや座標は `sync` と同じ項目です。
- `find_shape` は1始まりのスライド番号と、完全一致する `id`、`name`、`shape_id`（整数）のいずれかを受け取ります。折れ線の区間には `id` と `segment` を指定します。
- 追跡 ID がない図形は、取得した `int(shape["shape_id"])` と `shape["name"]` を変更指示の `shape_id` と `expected_name` に指定します。
- `plan` は下記の変更指示と同じ形式の辞書のリストを検証します。`plan.changes` で構造の差分を確認でき、`save_as` は検証済みの内容を新しいファイルに保存します。見た目は [プレビュー](../README.md#プレビューと貼り付け) で確認できます。
- 対象なしは `ShapeNotFoundError`、候補が複数または ID が競合する場合は `AmbiguousShapeError`、原本が読み取り後に更新された場合は `SourceChangedError` が発生します。いずれも `ValueError` のサブクラスです。保存先が既にある場合は `FileExistsError` が発生します。

## Windows で試す

配布 ZIP を展開し、README.md のあるフォルダーで PowerShell を開きます。Python 3.11 以上を使います。以下は架空の作例です。latest.pptx はタイトルと混合条件をプログラムで修正した模擬版です。

1. 前回版との差を取得します。

```powershell
$env:PYTHONPATH = "src"
py -3 -m pptx_forge build examples/flow.json --no-profile -o outputs/sync/base.pptx
py -3 -m pptx_forge sync outputs/sync/base.pptx -o outputs/sync/base.json
'[{"slide":1,"id":"title","text":"試料調製の手順","font_pt":26},{"slide":1,"id":"mix-info","move_mm":[0,3],"name":"混合時間"}]' | Set-Content -Encoding UTF8 outputs/sync/manual.json
py -3 -m pptx_forge patch outputs/sync/base.pptx --snapshot outputs/sync/base.json --changes outputs/sync/manual.json -o outputs/sync/latest.pptx
py -3 -m pptx_forge sync outputs/sync/latest.pptx --previous outputs/sync/base.pptx -o outputs/check/live.json
```

2. live.json の changes を確認します。タイトルが「試料調製の手順」26pt、混合条件が下へ3mm移動し、名前が「混合時間」になっています。
3. [変更指示](../examples/changes.json) を適用します。

```powershell
py -3 -m pptx_forge patch outputs/sync/latest.pptx --snapshot outputs/check/live.json --changes examples/changes.json -o outputs/check/revised.pptx
```

4. 変更後の状態とプレビューを保存します。

```powershell
py -3 -m pptx_forge sync outputs/check/revised.pptx --previous outputs/sync/latest.pptx -o outputs/check/revised.json
py -3 -m pptx_forge preview outputs/check/revised.pptx --renderer powerpoint -o outputs/check/preview
```

5. PowerPoint で開きます。修復警告がなく、手順2の変更が残り、最初の矢印の縦線が右へ5mm、加熱条件が下へ3mm、冷却条件が「室温まで自然放冷」になれば成功です。線は3本とも個別に選択できることを確認してください。

## 実機での再保存試験

1. outputs/sync/base.pptx を PowerPoint で開き、タイトルの文字サイズだけを変更して outputs/manual.pptx に別名保存します。
2. 作例の生成は省き、手順1の最後の sync 以降で latest.pptx のパスを outputs/manual.pptx に、outputs/check を outputs/check2 に置き換えます。
3. sync 後に warnings と changes を確認します。PowerPoint の再保存で追跡 ID が落ちたら対象を確認するまで停止します。
4. patch 後に閉じて再度開き、タイトルの変更、線の向き、文字切れ、グループの選択と移動を確認します。
5. 不具合は Windows と Office のバージョン、対象ページ、操作、変更前後、エラーを記録します。資料本文を含む JSON もローカル管理してください。

## 変更指示 JSON

### スライドの複製・並べ替え・任意位置挿入

2ページの資料を「元の2ページ目 → 元の1ページ目 → 2ページ目の複製」の順にし、複製先だけタイトルを変更する例です。`Presentation.plan` と CLI の `patch --changes` で同じ配列を使います。

```json
[
  {"slide_order":[2,1,2]},
  {"slide":3,"id":"title","text":"補足資料"}
]
```

任意位置へ新規の空白または指定レイアウトのスライドを挿入する場合は、`insert_slides`（または `slide_order` 内の `{"new":true,"layout":...}`）を使います。

```json
[
  {"insert_slides":[{"position":1,"layout":"白紙"},{"position":3,"layout":2}]},
  {"slide":1,"add_object":{"id":"cover-note","type":"sticky","box_mm":[20,30,80,35],"text":"会議メモ"}}
]
```

- `slide_order` は先頭の要素に単独で1回指定します。元のページ番号を1始まりですべて含めてください。初出は元のスライド、同じ番号の2回目以降はそれぞれ独立した複製です。`{"new":true}`（任意の `layout` 番号・名前付き）を混在させると、その位置に新規スライドを挿入します。
- `insert_slides` は先頭（`slide_order` と併用する場合はその直後）に単独で1回指定します。各要素は `position`（1始まりの挿入位置、配列順に適用）と任意の `layout`（省略時は空白または唯一のレイアウト）を受け付けます。
- 複製・挿入は図形編集の前に行います。後続の `slide` は反映後のページ番号です。差分の `slide_order`・`slide_copy`・`slide_insert` には内部のスライド ID が表示されます。
- 複製先は元のレイアウトと画像を参照し、ノート・グラフ・埋め込みブックは個別に持ちます。他ページへのリンクは元のリンク先を保ちます。コメント付きページの複製は対象外です。
- セクション（`p14:sectionLst`）の整合を保ち、`insert_slides` は挿入位置のセクションへ、`slide_order` の増分は最後のセクションへ組み込みます。既存のノート・グラフ・リレーションは壊しません。

### 図形の追加・削除・書式変更・編集

図形ごとに slide（編集時の表示順、1始まり）と id（生成時の識別子）を指定します。折れ線の各直線には segment（1始まり）も指定します。同一図形への操作は1要素にまとめます。座標はグループの内外ともスライド左上基準の mm です。

| 項目 | 内容 |
|---|---|
| add_object | 既存スライドへ編集可能な新規図形を追加（標準図形・`textbox`・`sticky` 付箋カード）。一意な `p:cNvPr/@id` と追跡 ID を付与し、`a:noAutofit` とスライド領域内を検証。`slide` と `add_object` のみ単独指定 |
| remove | `true` で既存図形を削除（`remove` は他の編集項目と併用不可）。接着コネクタ（`a:stCxn` / `a:endCxn`）が残る場合は既定でエラー拒否し、同時削除または `"remove_connections": true` で連動削除 |
| fill | 塗り色の変更（標準図形・文字枠）。`RRGGBB` / `#RRGGBB` / `theme:*` / `none`。図形高さ・文字サイズは自動変更しない |
| stroke / line_pt | 線色（`RRGGBB` / `#RRGGBB` / `theme:*` / `none`）と線幅（pt）。図形・線・画像が対象。矢印形状や図形高さ・文字サイズは保持 |
| move_mm | [右へ, 下へ]。負数可。グループ全体、表、画像も対象 |
| box_mm | [左, 上, 幅, 高さ]。グループ・画像・グラフも対応。表は移動のみ |
| points_mm | [[始点X, 始点Y], [終点X, 終点Y]]。独立直線の向きも変更可能。隣接線は自動追従しません |
| name | 選択ウィンドウの表示名 |
| text | 図形の全文を指定。各段落が単一ランで段落数が同じ場合に使用 |
| replace_text | `{"from":"置換前","to":"置換後"}`。同じ段落内なら太字や色などの書式ランをまたぐ文字列も指定可能 |
| font_pt | 図形内の各ランの明示文字サイズ |
| table_cells | 表の左上を A1 としたセル番地と新しい値 |
| chart_cells | グラフが参照する埋め込み Excel のセル番地と新しい値 |

付箋カードを追加し、既存図形の色変更と不要図形の削除をまとめて行う例です。

```json
[
  {"slide":1,"add_object":{"id":"memo-1","type":"sticky","box_mm":[220,120,90,35],"text":"次回確認事項","fill":"yellow"}},
  {"slide":1,"id":"mix-body","fill":"theme:accent2","stroke":"15599C","line_pt":2},
  {"slide":1,"id":"old-box","remove":true,"remove_connections":true}
]
```

- `add_object` には `id`、`type`（標準図形プリセット・`textbox`・`sticky`）、`box_mm`（または `box`）が必須です。`text`・`paragraphs`・`fill`・`stroke`・`line_pt`・`font`・`font_pt`・`color`・`bold`・`align`・`valign`・`role`・`name` を指定できます（`paragraphs` 内の `link` は未対応）。`sticky` は丸角図形に付箋既定色（`yellow`/`blue`/`green`/`pink`/`purple`/`orange`/`gray` または RGB・`theme:*`）を適用します。
- 接着コネクタ（`straightConnector1`・`line`・`bentConnector3`・`curvedConnector3`）は接続先図形の移動時に自動再計算されます。上下方向発進の90度回転付き `bentConnector3` / `curvedConnector3` も `connections.connector_geometry()` で座標・反転・回転・`adj1` を安全に追従更新します。

混在書式の図形で「100秒」を「2分30秒」に変更します。

```json
[{"slide":1,"id":"label","replace_text":{"from":"100秒","to":"2分30秒"}}]
```

`from` は図形内で完全一致が1箇所の空でない文字列を指定します。`to` を空文字列にすると一致箇所を削除します。置換後の文字は一致の先頭文字の書式を引き継ぎ、前後の文字はそれぞれ元の書式を保ちます。

`replace_text` と `text` は併用できません。`replace_text` の指定文字列に改行は使えません。フィールド・段落内改行を含む図形は文字編集の対象外です。

例として2枚目のグラフを拡大します。配置と周囲の衝突はプレビューで確認します。

```json
[{"slide":2,"id":"plot","box_mm":[20,68,296,103]}]
```

生成時の ID がない図形は、現在のスライド、数値 ID と表示名を利用者が確認した上で指定できます。

```json
[{"slide":1,"shape_id":42,"expected_name":"注釈","move_mm":[0.5,0]}]
```

## 表・グラフのデータ更新

[散布図と表の作例](../examples/research.json)で、表の見出しとグラフの系列名を「試料A」に、最初の測定値を 34.5 に変更します。Python の `plan` と CLI の `patch --changes` で同じ配列を使えます。

```json
[
  {"slide":1,"id":"results","table_cells":{"B1":"試料A","B2":34.5}},
  {"slide":1,"id":"plot","chart_cells":{"B1":"試料A","B2":34.5}}
]
```

1. `sync` または `find_shape` で `table_cells` と `chart_cells` の番地・現在値を確認します。表とグラフはそれぞれ変更対象に指定します。
2. 更新するセルだけを大文字の番地で指定します。表の値は文字列または数値です。書式が混在するセルの部分置換には `"B2":{"replace_text":{"from":"32","to":"34.5"}}` を使えます。
3. グラフの項目名や系列名には文字列、数値には JSON の数値を指定します。同じセルを参照する全系列や誤差範囲と埋め込み XLSX を一緒に更新します。
4. 差分を確認して別名保存し、PowerPoint の「データの編集」で変更後の値を確認します。

表は既存の未結合セルが対象です。グラフは同一シート上の列方向の連続範囲と既存のデータ点に対応します。行・列・系列の増減、外部リンク、共有ブック、参照範囲内の数式は対象外です。指定外の参照セルでグラフとブックの値が異なる場合は保存を中止します。

## 同期範囲と復旧

- live.json は部分修正用の現況データです。build 用の spec.json への完全な逆変換は行いません。slides の objects は背面順に親子を展開し、parent が親の識別子です。前回版の指定は任意です。
- 会議後のコメント・付箋差分抽出：`inventory()` / `sync()` の各スライドに `comments`（`ppt/comments/*.xml`・スレッドコメントと `commentAuthors.xml` / `authors.xml` から抽出した `author`・`author_id`・`date`・`index`・`text`・`pos`・`pos_mm`）を収録します。`sync --previous` の `changes`（`diff()`）には新規追加図形・付箋の詳細付き `added`（`name`・`shape_id`・`type`・`text`・`box_mm` 等）と `comment_added` / `comment_removed` / `comment_changed` が入り、さらにトップレベルの `added_objects` に全スライド横断の追加図形一覧をまとめます。空欄付箋への追記は `changed`（`text` 差分）として検出されます。
- 同一資料の版間で slide_id と追跡 ID・区間を比較します。追跡 ID がない場合の数値 ID は対応候補です。コピー、ID変更、別資料への貼り付けでは追加・削除として現れる場合があります。重複した対象の自動修正は停止します。
- font_pt はランごとの明示値、format_hash は直接指定の書式などの変化を検出します。継承後の見た目は判定しません。changed_parts は内部部品の差です。未知要素は保持します。再保存だけでも差が出る場合があります。
- 座標操作は1要素につき1種類です。回転した図形や回転グループ内、配置情報のない図形は座標変更できません（ただし90度回転付き追従コネクタの移動再計算には対応します）。親と子の座標を変える場合は別の版に分け、毎回同期します。矢印の向きは始終点を逆にします。
- SHA-256 が異なる場合は最新版で sync をやり直し、修正対象を再確認します。出力先が存在する場合は新しい版名を指定します。patch は全件の検証後に別名で保存し、表示確認は preview で行います。レビュー履歴は自動採番されないため、版ごとに保存先を分けます。

## レイアウト操作

既存 PPTX から1ページを選んで、移動の計画と外接矩形の検査結果を取得します。AI も人も同じ JSON を使用します。保存は単発で、後から PowerPoint で自由に移動できます。

```sh
pptx-forge layout original.pptx --request layout.json --html comparison.html
pptx-forge layout original.pptx --request layout.json -o arranged.pptx
```

`layout.json` の例です。見出しを固定し、左側に4図を2列で配置し、右側には注釈を縦に並べます。

```json
{
  "slide": 1, "locked": ["title"],
  "operations": [
    {"action":"split","region":[15,35,308,140],"ratio":[65,35],"names":["left","right"],"gap_mm":8},
    {"action":"grid","region":"left","targets":["a","b","c","d"],"columns":2,"gap_mm":5},
    {"action":"stack","region":"right","targets":["note1","note2"],"direction":"vertical","gap_mm":4}
  ]
}
```

- `{"slide":1}` だけで現状を検査できます。`targets` は追跡 ID の配列です。追跡 ID がない場合は sync の shape_id を整数で指定します。対象は最上位図形・グループです。接続線・回転図形・座標不明などの除外対象は `skipped` に表示します。
- 座標は mm です。`region` は [左, 上, 幅, 高さ]、領域名、またはページ全体の `"slide"`。方向は horizontal（既定）または vertical です。
- `before` と `after` に重なり・領域外の候補を返します。HTML は外接矩形の比較です。グループ内部、実際の文字切れ、意図した重なりの判定はプレビューで確認します。重なりは警告扱い、領域外への移動や固定対象の変更は保存時までに停止します。

| action | 配置方法 |
|---|---|
| align | `edge` に left、center、right、top、middle、bottom。領域または先頭の図形を基準に揃える |
| distribute / stack | distribute は現在の順で空き幅を均等化。stack は指定順に gap_mm 間隔で配置。領域指定時は直交方向も領域の始点に揃える |
| split / grid | split は ratio 比で分割して names で命名。grid は columns 列の各区画の中央に指定順で配置。どちらも gap_mm を指定可 |
| move / swap | move は `move_mm:[右,下]` だけ相対移動。swap は2図形の左上の位置を交換 |
| match_size | 標準図形・文字枠で先頭図形に合わせる。`dimension` に width、height、both を明示したときだけ寸法を変更 |

Python からは `report = deck.layout(request)` で同じ計画を取得できます。`report["edits"]` が空でない場合に `deck.plan(report["edits"]).save_as("arranged.pptx")` で保存します。
