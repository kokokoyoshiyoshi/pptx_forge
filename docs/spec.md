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
| slides | ページ順の配列。各ページの `objects` は背面から前面へ配置 |
| box | 左端、上端、幅、高さの順。入れ子の子要素もスライド左上が原点。右と下が正方向 |

## 図形の種類

各要素にスライド内で一意の `id` と `type` を指定します。`name` は PowerPoint の選択ウィンドウに表示する名前です。省略すると ID を使います。

| type | 主な項目 |
|---|---|
| rect、round_rect、ellipse、diamond、cylinder、hexagon、parallelogram | `box`、`fill`、`stroke`、`line_pt`、`text` |
| textbox | `box` と `text`。独立した文字枠 |
| group | `children` に図形を指定。外接矩形は自動計算 |
| route | `points` の点列、または [connect による接着](connectors.md)。`start` と `end` は none、triangle、stealth、oval、diamond、arrow |
| freeform | [SVG 変換と自由図形](svg.md) の `commands` を参照 |

表・グラフ・画像は[データ入力の仕様](research.md)、既存の配置枠は[テンプレート](templates.md)を参照してください。

## 文字と配色

- `font` の既定値は Meiryo UI です。`font_pt` でサイズを直接指定できます。
- `role` の既定サイズは title が 24、statement が 20、heading が 18、body と caption が 16、note が 12 pt です。
- `bold` は真偽値、`align` は left、center、right から選びます。文字は折り返し、図形の高さとフォントサイズを固定します。
- 文字色は `color`、塗りは `fill`、線色は `stroke` です。6 桁の RGB や `theme:accent1` などのテーマ色を使います。塗りや線を消すには `none` を指定します。

## 編集後の扱い

`points` で指定した線は図形を移動しても元の位置に残ります。複数区間はグループ化され、個別に編集できます。図形の移動に合わせる場合は `connect` を指定します。

PowerPoint で編集した内容を残すには、最新版を [sync と patch](sync.md) で部分修正します。元の設計 JSON から再生成すると手動変更は引き継がれません。
