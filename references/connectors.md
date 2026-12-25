# 移動に追従する直線

既定は独立線です。矢印の折れ位置を手動調整する場合は従来の points を使います。両端が図形に追従する直線だけ connect を指定します。

```json
{
  "type": "route",
  "id": "to-test",
  "connect": [
    {"id": "prep", "side": "right"},
    {"id": "test", "side": "left"}
  ],
  "stroke": "15599C",
  "line_pt": 2.5,
  "end": "triangle"
}
```

[作例全体](../examples/connectors.json) の試料調製から測定へ向かう矢印です。先頭が始点、次が終点です。start と end は矢印の形を指定します。

## 対応範囲

| 対象 | 指定できる方向（DrawingML `cxnLst` 番号） |
|---|---|
| rect、square、round_rect、textbox、diamond | top（0）、left（1）、bottom（2）、right（3） |
| ellipse、circle | top（0）、left（2）、bottom（4）、right（6） |
| cylinder（`can`） | top（1）、left（2）、bottom（3）、right（4） |
| hexagon | right（0）、bottom_right（1）、bottom_left（2）、left（3）、top_left（4）、top_right（5） |
| parallelogram | top（0）、right（2）、bottom（4）、left（5） |
| triangle | top（0）、left（1）、bottom_left（2）、bottom（3）、bottom_right（4）、right（5） |
| star（`star5`）、自由図形、グループそのもの、画像、表、グラフ | 接続先としては未対応 |

- `hexagon` は DrawingML の `presetShapeDefinitions.xml` 上、6頂点（0〜5）のみが接続点として定義されており、上辺・下辺中央の接続点が存在しないため `top_left` / `top_right` / `bottom_left` / `bottom_right` を明示指定します。
- `parallelogram` の `left` / `right` は斜辺中点（`±min(w, h)/8`）、`triangle` の `left` / `right` は斜辺中点（`±w/4`）に配置されます。
- 線と両端の図形を同一スライドの同じ親に置きます。最上位でも入れ子グループ内でも使えます。JSONの前後どちらにある図形も指定できます。重なり順は配列順です。
- points との併用、片端だけの接着、自己接続、長さゼロ、階層をまたぐ接続は拒否します。障害物回避や折れ曲がりの自動調整は行いません。
- 接続点は [DrawingML の図形定義](https://raw.githubusercontent.com/apache/poi/trunk/poi/src/main/resources/org/apache/poi/sl/draw/geom/presetShapeDefinitions.xml) の cxnLst 順です。p:cxnSp 内の a:stCxn と a:endCxn に図形番号と接続点番号を記録します。
- [sync](sync.md) の connections に両端の shape_id と index が入ります。patch は接続先図形の move_mm や box_mm に合わせて直線を再計算します。接着線自体の座標指定は拒否します。回転・反転された接続先や外部作成の未対応コネクタは移動時に停止する場合があります。

## `routing` 種別とカギ線・曲線コネクタ

`connect` を指定した `route` は、`routing` で `"straight"`（既定）・`"bent"`・`"curved"` を選べます。独立線（`points`）は引き続き既定で、`points` に `"straight"` 以外の `routing` は指定できません。

| `routing` | DrawingML プリセット | 用途 |
|---|---|---|
| `straight`（既定） | `straightConnector1` | 直線コネクタ（既存互換） |
| `bent` | `bentConnector3` | 3区間カギ線コネクタ（`adj1` で折れ位置指定） |
| `curved` | `curvedConnector3` | 3区間曲線コネクタ（`adj1` で曲率中心指定） |

- 上下方向（`top` / `bottom` / `top_left` 等）から出る `bent` / `curved` は、DrawingML の仕様に合わせて `rot=5400000`（90度回転）と幅・高さ入替の `xfrm_bounds` を計算します。
- **現状の制約**：`drawing.py` の `route()` は `connect` 指定時の `"routing": "straight"|"bent"|"curved"` に対応済みです（独立線 `points` が既定）。`patch` の `refresh_connections()` が回転付き `bentConnector3` / `curvedConnector3` を再計算する対応は Wave 2 で実装予定です。

## Windows 版 PowerPoint 実機試験

ZIP を展開し、README.md のある場所で Windows PowerShell を開きます。Python 3.11 以上とデスクトップ版 PowerPoint が必要です。

```powershell
.\scripts\check_connectors.ps1
```

1. スクリプトは架空の作例を生成し、PowerPoint で中央の楕円を下へ24mm移動します。利用者の資料は開きません。
2. 接着先と直線の高さを移動前・移動後・別名保存して再度開いた後に検査します。高さの許容差は1ptです。
3. 表示された outputs 内の診断フォルダーで check.log と after.png を確認します。FAIL の場合は段階、例外、Office の版を記録します。実行ポリシーで起動できない場合は以下の手動試験を使います。

### 手動試験

1. 下の CLI 手順で生成した outputs/demo/before.pptx を開き、グループ内の「測定」だけを選択します。グループ解除は不要です。
2. 下へ2.4cm移動し、左右の矢印が両側の図形につながっていることを確認します。比較用の after.pptx は CLI が生成した結果です。
3. 別名保存して再度開き、楕円を左右に動かして接着が残っていることを確認します。別資料へのコピー時も同様に確認します。

### CLI で同じ変更を再現

```powershell
$env:PYTHONPATH = "src"
py -3 -m pptx_forge build examples/connectors.json --no-profile -o outputs/demo/before.pptx
py -3 -m pptx_forge sync outputs/demo/before.pptx -o outputs/demo/live.json
py -3 -m pptx_forge patch outputs/demo/before.pptx --snapshot outputs/demo/live.json --changes examples/move-test.json -o outputs/demo/after.pptx
```

期待する差分は test、to-test、to-report の3件です。両矢印の測定側の端点は上から86mmから110mmへ移ります。
