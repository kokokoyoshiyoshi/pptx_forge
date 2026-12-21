# 手動編集を残して部分修正する

**最新版の PPTX と同期 JSON を対にして使います。** PPTX に保存された図形・テーマ・グラフ・ノートを引き継ぎます。古い設計 JSON からの再生成は手動変更を失うため避けてください。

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

配列の各要素に slide（現在の表示順、1始まり）と id（生成時の識別子）を指定します。折れ線の各直線には segment（1始まり）も指定します。同一図形への操作は1要素にまとめます。座標はグループの内外ともスライド左上基準の mm です。

| 項目 | 内容 |
|---|---|
| move_mm | [右へ, 下へ]。負数可。グループ全体、表、画像も対象 |
| box_mm | [左, 上, 幅, 高さ]。グループ・画像・グラフも対応。表は移動のみ |
| points_mm | [[始点X, 始点Y], [終点X, 終点Y]]。独立直線の向きも変更可能。隣接線は自動追従しません |
| name | 選択ウィンドウの表示名 |
| text / font_pt | 文字列 / 明示文字サイズ。文字置換は各段落が単一ランで段落数が同じ場合のみ。フィールド・段落内改行は対象外 |

例として2枚目のグラフを拡大します。配置と周囲の衝突はプレビューで確認します。

```json
[{"slide":2,"id":"plot","box_mm":[20,68,296,103]}]
```

生成時の ID がない図形は、現在のスライド、数値 ID と表示名を利用者が確認した上で指定できます。

```json
[{"slide":1,"shape_id":42,"expected_name":"注釈","move_mm":[0.5,0]}]
```

## 同期範囲と復旧

- live.json は部分修正用の現況データです。build 用の spec.json への完全な逆変換は行いません。slides の objects は背面順に親子を展開し、parent が親の識別子です。前回版の指定は任意です。
- 同一資料の版間で slide_id と追跡 ID・区間を比較します。追跡 ID がない場合の数値 ID は対応候補です。コピー、ID変更、別資料への貼り付けでは追加・削除として現れる場合があります。重複した対象の自動修正は停止します。
- font_pt はランごとの明示値、format_hash は直接指定の書式などの変化を検出します。継承後の見た目は判定しません。changed_parts は内部部品の差です。表のセル、グラフのデータ、未知要素は内容を再構成せず保持します。再保存だけでも差が出る場合があります。
- 座標操作は1要素につき1種類です。回転した図形や回転グループ内、配置情報のない図形は座標変更できません。親と子の座標を変える場合は別の版に分け、毎回同期します。矢印の向きは始終点を逆にします。
- SHA-256 が異なる場合は最新版で sync をやり直し、修正対象を再確認します。出力先が存在する場合は新しい版名を指定します。patch は全件の検証後に別名で保存し、表示確認は preview で行います。レビュー履歴は自動採番されないため、版ごとに保存先を分けます。
