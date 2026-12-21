# SVG を編集可能な図形に変換する

[作例のSVG](../examples/tower.svg) を設計 JSON に変換し、通常の review で PPTX とプレビューを作ります。変換後は元 SVG を移動しても生成できます。依存パッケージの追加はありません。

## Windows で実行する

ZIP を展開して README.md と同じ場所で PowerShell を開きます。Python 3.11 以上を使います。

```powershell
$env:PYTHONPATH = "src"
py -3 -m pptx_forge import-svg examples/tower.svg -o outputs/tower.json
py -3 -m pptx_forge review outputs/tower.json --no-profile --renderer powerpoint -o outputs/tower
```

1. 初回は outputs/tower/history/v001/output.pptx を開きます。
2. 選択ウィンドウで process 内の tower を選び、塔と棚段が一緒に移動することを確認します。元に戻します。
3. pipes 内の feed を選び、端点をドラッグします。矢印が線の先端に残り、塔には接着していないことを確認します。
4. labels 内の feed-label の「原料」を「供給液」に変更します。背景は別の四角形です。文字枠の高さが変わらず、文字が切れないことを確認します。
5. 別名保存し、閉じて再度開きます。修復警告、文字位置、線の向き、グループ階層を確認します。手動編集後は [sync と patch](sync.md) を使います。

クリップボードへ送る場合は、作例なら次のコマンドを使い、PowerPoint で Ctrl+V を押します。

```powershell
py -3 -m pptx_forge copy outputs/tower/history/v001/output.pptx --slide 1 --id process
```

## 変換の範囲

| SVG | PowerPoint での結果 |
|---|---|
| svg、g | 入れ子のグループ。id を追跡IDと表示名に使用。省略時は svg-番号 |
| rect、circle、ellipse | 標準の四角形・楕円。角丸属性は対象外 |
| line | 独立直線。作例形式の marker-end は標準の三角矢印 |
| polygon、polyline、path | 自由図形。M、L、H、V、C、Q、Z の絶対・相対命令に対応 |
| text | 1行のテキストボックス。フォント未指定時は Meiryo UI。座標と幅は推定 |

- 16:9 のスライドに既定で上下左右10mm以上の余白を取り、viewBox を等比で中央配置します。viewBox がなければ width と height が必要です。配置を限定する場合は import-svg に `--box 20 40 290 130` のように左・上・幅・高さを mm で指定します。線幅や文字の張り出しは枠外に及ぶことがあります。
- 長さは無単位または px。translate と正の等倍比 scale に対応します。色は #RGB、#RRGGBB、black、white、red、green、blue、none。対応属性は直接指定、グループ継承、インライン style で設定できます。
- 矢印はルート直下の defs にある右向き三角形の polygon 1個の marker を使います。orient は auto、基準点は右端中央、色は線と同じにします。先端の寸法は PowerPoint 標準になります。独立した三角形を自動で線に結合する処理はありません。
- 未対応の例は埋め込み画像、use、外部CSS、グラデーション、透明度、回転、円弧命令 A、tspan です。変換を停止し、該当要素や属性を表示します。入力を別名で簡略化して再試行してください。出力 JSON は上書きしません。
- 自由図形は `{"type":"freeform","id":"part","commands":[["M",20,30],["Q",30,10,40,30],["Z"]],"fill":"008478"}` の形式です。座標はスライド絶対座標です。制御点も外接枠に含めるため、実際の曲線より選択枠が大きくなる場合があります。
