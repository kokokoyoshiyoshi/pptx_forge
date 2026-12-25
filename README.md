# pptx_forge

JSON や SVG から、PowerPoint で編集できる図形・矢印・テキストを含む PPTX を生成する Python CLI です。グラフには必要なデータを Excel ブックとして埋め込めます。

**Windowsでは未検証です。**

## 最初のスライドを作る

Python 3.11 以上を使用します。PPTX の生成に外部 Python ライブラリは不要です。リポジトリ直下で次のコマンドを実行してください。

```sh
cd src
python -m pptx_forge build ../examples/flow.json -o ../outputs/flow.pptx
cd ..
```

[フロー図の作例](examples/flow.json) から `outputs/flow.pptx` が生成されます。既存ファイルは上書きしません。再実行時には出力名を変えてください。

## CLI をインストールして使う

```sh
python -m pip install .
pptx-forge validate examples/research.json
pptx-forge build examples/research.json -o outputs/research.pptx
```

uv を使う場合は、リポジトリ直下で `uv run pptx-forge validate examples/flow.json` のように実行できます。

## AI Skill としてそのまま展開する

このリポジトリはルート直下に [SKILL.md](SKILL.md)、詳細仕様を `references/` に配置した単一スキル構成（`agentskills.io` 準拠）です。

```sh
git clone https://github.com/kokokoyoshiyoshi/pptx_forge.git ~/.agents/skills/pptx-forge
uv tool install ~/.agents/skills/pptx-forge
```

`npx skills add kokokoyoshiyoshi/pptx_forge` での配置にも対応できます。CLI を入れずに使う場合は `PYTHONPATH=~/.agents/skills/pptx-forge/src python -m pptx_forge` で実行できます。

## 用途別ガイド

| やりたいこと | 手順 | 作例 |
|---|---|---|
| 遅延日数と後続工程への影響を調べる | [遅延分析](references/spec.md#遅延と後続工程への影響) | [実績データ](examples/status.json) |
| 進捗率・本日線・予定と実績を表示 | [進捗報告](references/spec.md#進捗率と予定実績の比較) | [実績データ](examples/status.json) |
| 開始月から1年分の工程表を作る | [年間・四半期・月間の一括出力](references/spec.md#年間四半期月間の一括出力) | [年間計画](examples/year.mmd) |
| Mermaid の指定期間を図形に変換 | [import-gantt](references/spec.md#mermaid-から工程表を作る) | [工程表](examples/gantt.mmd) |
| 日程からガントチャートを作る | [期間と記号の設定](references/spec.md#ガントチャート) | [開発計画](examples/gantt.json) |
| 比較図・ロードマップ・階層図・循環図・ブレスト図形を作る | [作図パターン](references/spec.md#作図パターン) | [4種類の作例](examples/diagrams.json)・[ブレスト作例](examples/brainstorm.json) |
| 化学式・反応式・PowerPoint ネイティブ数式（OMML）を書く | [リッチテキストと数式](references/spec.md#文字と配色) | `chem` / `math`（図形・段落・表列） |
| 有機分子構造式・反応式をベクタ描画する（任意依存 RDKit・`asvg:svgBlip`） | [有機分子構造の描画](references/chemistry.md) | `type: "molecule"`・`image.svg_source`・`render-mol` |
| リッチテキスト・表の列幅/結合/強調・発表者ノート・内部リンク | [図形の JSON 仕様](references/spec.md)・[表の仕様](references/research.md#table-と-image) | `paragraphs`・`merges`・`notes` |
| グループや折れ線を描く | [図形の JSON 仕様](references/spec.md) | [フロー図](examples/flow.json) |
| 図形を動かすと矢印も動くようにする（直線・カギ線・曲線） | [接着コネクタ](references/connectors.md) | [試料評価](examples/connectors.json) |
| SVG を編集可能な図形に変換する | [SVG の取り込み](references/svg.md) | [蒸留塔](examples/tower.svg) |
| グラフ・表・画像を配置する（独立X散布図・平滑線・破線対応） | [データの読み込みと埋め込み](references/research.md) | [散布図と表](examples/research.json)・[複合グラフ](examples/combo.json) |

| 既存資料や書式を活用する | 手順 | 作例 |
|---|---|---|
| 構成案（`outline.json`）検証・外部データの事前プロファイル | [構成案とデータ確認](references/outline.md) | `pptx-forge outline` / `profile-data` |
| 配布前の機密検査・別名サニタイズ・数値/表記整合チェック | `pptx-forge hygiene --help` | `pptx-forge hygiene input.pptx --check-consistency` |
| 既存の PPTX から編集用 JSON・画像・添付ファイルを取り出す | [逆変換と再生成](references/sync.md#逆変換と再生成) | `pptx-forge reverse existing.pptx -o outputs/extracted` |
| 既存の PPTX にページを追加する（`--master-only` でマスターのみ継承可） | [テンプレート](references/templates.md) | [レイアウト指定](examples/template.json) |
| PPTX の図形を整列・検査する | [配置指示と比較](references/sync.md#レイアウト操作) | `pptx-forge layout input.pptx --request layout.json --html compare.html` |
| 手動編集した最新版を部分修正する（追加/削除/色変更/挿入/コメント差分） | [同期と部分修正](references/sync.md) | [変更指示](examples/changes.json) |
| 提出先ごとに書式を保存する | [設定と承認](references/preferences.md) | [書式案](examples/prefs-report.json) |

円・ドーナツ、100%積み上げ、バブル、株価、3D、箱ひげ図など、[35種類のグラフの入力例と制約](references/research.md#chart)を参照してください。拡張グラフ5種類と等高線・曲面は PowerPoint で表示を確認してください。

[ローカル Python API](references/sync.md#python-api) からも、既存 PPTX の図形を検索し、変更差分を確認して別名保存できます。

## 軽量プレビューと検査

PowerPoint や LibreOffice を起動せず、既存 PPTX または設計 JSON からブラウザで開ける単独 HTML を生成します。表示時にサーバーやネット接続は不要です。

```sh
pptx-forge preflight outputs/flow.pptx -o outputs/check.html --report outputs/check.json
pptx-forge preflight examples/diagrams.json -o outputs/diagrams.html --min-font 14
```

HTML は「機械検査」と「目視確認」を切り替えられます。左右キーでページを移動できます。「次の指摘へ」は指摘がある次のページに移動します。右側の指摘を選ぶと該当箇所を強調し、再選択で解除します。拡大表示と指摘の一時非表示も利用できます。

既定の `issues` はスライド領域外と、文字入りの塗り付き図形・画像・表・グラフなどの外接矩形の重なりです。意図的な重なりは修正前に確認します。最小余白は `--min-gap` で指定した場合だけ検査します。

文字の収まりや透明な文字枠の位置など推定を含む判定は `visual_review` に分け、機械検査の件数から除きます。目視候補は確認の手がかりです。CLI は AI を起動しません。AI で確認するときは指摘がないページも含めて各ページを画像で見ます。

| 検査と目視候補 | 判定の目安 |
|---|---|
| 領域外 | グループ内部を含め、図形の外枠がスライドから 0.01 mm を超えて出ている |
| 内容の重なり | 文字入り図形、画像、表、グラフなどが縦横とも 0.5 mm を超えて重なる。透明な文字枠は文字の占める範囲で推定 |
| 文字の収まり | 明示した文字サイズと文字幅、改行、余白から推定。小さい文字の判定は既定 12 pt 未満。--min-font 0 で小さい文字の指摘を無効化 |
| コントラスト | 明示した文字色と塗りの輝度比が 3 未満。複数書式では先頭の色で判定 |
| 簡略表示 | 回転や継承で位置が取れない要素、特殊図形、グラフ、トリミング画像などを通知 |

`--report` は任意です。ページ番号、検査コード、図形 ID または名前、対象の矩形（mm）を JSON に記録します。検査完了時は指摘があっても終了値 0 です。既存の出力は上書きしません。

JSON は既定プロファイルで一時 PPTX に変換します。テンプレートや別プロファイルを使う場合は生成済み PPTX を入力してください。HTML には資料の文字と通常の PNG・JPEG 画像が含まれます。非表示スライドも含めて取り扱いに注意してください。

背景、マスター、テーマ、フォント、特殊図形、表の結合などは簡略化します。意図した重なりや文字の収まりには誤判定があります。最終確認には PowerPoint を使用してください。

### 文字幅と余白の事前検査

```sh
pptx-forge preflight input.pptx -o outputs/fit.html --report outputs/fit.json --min-gap 2
```

文字サイズが明示された枠は、左右の内側余白を除いた幅に対する文字の収容率を推定します。全角は1文字分、その他は0.55文字分で計算します。自動折り返しがある場合は、現在の行数と高さに収まる最小幅から計算します。

| 対象 | 収容率の目安 |
|---|---|
| タイトル（role または ID が title、タイトル配置枠）・表のセル | 85% |
| 本文（透明な文字枠） | 90% |
| 塗りのある図形内の文字 | 80% |
| caption・note | 75% |

- 通常時のはみ出しを優先し、次に文字幅を5%、10%、15%広げて行数が増える最初の段階を表示します。5%は要修正、10・15%は注意です。行数が変わらなくても目安を超えると余裕不足を通知します。
- 推奨幅は収容率の目安と15%拡大時の両方を考慮し、内側余白を戻して0.1 mm単位で切り上げます。明示的な改行が高さに収まらない場合は行数の調整が必要です。周辺の空きや領域外への移動は別途確認してください。
- 余白は重なり検査と同じ対象で、片方の軸で0.5 mmを超えて重なり、もう一方の隙間が指定値未満の組を検出します。接している組は除きます。既定は無効です。
- JSON の各ページの `text_checks` に正常な枠を含めて ID、表のセル番地、収容率、改行が増える拡大率、推奨幅、追加幅を記録します。`issues` は機械検査、`visual_review` は目視候補です。ファイル内の文字サイズ・図形・位置は変更しません。

幅の試算値は `estimated_width_mm` です。単独の文字入り図形で左右の空きとスライド端を確認できた場合に、`recommended_width_mm` と `suggested_x_mm` をセットで提示します。グループ内部や表のセル、空き不足の場合は拡張候補を出しません。各候補は他の図形を動かさない前提です。複数の候補を一括適用せず、1件ずつ再検査します。

## プレビュー

```sh
pptx-forge preview outputs/flow.pptx -o outputs/preview
pptx-forge review examples/flow.json -o outputs/trial
```

`preview` は既存資料をページごとに PNG に変換します。`review` は生成した PPTX、設計 JSON、プレビューを版ごとに保存します。描画にはデスクトップ版 PowerPoint または LibreOffice と pdftoppm が必要です。描画できない場合は終了値 3 を返します。

生成した PPTX を PowerPoint で直接開くと、図形や文字を編集できます。[Windows 診断手順](references/windows.md)

## データの取り扱い

- ローカルファイルからの PPTX 生成にネット接続や AI の API キーは不要です。
- テンプレートの非表示ページ、ノート、埋め込みデータも出力に残ります。配布前に内容を確認してください。
- 入力資料と診断結果は `templates/local/` や `outputs/` で管理してください。同期 JSON やログにも本文やパスが含まれることがあります。
- [AI 用 Skill](SKILL.md) は任意です。利用する AI 環境によっては、資料やプレビュー画像が外部サービスに送信されます。

## テスト

pytest を利用できる環境で、リポジトリ直下から `python -m pytest -q` を実行します。作例をまとめて確認する方法は[統合診断ガイド](references/windows.md)にまとめています。
