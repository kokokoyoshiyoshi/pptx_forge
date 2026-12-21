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

## 用途別ガイド

| やりたいこと | 手順 | 作例 |
|---|---|---|
| グループや折れ線を描く | [図形の JSON 仕様](docs/spec.md) | [フロー図](examples/flow.json) |
| 図形を動かすと矢印も動くようにする | [接着コネクタ](docs/connectors.md) | [試料評価](examples/connectors.json) |
| SVG を編集可能な図形に変換する | [SVG の取り込み](docs/svg.md) | [蒸留塔](examples/tower.svg) |
| グラフ・表・画像を配置する | [データの読み込みと埋め込み](docs/research.md) | [散布図と表](examples/research.json)・[複合グラフ](examples/combo.json) |

| 既存資料や書式を活用する | 手順 | 作例 |
|---|---|---|
| 既存の PPTX にページを追加する | [テンプレート](docs/templates.md) | [レイアウト指定](examples/template.json) |
| 手動編集した最新版を部分修正する | [同期と部分修正](docs/sync.md) | [変更指示](examples/changes.json) |
| 提出先ごとに書式を保存する | [設定と承認](docs/preferences.md) | [書式案](examples/prefs-report.json) |

## プレビューと貼り付け

```sh
pptx-forge preview outputs/flow.pptx -o outputs/preview
pptx-forge review examples/flow.json -o outputs/trial
```

`preview` は既存資料をページごとに PNG に変換します。`review` は生成した PPTX、設計 JSON、プレビューを版ごとに保存します。描画にはデスクトップ版 PowerPoint または LibreOffice と pdftoppm が必要です。描画できない場合は終了値 3 を返します。

Windows で図形をクリップボードにコピーするには、`pptx-forge copy outputs/flow.pptx --id flow` を実行します。クリップボードの内容が置き換わります。PowerPoint で貼り付け後、コピー元の作業用ウィンドウを閉じてください。[診断手順](docs/windows.md)

## データの取り扱い

- ローカルファイルからの PPTX 生成にネット接続や AI の API キーは不要です。
- テンプレートの非表示ページ、ノート、埋め込みデータも出力に残ります。配布前に内容を確認してください。
- 入力資料と診断結果は `templates/local/` や `outputs/` で管理してください。同期 JSON やログにも本文やパスが含まれることがあります。
- [AI 用 Skill](skills/pptx-forge/SKILL.md) は任意です。利用する AI 環境によっては、資料やプレビュー画像が外部サービスに送信されます。

## テスト

pytest を利用できる環境で、リポジトリ直下から `python -m pytest -q` を実行します。作例をまとめて確認する方法は[統合診断ガイド](docs/windows.md)にまとめています。
