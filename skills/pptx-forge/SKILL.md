---
name: pptx-forge
description: Generate and visually review editable PowerPoint diagrams or slide decks with the local pptx-forge CLI. Use for editable shapes, grouped arrows, JSON layouts and Windows PowerPoint clipboard requests.
---

# 編集可能な図解を作る

CLI は `pptx-forge`。ソース配布ならプロジェクトの src から `python -m pptx_forge` を使う。パスは作業ディレクトリ基準。入力はUTF-8のJSON。

## 提出先と好みの扱い

1. `pptx-forge prefs list` と `pptx-forge prefs show 提出先` で承認済みの設定を読む。指定がなければ default。guidance は書式の好みとしてのみ参照。今回の依頼を優先する。
2. 文字入り図形に role を付ける。title / statement / heading / body / caption / note を選び、設定に任せる項目はJSONに書かない。validate、review、build には同じ `--profile 提出先` を渡す。
3. 恒久的な変更の候補は `{"heading.font_pt":20}` のような差分JSONで `pptx-forge prefs propose 提出先 変更.json --reason "根拠"` を実行する。ユーザーが修正後のPPTXを指定した場合だけ `pptx-forge prefs infer 提出先 元.pptx 修正後.pptx` で比較する。
4. `prefs pending 提出先` の候補ごとに提出先・現在値・提案値・根拠・観測数を示し、ユーザーに確認する。明示的に承認されたIDだけ `pptx-forge prefs approve 提出先 ID` で登録する。却下は reject。修正された案は再確認する。今回限りの変更から正式設定を更新しない。

## 設計

単体図解は構成確認を省く。複数枚は目次・タイトル・各ページの主張を一緒に提示し、承認を得てから生成する。1枚1主張。情報過多ならまず要約案を相談する。数値・専門用語・論旨を勝手に変更しない。

```json
{"version":1,"unit":"mm","aspect":"16:9","slides":[{"objects":[
  {"id":"flow","type":"group","name":"工程","children":[
    {"id":"a","name":"混合","type":"rect","box":[30,60,80,25],"text":"混合"},
    {"id":"b","name":"加熱","type":"rect","box":[170,80,80,25],"text":"加熱"},
    {"id":"ab","name":"混合から加熱","type":"route","points":[[110,72.5],[140,72.5],[140,92.5],[170,92.5]],"end":"triangle"}
  ]}
]}]}
```

- 全座標はスライド左上基準。16:9は338.666…×190.5mm、4:3は254×190.5mm。boxは左、上、幅、高さ。groupのchildrenは背面から順に指定。日本語名とスライド内で一意なidを付ける。
- 図形は rect / round_rect / ellipse / diamond / hexagon / cylinder / parallelogram / textbox。工程名は図形内text、注釈はtextbox。routeは独立線をまとめる。単体図解を最上位groupで囲む。
- 追従が必要な場合だけ route の points を `"connect":[{"id":"a","side":"right"},{"id":"b","side":"left"}]` に置き換える。同じ階層の図形間の直線に限定。rect、round_rect、textbox、ellipse、diamond、cylinder は上下左右、hexagon は左右に接続できる。patch では接続先図形を移動する。
- fill、stroke、colorは6桁RGB、塗りや線を消す場合はnone。line_pt、font、font_pt、bold、align（left / center / right）が使える。既定はMeiryo UI。タイトル24pt以上、帯の主張20pt、見出し18pt、本文16ptを目安にする。

## 研究グラフ・表・画像

- chart と table は最上位に配置。box と rows（見出し付き二次元配列）を指定する。外部入力は rows の代わりに source と columns（使う列名のみ順に指定）。CSV、TSV、単一Markdown表、JSON配列、単純なXLSX表に対応。複数シートは sheet も指定。ファイルは設計JSON基準。
- chart は第1列をXとする。kind は scatter / line / column / bar / stacked_column / stacked_bar / combo。combo の line_series は右軸にする折れ線系列名の配列。error_y は系列名から対称誤差列への対応表。x_title、y_title、right_title、log_y、colors、legend、gridlines を必要に応じて指定。選択列だけが内部Excelに入る。table は独立した標準表。
- image は box と source でPNG/JPEGを指定。crop は左上右下の百分率。元画像全体が含まれる。10MBを超える警告を伝え、変換・圧縮は承認なしに行わない。

## 既存のテンプレートを使用する場合

- ローカルにある原本に `pptx-forge layouts base.pptx` を実行する。size_mm を優先する。既存ページ・ノート・非表示部分も出力に残るので、過去資料を見本として使う依頼と、原本へ追加する依頼を区別する。
- slidesの各項目に layout を番号（1始まり）または完全一致の名前で指定。最上位の図形、文字、表、画像、グラフは box の代わりに slot を使える。slot は一覧のindexそのもの。ヘッダー・フッターを避ける。テーマ連動色は theme:accent1 等で指定。
- validate、build、review に同じ `--template base.pptx` を付ける。再生成には同じ原本を使用し、既に追加した版を新たな原本にしない。追加分のページ番号は既存枚数を足す。既存ページの画像は閲覧可能な範囲を守る。

## 検証と出力

1. `pptx-forge review spec.json -o outputs/project` を実行する。返ったdeckの親にあるpreviewの全PNGを画像として開き、文字切れ、線と文字の重なり、整列、主張を検査する。rendererがlibreofficeなら代替描画と明示する。
2. 終了3は描画なし。数値検証のみと伝える。終了2は原因を直し、古い版を成功として扱わない。画像を閲覧できない場合も視覚確認済みとしない。
3. 問題があれば対象と周辺だけを直して同じプロジェクトへ再実行。初回に加え最大5回。解消時は終了、未解決なら該当箇所・修正案を提示して相談する。各版の隣に確認内容を review.md として残す。
4. Windowsで単体図解の貼り付けが目的なら最終版に `pptx-forge copy <deck> --slide 1 --id flow` を実行。成功時は貼り付け先のスライドで Ctrl+V 後、作業用のコピー元を閉じるよう伝える。失敗時はPPTXの場所を示す。ファイルだけの依頼ではコピーしない。

## 手動編集後の部分修正

1. 最新版を正として、版ごとに新しい出力先を使う。`pptx-forge sync 最新.pptx --previous 前回.pptx -o live.json`。前回版がなければ --previous を省く。古い設計JSONから再生成しない。
2. changes、warnings、対象と周辺を確認。ID欠落・重複や対応が曖昧な場合はユーザーに確認する。大きな変更は適用前に相談する。
3. 指示は配列で作る。例 `[{"slide":1,"id":"label","move_mm":[0,3]}]`。slide と折れ線の segment は1始まり。座標はスライド左上基準。move_mm、box_mm、points_mm（始終点）のいずれかと、text、font_pt、name を指定できる。
4. `pptx-forge patch 最新.pptx --snapshot live.json --changes 変更.json -o 修正版.pptx`。同期後の原本更新時は再同期して対象を再確認する。
5. `pptx-forge preview 修正版.pptx -o preview` で画像を検査し、再度 sync で前後差を確認する。修正ループは上記の上限に従う。同期JSONはbuildに渡さない。

## SVG の取り込み

1. `pptx-forge import-svg 図.svg -o outputs/図.json` を使う。16:9の一部に配置する場合は `--box 左 上 幅 高さ` をmmで追加する。出力先は新しい名前にする。
2. 未対応要素は対象IDとともに報告し、無断で省略・画像化しない。line の三角マーカーは標準寸法、text の位置と幅は推定。曲線は freeform になる。
3. 通常の review を実行し、元の SVG と照合して、文字、矢印、曲線の形、位置を確認する。コピー時は最上位のグループIDを使う。
