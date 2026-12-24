# 既存PPTXを土台にしたスライド追加

**テンプレートのマスター・レイアウト・テーマ・サイズを継承して新しいページを生成する。** 既定では既存ページを残して末尾に追加し、`--master-only` を指定すると既存ページを含めず新規ページのみを出力する。Windowsの自分のPCで社内テンプレートを指定できる。CLIによる解析と生成はオフラインで行う。テンプレートや出力をAIに渡す場合の注意は[README](../README.md)を参照。

> **提出前の注意**　既定モードでは元の非表示スライド、ノート、コメント、外部リンク、埋込ファイル、文書プロパティも残る。過去の報告書からデザインだけ継承したい場合は `--master-only` を使うか、不要な内容を除いたひな型を使う。`--master-only` でも文書プロパティ（`docProps/core.xml` 等）やマスター内の要素は保持されるため、配布前は `pptx-forge hygiene` で点検する。preview は出力に含まれる全ページを描画対象にする。

## 1. Windowsでサンプルを再現

ZIP展開先のルートからPowerShellで実行する。Python 3.11以上で動き、パッケージ追加は不要。サンプルは架空の組織名と測定値を使う。各出力先は未使用の名前を指定する。

```powershell
$env:PYTHONPATH = (Resolve-Path .\src).Path
py -3 scripts\make_template.py outputs\base.pptx
py -3 -m pptx_forge layouts outputs\base.pptx
py -3 -m pptx_forge validate examples\template.json --template outputs\base.pptx --no-profile
py -3 -m pptx_forge build examples\template.json --template outputs\base.pptx --no-profile -o outputs\report.pptx
```

PowerPointで描画まで確認する場合は次を使う。実機での描画を必須とし、代替レンダラーには切り替えない。

```powershell
py -3 -m pptx_forge review examples\template.json --template outputs\base.pptx --no-profile --renderer powerpoint -o outputs\template-trial
```

review は履歴の metadata.json に原本のファイル名、SHA-256、既存ページ数、追加したレイアウトの番号を記録する。原本自体は履歴に複製しない。再生成には同じ原本、同じレイアウト指定、保存済みの spec.json と --no-profile を使う。

## 2. 社内PCでの使い方

1. 利用許可のあるひな型を `templates/local/base.pptx` に置く。元が .potx の場合はPowerPointで作業用の .pptx を別名保存する。
2. `pptx-forge layouts templates/local/base.pptx` を実行する。size_mm、layouts の index、name、slots と box_mm、マスターのテーマ色 colors とフォント fonts を確認する。
3. [設計例](../examples/template.json)を参考に、各ページに layout を、図形には slot または box を指定する。作例の枠番号は別テンプレートに流用せず一覧を確認する。
4. `pptx-forge review plan.json --template templates/local/base.pptx -o outputs/report` を実行する。必要なら `--profile 提出先` を付ける。
5. 既存ページ数を足して追加ページの番号を確認する。例えば原本1枚＋追加2枚では、追加した1枚目のグラフは2枚目のスライドにある。

### 既存スライドを除いてマスター・レイアウトのみ継承する（`--master-only`）

表紙や過去案件のスライドが残っているテンプレートから、マスター・レイアウト・テーマ・スライド寸法だけを継承して新規スライドのみ出力したい場合に `--master-only` を指定する。テンプレート原本ファイルは一切変更しない。

```sh
pptx-forge validate examples/template.json --template templates/local/base.pptx --master-only --no-profile
pptx-forge build examples/template.json --template templates/local/base.pptx --master-only --no-profile -o outputs/clean-report.pptx
pptx-forge review examples/template.json --template templates/local/base.pptx --master-only --no-profile --renderer powerpoint -o outputs/clean-trial
```

Python API でも `validate(..., template=base, master_only=True)`、`build(..., template=base, master_only=True)`、`review(..., template=base, master_only=True)`、`Template.append(..., master_only=True)` を指定できる。

- **継承されるもの**：スライドマスター、スライドレイアウト、テーマ色・フォント、スライド寸法、マスター/レイアウトが参照する画像・メディア、`notesMaster`（存在する場合）。
- **整理・除外されるもの**：既存スライド本体と `.rels`、旧スライドのセクション（`p14:sectionLst`）、カスタムショー（`p:custShowLst`）、孤立した発表者ノート（`notesSlide*.xml`）、コメントおよびコメント作成者一覧（`ppt/comments/*.xml`・`commentAuthors.xml` 等）、旧スライドのみが参照していたグラフ・埋め込み Excel・画像、不要になった `[Content_Types].xml` の Override。
- **ページ番号と内部リンク**：既存スライドを 0 枚として採番するため、新規スライドは 1 枚目から開始し、`slide:1` などの内部リンクや動的スライド番号も新規スライド枚数基準で解決される。
- **制限**：`--template` なしでの `--master-only` 指定、および逆変換 JSON（`pptx-forge-reverse-v1`）での指定はエラーになる。文書プロパティ（`docProps/`）は自動削除しないため、社外配布前は `hygiene` コマンドで確認する。

### スライドマスターの画像を確認する

```sh
pptx-forge layouts templates/local/base.pptx --extract-images outputs/master-images
```

- `masters[].images` に各マスターの画像、画像で塗りつぶした図形、背景画像を表示する。`masters[].path` は各レイアウトの `master` と対応する。
- `box_mm` はスライド左上からの左・上・幅・高さ。グループの拡縮・反転・回転を反映した外接矩形を返す。座標が取得できない画像は `null`。背景画像はスライド全体を示す。
- `--extract-images` を付けると、`part` と `svg_part` が参照する埋め込みデータを新規ディレクトリに展開する。同じ部品は一度だけ保存し、`image_files` にファイル名を返す。トリミングや色効果を適用する前の原本が得られる。
- 対象はマスターに直接定義された埋め込み画像。レイアウトや個別スライドにだけある画像、外部リンク、テーマによる背景画像は対象外。

## 3. 選択と優先順位

| 設定 | 動作 |
|---|---|
| layout | スライドごとのJSON指定 → CLIの --layout → 唯一のレイアウトまたは唯一の blank の順。番号は1始まり、名前は完全一致。複数マスターでは一覧を通した連番。同名なら番号で指定 |
| slot | レイアウト内のプレースホルダー固有のindex。0も有効。位置と寸法を取得し、独立した編集可能オブジェクトとして追加。後からレイアウトの枠を動かしても追従しない |
| box | 原本のスライド寸法を優先し、座標の自動拡縮はしない。明示座標ならロゴやフッターと重ならない領域を選ぶ |
| フォント・色 | 今回の明示設定 → 承認済みの提出先別・共通設定 → テンプレート用の既定値。通常図形は背景 bg1・枠 accent1・文字 tx1。表の見出しと矢印は accent1、グラフは accent1〜6。新規文字は原則 Meiryo UI |
| テーマ連動 | `"fill":"theme:accent1"` などでテーマ色を参照できる。対応するキーは accent1〜6、tx1〜2、bg1〜2、dk1〜2、lt1〜2。固定RGBを指定した箇所はテーマを変更しても固定 |

slot は最上位の基本図形、テキスト、画像、表、グラフで使用できる。boxとの併用、同一ページでの二重利用、位置不明、日付・ヘッダー・フッター・ページ番号への配置は拒否する。枠の寸法がレイアウト側にない場合、対応するマスターの枠から取得できる場合がある。

## 4. Windowsの受入試験

| ID | 操作と合格条件 |
|---|---|
| B1 | 作成前後で `Get-FileHash outputs\base.pptx` が同じ。出力を原本と同じパスにするとエラーになり、原本が残る |
| B2 | report.pptx を開いて修復警告なし。1枚目は既存の表紙、2枚目は散布図、3枚目は表。3枚とも上部の六角形ロゴと下部の部署名がある |
| B3 | 追加ページのタイトルは左18・上23・幅302・高さ18mm。グラフと表は左18・上68・幅302・高さ98mm。配置はPowerPointの丸めを考慮して確認 |
| B4 | 出力の複製でテーマ色を変更し、帯・グラフ・表の見出しが連動することを確認。固定色のロゴは変わらない。CSVがない状態でExcelデータと表が別々に編集可能 |
| B5 | 別名保存後に閉じて再度開く。マスター・レイアウト名と編集性を確認。複数の同名レイアウトがある場合は番号指定でも再試験 |

## 5. 実装と制約

- [template.py](../src/pptx_forge/template.py) が元の参照順でマスター・レイアウト・テーマをたどる。番号選択、座標、色抽出の問題はここを確認。colors はマスターの基本色。レイアウト固有の再マッピングや濃淡の最終表示までは計算しない。
- [package.py](../src/pptx_forge/package.py) が新しい部品名を選ぶ。既存の3つの管理XML（プレゼンテーション、関連ファイル一覧、コンテンツタイプ）を更新し、それ以外の既存部品は展開後のバイト列を保持する。文書プロパティのスライド数やサムネイルが更新されない場合がある。
- [drawing.py](../src/pptx_forge/drawing.py) が slot の外枠とテーマ色を適用する。親から継承する固定ロゴ・装飾を使用する。通常スライドだけにあるロゴや、日付・動的ページ番号・フッターのプレースホルダーを新規ページに自動複製する機能はない。
- 対象は標準の .pptx。署名付き、暗号化、マクロ付き、厳密形式は対象外。手動編集後の変更は[部分修正の手順](sync.md)を参照。
- テンプレートを指定しなければ従来どおり新規作成する。誤って追加済みの出力を次の原本にするとさらにページが増える。修正再生成には最初のひな型を使用する。
