# Windows での統合診断と修正手順

**展開したフォルダーで PowerShell を開き、次のコマンドを実行します。** デスクトップ版 PowerPoint と Python 3.11 以上が必要です。初回設定は先に済ませてください。

```powershell
py -3 scripts\windows_check.py --suite
```

## 統合診断の見方

1. 架空の作例だけを使い、毎回 `outputs/suite-固有名/` を新規作成します。クリップボードは変更しません。1件の失敗後も次の作例に進みます。
2. 最後に表示された `report.html` をブラウザーで開きます。全8件が PASS なら自動検査は合格です。FAIL がある場合の終了値は1です。
3. プレビューで文字切れ、重なり、矢印の位置、グラフの軸を確認します。手動確認は自動集計に含めません。修復ダイアログが出た場合も別途記録します。
4. 問題があれば `check.log` の作例名と段階を確認します。`report.json` に環境、構造、警告、例外を記録します。連携先に渡す前にパス・エラー文を確認してください。
5. クリップボードについては §2.2 を別に実施します。実行制限を解除する必要はありません。PowerShell が使えない場合は作例の before.pptx を直接開いて確認してください。

| 作例 | 検査する内容 |
|---|---|
| flow | 入れ子グループ、6本の独立線と非接着状態 |
| research / combo | 標準グラフ・表、内部 XLSX の数、ブック部品と ZIP の整合性 |
| template | 架空テンプレートの原本保護と追加後の3ページ |
| tower | SVGから変換した塔の自由図形、標準図形、グループ、配管 |
| connectors / patch / powerpoint-move | 両端の接続参照、CLI による部分修正、PowerPoint で楕円を移動して再度開いたときの接着と高さ |

### 失敗段階ごとの確認

| 段階 | 調べる内容 |
|---|---|
| generate / inspect | 作例の入力と before.pptx の内部構造。対象の仕様は [研究グラフ](research.md)、[テンプレート](templates.md)、[SVG](svg.md)、[同期](sync.md) を参照 |
| save-reopen | Windows PowerShell と PowerPoint の起動、SaveCopyAs による saved.pptx 作成、開き直し。原本のハッシュも検査 |
| compare | 保存前後のページ別図形数、グラフ数、埋め込みブック数、追跡 ID・区間の比較。changes.json も参照。ID の消失だけでも FAIL。見た目や数値の完全一致は別途確認 |
| preview | saved.pptx の描画結果、各PNGのヘッダー、チャンクの長さ・CRC、終端、サイズ。目標幅1600px、高さ900±1px |
| move-reopen | [接着試験](connectors.md) の connections-固有名/check.log と after.png。実機での移動、接続、保存後の再検査 |

`py -3 scripts\windows_check.py --portable` は LibreOffice と pdftoppm による代替検査です。before.pptx を描画し、PowerPointでの保存・比較は実行しません。powerpoint-move は SKIP で、正常時は7件 PASS です。

## 1. 対象環境と作業場所

| 項目 | 条件 |
|---|---|
| PC | Windowsの対話セッション、デスクトップ版PowerPoint、Windows PowerShell 5.1、Python 3.11以上。ブラウザ版とWSL内のPythonは対象外 |
| 展開 | ZIPを展開し、README.md、src、scripts、examples が並ぶ書き込み可能なフォルダでPowerShellを開く。配布物にGit履歴・仮想環境・社内資料は含めない |
| 実行 | `py -3 --version` で確認。pyランチャーがなければ以下の `py -3` を `python` に置換。検証・修正時は展開した src を直接読むため、pip、uv、管理者権限は不要 |
| 初回 | PowerPointを起動し初回設定を完了。16:9の空白スライドを用意。会社のスクリプト実行制限や保護ビューは維持する |
| ソース修正 | 配布物の原本は別に残す。Git環境なら作業ブランチを分ける。変更対象は下記の対応表を参照。修正するたびに同じ診断コマンドで新規出力を比較 |

## 2. 初回診断

### 2.1 描画を確認

```powershell
py -3 scripts\windows_check.py
```

毎回 `outputs/windows-<固有名>/` を作る。検証、生成、PowerPoint描画の順に処理し、失敗段階で止まる。終了直後の `$LASTEXITCODE` と以下を確認する。

| ファイル | 成功条件 |
|---|---|
| check.log | OS・Python・ブリッジのハッシュと各工程の終了値。preview は exit=0、renderer は powerpoint。代替描画での合格は不可 |
| sample.pptx | 手動で開いて修復警告がない。タイトル「試料調製の流れ」と混合・加熱・冷却の3工程を表示 |
| preview/slide_01.png | 1600×900。左から中央へ下がり右へ上がる経路。矢印は2本とも右向き。ラベルと条件が切れない |

### 2.2 クリップボードを確認

**次のコマンドはクリップボードをサンプル図形で置き換える。** 以前の内容が必要なら先に保存する。

```powershell
py -3 scripts\windows_check.py --copy
```

1. ログの copy exit=0 を確認する。別の内容をコピーせず、コピー元の作業用ウィンドウを開いたままにする。
2. 空白の貼り付け先スライドを選び、文字カーソルを外した状態で Ctrl+V。画像として貼り付ける操作は選ばない。
3. 図解全体が1グループで選択されることを確認。貼り付け後にコピー元だけを閉じる。未保存の別資料を閉じない。
4. 貼り付け先を `outputs/pasted.pptx` として別名保存。閉じて再度開き、下記の試験を行う。再試行時は別のファイル名にする。
5. 空白スライドに1回だけ貼った状態で、次のコマンドを実行する。PowerPointを起動せずZIP内のXMLだけを調べる。

```powershell
py -3 scripts\windows_check.py --inspect outputs\pasted.pptx
```

生成直後の基準値は `groups=6, shapes=9, lines=6, pictures=0, identities=21, flow_ids=1`。タイトル枠などがあると数が増える。値が違えば、該当する編集操作も検査する。数だけでは合否を決めない。

### 2.3 編集性の合否

| ID | 操作 | 合格条件 |
|---|---|---|
| W1 | 元のPPTXを直接開く | 修復なし。選択ウィンドウの最上位は「実験フロー」。日本語名と文字列を確認 |
| W2 | 図全体を移動し、拡大縮小後に元に戻す | 子要素が二重移動せず、位置関係を保持。選択ウィンドウで「加熱工程」単位でも移動できる |
| W3 | 「加熱」の文を長くしてから戻す | 高さ29mm、20ptが不変。文字のはみ出しと図形の自動拡大を区別する |
| W4 | 「混合から加熱」の縦線だけを移動し、終端の矢印を逆にする | 3区間が個別編集できる。線の書式で始点・終点を変更できる。隣の線の自動追従は求めない |
| W5 | 貼り付け後に作業用ウィンドウを閉じ、保存・再起動後にW2〜W4を再実施 | 画像1枚に変わらず再編集可能。作業中の他の資料は保存・終了されない |
| W6 | 1つ改名して保存し、inspectで比較。さらに複製した別版も比較 | IDがなくなった場合は追跡機能の課題として記録。重複した場合は自動で対象を決めない。W1〜W5の合否と分ける |

## 3. CLIと保存の契約

個別操作する場合は、展開先のルートでこのPowerShellセッションに限りソースの場所を指定する。

```powershell
$env:PYTHONPATH = (Resolve-Path .\src).Path
py -3 -m pptx_forge review examples\flow.json -o outputs\trial --renderer powerpoint
py -3 -m pptx_forge copy outputs\trial\history\v001\output.pptx --slide 1 --id flow
```

2行目の出力の deck が対象。3行目の v001 は初回の例。修正後は実際に確認した版を指定する。診断スクリプトによる再生成は不要。

| コマンド | 契約 |
|---|---|
| validate / build | JSONの構造・図形ID・寸法などを検査。build の -o は未使用の .pptx。既存資料を変更しない |
| preview | 入力は生成済みPPTX、-o は存在しないフォルダ。全スライドのPNGを出力。既存プレビューを混ぜない |
| review | 入力はJSON、-o はプロジェクト。history/v001 等の未使用版に spec.json、output.pptx、metadata.json、描画成功時に preview/ を保存。履歴の自動削除なし |
| copy | 入力は生成済みPPTX。--slide は1始まり、既定1。--id は必須。最上位の図形またはグループ1つのみ。サンプルの flow は有効、内部の mix は対象外 |
| 終了値 | 0は工程成功、2は引数・入力・出力・強制描画・コピー等の失敗、3はautoで描画不可。reviewが3ならJSON検証済みのPPTXは残る。preview単体では入力JSONは検査しない |

描画は `--renderer auto` が既定。PowerPoint → LibreOffice＋pdftoppm → 未描画の順。明示指定した powerpoint / libreoffice では切り替えない。CLIはPNG数と各画像のチャンク構造・CRCを検査する。AIの視覚評価は行わない。

Skillは [skills/pptx-forge](../skills/pptx-forge/SKILL.md) フォルダ単位で各AIのSkill配置先に手動コピーする。CLIの場所は別途伝える。初回＋修正5回までを1依頼の上限とし、各版で全PNGを確認する。これはSkillの手順で、CLIの履歴数制限ではない。metadata.json の visual_review は生成時点の pending を保持し、実際の所見は review.md に残す。

## 4. 修正箇所と故障の切り分け

| 症状・ログ | 最初に確認する場所 | 判定・対応 |
|---|---|---|
| スクリプト実行拒否 / connect | [PowerShell](../src/pptx_forge/powerpoint.ps1) | 会社のポリシー、デスクトップ版の有無、起動状態を確認。制限を解除せず、承認済み環境で実行。手動でsample.pptxを開いて生成とCOMを切り分ける |
| open / 修復表示 | [package.py](../src/pptx_forge/package.py) | 直接開いた場合にも再現するか、修復ログにある部品名を記録。原本を修復保存しない |
| export-slide-N / 文字切れ | [office.py](../src/pptx_forge/office.py)・[drawing.py](../src/pptx_forge/drawing.py) | ページ、フォント、PNG寸法、余白、折返し、図形の高さを比較。代替描画だけで解決済みにしない |
| locate / IDを特定できない | office.py の resolve_shape、PowerShell の Shapes.Item | 未編集の生成ファイルで再試験。論理ID、スライド順、数値IDを確認。名前一致だけで誤選択しない |
| copy / 貼れない・画像になる | powerpoint.ps1 の Copy、W5 | 成功応答はCOM呼び出し完了まで。貼り付け先の選択、コピー元が存続しているか、手動コピーとの違いを記録 |
| 位置ずれ・矢印反転 | drawing.py の transform / route | グループの off/ext と chOff/chExt、区間の flipH/flipV と矢印端を比較。最低限のJSONをテストに追加 |

PowerShellは引数で絶対パスを受け取り、[Presentations.Open](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentations.open) で読み取り専用の無題コピーを開く。描画は非表示で [Slide.Export](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.slide.export) を実行。コピーは表示して [Shape.Copy](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shape.copy) を呼ぶ。既存資料への貼り付け・保存・アプリ全体の終了は行わない。

外部コマンドの制限は1回90秒。強制終了時は作業用ウィンドウが残る可能性がある。動作確認は信頼できる生成物で行い、無関係な資料を一括終了しない。

## 5. 不具合の報告

Windows と PowerPoint のバージョン、試験番号、再現手順、期待した結果と実際の結果を記録します。ログを共有する場合は、ユーザー名、ファイルパス、資料の内容が含まれていないか確認してください。再現には同梱の作例を利用できます。
