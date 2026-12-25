---
name: pptx-forge
description: PowerPoint資料のストーリーを設計・レビューし、pptx-forge CLIで編集可能なスライドや図解を生成・検査する。構成案、既存スライドの組み替え、編集可能な図形・矢印、JSONレイアウト、PowerPointプレビューに使う。
compatibility: Python 3.11+ (standard library only; optional rdkit for molecule rendering, PowerPoint/LibreOffice for PNG previews)
---

# スライドの構成と編集可能な図解を作る

CLI は `pptx-forge`（導入例: `uv tool install <skill_dir>` または `python -m pip install <skill_dir>`）。未導入のままこのスキルフォルダーから直接実行する場合は `PYTHONPATH=<skill_dir>/src python -m pptx_forge` を使う。パスは作業ディレクトリ基準。入力はUTF-8のJSON。

## 提出先と好みの扱い

1. 書式の設計やPPTX生成に進むときは、`pptx-forge prefs list` と `pptx-forge prefs show 提出先` で承認済みの設定を読む。指定がなければ default。guidance は書式の好みとしてのみ参照。今回の依頼を優先する。
2. 文字入り図形に role を付ける。title / statement / heading / body / caption / note を選び、設定に任せる項目はJSONに書かない。validate、review、build には同じ `--profile 提出先` を渡す。
3. 恒久的な変更の候補は `{"heading.font_pt":20}` のような差分JSONで `pptx-forge prefs propose 提出先 変更.json --reason "根拠"` を実行する。ユーザーが修正後のPPTXを指定した場合だけ `pptx-forge prefs infer 提出先 元.pptx 修正後.pptx` で比較する。
4. `prefs pending 提出先` の候補ごとに提出先・現在値・提案値・根拠・観測数を示し、ユーザーに確認する。明示的に承認されたIDだけ `pptx-forge prefs approve 提出先 ID` で登録する。却下は reject。修正された案は再確認する。今回限りの変更から正式設定を更新しない。

## 軽量チェック

1. `pptx-forge preflight input.pptx -o outputs/check.html --report outputs/check.json` で領域外と内容枠の重なりを確認する。指定された最小余白がある場合に --min-gap を使う。
2. AI は指摘の有無にかかわらず、HTML の強調をオフにした各ページの画像を目視する。visual_review を手がかりに、意図的な重なり、折り返し、整列、視認性、矢印の接続、意味を確認する。簡略表示で判断できない箇所は実レンダリングで確認する。画像を確認できなかった場合は未確認と明記する。
3. 文字の推定値だけを根拠に自動修正しない。拡張候補の recommended_width_mm と suggested_x_mm はセットで検討する。文字サイズと高さは自動変更しない。変更後は再検査し、変更ページを画像で再確認する。

## 報告の立て付け

新規の構成案や既存資料の構成レビューでは、最初に次の条件を依頼と資料から拾う。

| 確認項目 | 決めること |
|---|---|
| 目的・到達点 | 終了時に、誰に何を判断・議論・理解・実行してほしいかを1文にする。目的が複数ある場合は主目的を一つ決める。 |
| 聞き手 | 主な聞き手と意思決定者、テーマの前提知識、既に共有済みの情報を押さえる。専門性は、このテーマで説明なしに使える用語や前提で具体化する。 |
| 持ち時間 | 全体枠と、説明・質疑・議論の配分を確認する。短い報告は説明枠に収まるよう本文の論点を絞り、詳細な根拠は付録に置く。 |
| 利用場面 | 会議での口頭説明、事前配布、後日の参照のどれに使うかを拾う。会議での判断が必要なら、事前配布があっても当日の判断材料を本文に残す。 |

既出の情報を使い、答え次第で構成が大きく変わる点だけをまとめて確認する。仮定で進められる場合は、構成案の冒頭に「目的｜聞き手と前提知識｜時間配分｜利用場面」を短く示し、仮定に印を付ける。合意済みの構成や部分修正の依頼では、指定された条件と範囲を使う。

### 目的に合わせた構成

| 主目的 | 本文の流れ |
|---|---|
| 判断・承認を得る | 求める判断と推奨案 → 選択肢・比較基準 → 主要な根拠・リスク → 決めた後の行動 |
| 議論を進める | 今日扱う問い → 共有できる事実 → 選択肢と論点 → 持ち帰る宿題や次の判断 |
| 情報を共有する | 要点と前回からの変化 → 受け手への影響 → 対応や参照先 |
| 技術的な妥当性を確かめる | 問いと評価基準 → 手法・比較条件 → 結果 → 解釈・限界・追加検証 |

幹部報告では、主目的に応じて判断事項または要点と事業・組織への影響を早めに置く。技術者向けでは、読者が結果を評価できる条件と根拠を本文に残す。聞き手の専門性が混在する場では、共通の前提と判断材料を本文に置き、再現手順や詳細データを付録に置く。

### 利用場面別の初回ヒアリング分岐と必須質問ゲート

目的・聞き手・持ち時間・利用場面を押さえたうえで、該当する利用場面に応じて次の必須質問ゲートをまとめて確認する。既出の情報は聞き直さず、未決の項目だけを絞って尋ねる。

| 利用場面 | 必須質問ゲート（未決項目のみ確認） |
|---|---|
| 1. 学会発表・技術審査 | スライド比率（16:9 / 4:3）、COI（利益相反）開示スライドの要否、引用規定（著者年・連番脚注・DOI等）、誤差棒やばらつきの種別（SD / SEM / 95%CI / 四分位）、色覚多様性（CUD）への配慮方針 |
| 2. 幹部報告・経営会議 | 意思決定の評価軸（費用・期間・リスク等）、推奨案の有無と第1候補、想定される反論・懸念点、質疑用付録（Appendix）に逃がす詳細資料の範囲 |
| 3. 議論・ブレスト発散 | **結論を閉じない発散モード**（`mode: "brainstorm"`）を使うか、当日扱う中心の問い・仮説の範囲、会議中に追記する空欄枠や付箋・マトリクス配置の要否、終了時に持ち帰る宿題の枠 |
| 4. 顧客提案・社外配布 | 既存テンプレートの継承方法（既存ページを残すか、マスターのみを使う `--master-only` が必要か）、配布前に除去すべき機密情報・コメント・発表者ノート・作成者情報・トリミング外元画像の有無 |
| 5. 定例進捗・月次更新 | 前回報告からの数値変化・差分ソース（最新版 PPTX や更新データ）、既存資料を基準に `sync` / `patch` で部分修正する範囲と新規追加するページの範囲 |

議論・ブレスト発散の依頼では、「1枚1主張の言い切り」を無理に強制しない。`outline.json` で `"mode": "brainstorm"` を選び、問い（疑問文）・仮説・会議中追記用の空欄枠を残したまま合意・生成へ進む。

## ストーリー設計

1. **報告の到達点に沿って中心の主張を決める。** 資料全体で伝える結論を1文で書く。結論を決めるための議論では、その場で答えを出したい問いを1文で書く。
2. **中心の主張や問いを支える1枚を選ぶ。** 最も直接的な根拠を選び、その1枚だけを見ても要点が伝わるようにする。たとえば改善の根拠は同じ条件での前後比較、仕組みの説明は変化が起きる箇所を示す図解にする。根拠が弱いときは主張の範囲を狭めるか、必要な検証を示す。
3. **聞き手の疑問が解ける順に並べる。** 主目的に合う構成を選び、聞き手に必要な前提を足す。背景や途中の説明は落ち着いた見せ方にし、中心となるページに強調を集める。比較や意外性は資料が裏付ける範囲で使う。
4. **読む場面に合わせて情報を配分する。** 口頭発表では主張と主要な根拠を画面に残し、説明の補足は口頭や発表メモに回す。配布資料では読み手が単独で判断できるよう、数値の単位・比較条件・略語の意味などを必要なページに置く。両方で使う場合は主張を先に読めるようにし、補足は注記や付録に置く。
5. **ステートメントだけを順に読んで流れを確かめる。** ステートメントは、各本文ページで伝える主張を言い切る一文。タイトルが主張を言い切っていれば、そのタイトルを使う。タイトルが「検証結果」のような話題名なら、ページが伝える結論の一文を使う。構成案を出す前にステートメントをページ順に抜き出し、前提から結論までつながるか、重複や飛躍がないかを点検する。最後の本文ページには、求める判断、次の行動、持ち帰る結論のいずれかを置く。ただし **議論・ブレスト発散（`mode: "brainstorm"`）** では言い切りを強制せず、問い・仮説・会議中追記用の空欄枠を残して流れと論点の抜け漏れを点検する。

構成案は「報告の立て付けと中心の主張または問い → 資料タイトル・必要に応じて目次 → ページ別の表 → 重要な未確認点」の形で示す。表は「ページ｜役割｜ステートメント｜根拠・出典｜見せ方」の列を基本とする。数値・専門用語・論旨は原資料に沿い、根拠には資料名・ページ・データ項目などを添える。比較には基準・単位・期間を必要に応じて示し、推測や不足は「解釈」「要確認」と記す。

見せ方の列には中心となるページを明記し、ページごとに最初に見せる要素を一つ選ぶ。比較なら条件をそろえて並べ、推移なら時系列に、工程なら順にたどれる図にする。既存資料のレビューでもステートメントの順に流れを点検し、元のページ番号と修正理由を示す。

参考にした考え方は、[natural-slides（yoshitakagiii）](https://github.com/yoshitakagiii/natural-slides) のページの強弱と、[Visual Story（Serge Shima、CC BY 4.0）](https://github.com/smixs/visual-story/blob/main/visual-story/references/dramaturgy.md) の中心の主張と根拠を結びつける設計。編集可能な静止スライド向けに手順を調整した。

## 生成への引き継ぎ

- 構成案・レビューのみの依頼は、文章で結果を返す。単体図解や指定箇所の書式修正は、依頼された範囲の作業から始める。
- 複数枚を新規生成する場合は構成案を提示し、承認を得てからJSONに落とす。ユーザーが承認済みの構成を渡した場合は、その構成で生成に進む。

### 本生成前の確認ゲート

複数枚の資料や外部データを含むスライドを本生成（mm 座標 JSON 作成）する前に、次の3つの確認ゲートを順に通過する。仕様詳細は [references/outline.md](references/outline.md) を参照。

1. **データ事前プロファイル確認ゲート**：CSV / TSV / XLSX / JSON / Markdown 表を使う場合は、本生成前に `pptx-forge profile-data <データ>`（複数シート XLSX は `--sheet <シート名>`）を実行する。行数・列名・推定型・欠損数・最小/最大・警告（未計算式、列数不揃い、型混在）を提示し、**欠損値を推測・補間せず**「除外するか注記するか」と「単位・誤差種別（SD / SEM / 95%CI 等）」をユーザーに確認する。未計算の数式セル警告が出た XLSX は、Excel で再計算・保存してから進む。
2. **構成案の機械検証ゲート**：構成案を `outline.json` に整理し、`pptx-forge outline outline.json` で検証する。本編（`section: "main"`）の想定秒数合計が `duration_min * 60` を超えていないか、主張系スライドに `evidence` の欠落がないかを確認する。ブレスト発散時は `"mode": "brainstorm"` を指定し、問い・仮説・空欄枠を許容する。
3. **骨格レイアウト（Archetype）2案の確認ゲート**：mm 座標の細部を作り込む前に、中心ページまたは主要ページについて骨格レイアウト（Archetype、例：左右2列比較 vs 上下フロー＋表、グラフ＋結論帯 vs 数値カード＋表）の2案を提示してユーザーに選んでもらう。必要なら簡易JSONを `pptx-forge preflight` で並べて比較し、選定された骨格で本生成へ進む。

## JSON レイアウト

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
- fill、stroke、colorは6桁RGB、塗りや線を消す場合はnone。line_pt、font、font_pt、bold、italic、align（left / center / right）が使える。既定はMeiryo UI。タイトル24pt以上、帯の主張20pt、見出し18pt、本文16ptを目安にする。
- 化学式・反応式は `chem`（例: `"2H2 + O2 -> 2H2O"`, `"Fe3+"`, `"cis-Pt(NH3)2Cl2"`）、数式は `math`（LaTeX 風の `\frac`, `\sqrt`, `^`/`_`, `\left...\right`, `\sum`/`\int`/`\prod`, ギリシャ文字, `\text`, `\mathrm`, `\ce` → PowerPoint ネイティブ OMML、既定 `Cambria Math`）を図形直下・`paragraphs[]`・`runs[]`（インライン混在可）に指定できる。表では `chem_columns` / `math_columns`（0始まり列番号または見出し名、既定で見出し行除外）や `highlights` / `cell_styles` の `"format": "chem" | "math"` を使う。詳細は [references/spec.md](references/spec.md) を参照。

## 日程表と図形配置

- 遅延分析は `import-gantt` に `--delays --status examples/status.json --today 2027-10-10` を指定。原本全体の完了遅延・期限超過と、所要日数を維持した場合の後続影響の試算を末尾の表にまとめる。
- 進捗報告では `import-gantt` に `--status examples/status.json --today YYYY-MM-DD` を追加。工程 ID ごとに progress（0〜100）と actual（start と end の両端を含む）を指定。進捗率は報告値を使う。
- 年間・四半期・月間をまとめる場合は `import-gantt` に `--start-month YYYY-MM` を指定する。開始月から12か月の中で予定がある期間を出力する。
- Mermaid の工程表は `pptx-forge import-gantt plan.mmd --start 2027-04-01 --end 2027-05-31 --milestone star --deadline triangle -o outputs/plan.pptx` で期間を指定できる。締め切りは crit, milestone とする。期間を変えるときは元の Mermaid から作り直す。
- 比較図は comparison、ロードマップは roadmap、階層図は hierarchy、循環図は cycle を使う。[examples/diagrams.json](examples/diagrams.json) と [references/spec.md](references/spec.md) の作図パターンを参照。box 内の位置は自動計算し、長い項目名はプレビューで確認する。
- ガントチャートは [examples/gantt.json](examples/gantt.json) を参考に `type: "gantt"` を使う。工程ごとに tasks に id、name、start、end を設定。日付は YYYY-MM-DD、終了日を含む。unit は day、week、month。期間の棒と記号の座標は自動計算する。
- 記号は各工程の markers に `{"date":"2027-04-30","kind":"milestone","symbol":"star"}` の形式で指定する。締め切りは deadline。標準記号は symbols で種類ごとに triangle、star、diamond、circle、square から選び、legend を true にすると凡例が連動する。
- 既存資料の配置は `pptx-forge layout 原本.pptx --request 配置.json --html 比較.html` で確認し、別名保存には -o を指定する。入力例は [references/sync.md](references/sync.md)。元の寸法を保ち、利用者が指定した場合だけ match_size を使う。

## 研究グラフ・表・画像

- chart と table は最上位に配置。box と rows（見出し付き二次元配列）を指定する。外部入力は rows の代わりに source と columns（使う列名のみ順に指定）。CSV、TSV、単一Markdown表、JSON配列、単純なXLSX表に対応。複数シートは sheet も指定。ファイルは設計JSON基準。
- chart は第1列を項目名とする。kind は line / column / bar / area / radar / pie / doughnut / stock / contour / surface 等。棒・面は stacked_ または percent_stacked_、棒・面・line・pie は末尾 _3d が使える。円は1系列、割合は data_labels に percent を指定。scatter は数値X、bubble は X・Y・サイズ。combo の line_series は右軸の折れ線系列名の配列。series で系列別に種類と左右軸も指定できる。error_y は対称誤差列。y_min、y_max、y_major は値軸の設定。
- histogram / box_whisker / waterfall / treemap / sunburst は ChartEx。データ列は [references/research.md](references/research.md) を参照。これら5種類と contour / surface は LibreOffice での表示に制約があり、PowerPoint で要確認。選択列だけが内部Excelに入る。table は独立した標準表。
- image は box と source でPNG/JPEGを指定。任意の alt_text（代替テキスト）と svg_source（PNG/JPEG フォールバックと対になる SVG を asvg:svgBlip で埋め込む）にも対応。crop は左上右下の百分率。元画像全体が含まれる。10MBを超える警告を伝え、変換・圧縮は承認なしに行わない。
- 有機分子構造式・反応式は `type: "molecule"`（`smiles` または `reaction` 排他必須、任意で `style` / `highlight_smarts` / `highlight_atoms` / `highlight_color` / `legend` / `transparent` / `dpi` / `alt_text` / `rdkit_python`）または単体出力 `pptx-forge render-mol` を使う。任意依存 RDKit（`pip install "pptx-forge[chem]"` または環境変数 `PPTX_FORGE_RDKIT_PYTHON`）が必要。`review` 時は SVG+PNG を履歴へ凍結するため RDKit なしでも再ビルド可能。詳細は [references/chemistry.md](references/chemistry.md) を参照。

## 既存のテンプレートを使用する場合

- ローカルにある原本に `pptx-forge layouts base.pptx` を実行する。size_mm を優先する。既存ページ・ノート・非表示部分も出力に残るので、過去資料を見本として使う依頼と、原本へ追加する依頼を区別する。
- slidesの各項目に layout を番号（1始まり）または完全一致の名前で指定。最上位の図形、文字、表、画像、グラフは box の代わりに slot を使える。slot は一覧のindexそのもの。ヘッダー・フッターを避ける。テーマ連動色は theme:accent1 等で指定。
- validate、build、review に同じ `--template base.pptx` を付ける。再生成には同じ原本を使用し、既に追加した版を新たな原本にしない。追加分のページ番号は既存枚数を足す。既存ページの画像は閲覧可能な範囲を守る。

## 検証と出力

1. `pptx-forge review spec.json -o outputs/project` を実行する。終了2は原因を直し、古い版を成功として扱わない。
2. 複数枚の新規生成では、生成されたPPTXのページ順、タイトル、ステートメント、主要な根拠を構成案と照合する。数値・単位・出典の抜け、プレースホルダーの残りを確認する。図形の文言とページ順は必要に応じて `pptx-forge sync <deck> -o <新規の同期JSON>` で確認する。表・グラフは対象のプレビューを入力データと照合する。
3. 返ったdeckの親にあるpreviewの全PNGを画像として開き、文字切れ、線と文字の重なり、整列を検査する。複数枚は縮小して並べ、中心となるページに目が向くか、色や図形の意味がページをまたいで一貫しているかを確認する。rendererがlibreofficeなら代替描画と明示する。終了3や画像を閲覧できない場合は、視覚確認の状態と実施できた検査を伝える。
4. 問題があれば対象と周辺だけを直して同じプロジェクトへ再実行。初回に加え最大5回。解消時は終了、未解決なら該当箇所・修正案を提示して相談する。各版の隣に確認内容を review.md として残す。
5. 最終版の編集可能な PPTX の場所を伝える。

## 既存資料からの逆変換

1. JSON や添付ファイルの抽出依頼では `pptx-forge reverse 既存.pptx -o outputs/extracted` を新規フォルダーに実行する。
2. `report.json` で部品とプレビューの差分、抽出物、警告を確認する。SmartArt は XML のまま保持する。
3. フォルダー一式を保管し、`spec.json` の図形の値または `changes` を編集する。再生成は `pptx-forge build outputs/extracted/spec.json -o outputs/revised.pptx` を使う。

## 手動編集後の部分修正

1. 最新版を正として、版ごとに新しい出力先を使う。`pptx-forge sync 最新.pptx --previous 前回.pptx -o live.json`。前回版がなければ --previous を省く。古い設計JSONから再生成しない。
2. changes、warnings、対象と周辺を確認。ID欠落・重複や対応が曖昧な場合はユーザーに確認する。大きな変更は適用前に相談する。
3. 指示は配列で作る。複製・並べ替えには先頭に `{"slide_order":[2,1,2]}` のように全ページの元番号を指定する。重複分が複製となり、後続の slide は並べ替え後の番号を使う。例 `[{"slide":1,"id":"label","move_mm":[0,3]}]`。slide と折れ線の segment は1始まり。座標はスライド左上基準。move_mm、box_mm、points_mm（始終点）のいずれかと、text、font_pt、name を指定できる。混在書式の部分置換は text の代わりに `"replace_text":{"from":"100秒","to":"2分30秒"}` を使う。一致が1箇所の場合に置換し、前後の書式を保持する。表・グラフは同期結果で番地を確認し、各図形に `"table_cells":{"B2":34.5}` または `"chart_cells":{"B2":34.5}` を指定する。グラフは埋め込み Excel も更新する。
4. `pptx-forge patch 最新.pptx --snapshot live.json --changes 変更.json -o 修正版.pptx`。同期後の原本更新時は再同期して対象を再確認する。
5. `pptx-forge preview 修正版.pptx -o preview` で画像を検査し、再度 sync で前後差を確認する。修正ループは上記の上限に従う。同期JSONはbuildに渡さない。

## SVG の取り込み

1. `pptx-forge import-svg 図.svg -o outputs/図.json` を使う。16:9の一部に配置する場合は `--box 左 上 幅 高さ` をmmで追加する。出力先は新しい名前にする。
2. 未対応要素は対象IDとともに報告し、無断で省略・画像化しない。line の三角マーカーは標準寸法、text の位置と幅は推定。曲線は freeform になる。
3. 通常の review を実行し、元の SVG と照合して、文字、矢印、曲線の形、位置を確認する。

## リファレンス一覧

必要な詳細だけを参照する（Progressive Disclosure）。

| 分野 | 参照先 |
|---|---|
| 図形・ガント・作図パターン・リッチテキスト・数式 | [references/spec.md](references/spec.md) |
| 構成案検証（`outline`）・データ事前プロファイル（`profile-data`） | [references/outline.md](references/outline.md) |
| グラフ35種・表・画像・外部データ読込 | [references/research.md](references/research.md) |
| 有機分子構造・反応式・`asvg:svgBlip`・RDKit | [references/chemistry.md](references/chemistry.md) |
| 接着コネクタ（直線・カギ線・曲線） | [references/connectors.md](references/connectors.md) |
| SVG 取り込み・自由図形 | [references/svg.md](references/svg.md) |
| 既存テンプレート継承・`--master-only` | [references/templates.md](references/templates.md) |
| 同期・部分修正・配置・逆変換・Python API | [references/sync.md](references/sync.md) |
| 提出先別の書式設定（`prefs`）と承認 | [references/preferences.md](references/preferences.md) |
| Windows PowerPoint 診断・故障切り分け | [references/windows.md](references/windows.md) |
