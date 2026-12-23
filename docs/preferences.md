# 提出先別の好みと承認

**生成に使うのは承認済みの値だけ。** 提出先と変更項目ごとに、提案・承認・却下を分ける。テスト用の「社内報告」「経営会議」は架空の例。利用者の初期設定として登録しない。

## 1. Windowsで試す

ZIPを展開し、README.md があるフォルダで新しいPowerShellを開く。試験は個人用の設定と別の場所で行う。Python 3.11以上、追加パッケージ不要。

```powershell
$env:PYTHONPATH = (Resolve-Path .\src).Path
$env:PPTX_FORGE_HOME = Join-Path $PWD ("outputs\trial-" + [guid]::NewGuid().ToString("N"))
py -3 -m pptx_forge prefs list
py -3 -m pptx_forge prefs propose 社内報告 examples\prefs-report.json --reason "サンプルで書式の切り替えを試す"
py -3 -m pptx_forge prefs pending 社内報告
```

[設定例](../examples/prefs-report.json)は見出しの塗り、文字色、サイズ、AIへの指示の4項目。1項目1候補。初回のbeforeがnullなら保存値が未設定。図形の既定値は別途適用される。

1. 候補のprofile、key、before、after、evidenceを確認する。候補の適用範囲は指定した提出先の同じ役割の全図形。
2. 下記の「候補ID」を表示された16文字の値に置き換え、認めた項目だけ個別に承認する。塗りと文字色は可読性のため両方を確認する。
3. 不要な項目は同じ形式で approve を reject に変更する。修正案は元の候補を却下し、修正したJSONを再提案して改めて確認する。

```powershell
py -3 -m pptx_forge prefs approve 社内報告 候補ID
py -3 -m pptx_forge prefs show 社内報告
py -3 -m pptx_forge prefs history 社内報告
py -3 -m pptx_forge build examples\audience.json --no-profile -o outputs\baseline.pptx
py -3 -m pptx_forge build examples\audience.json --profile 社内報告 -o outputs\report.pptx
```

確認後は試験用のPowerShellを閉じる。環境変数を指定しない通常時の保存先はユーザーホームの `.pptx-forge/preferences.sqlite3`。同じ試験環境を再開するには prefs list の database に表示されたファイルの親フォルダを PPTX_FORGE_HOME に指定する。

## 2. 設定の優先順位

| 優先順 | 動作 |
|---|---|
| 1 | 設計JSONの個別指定。色、文字サイズなど明示した項目はそのまま使う |
| 2 | `--profile 提出先` の承認済み設定 |
| 3 | `default` の承認済み設定。提出先の指定を省いた場合はここから適用 |
| 4 | [指定テンプレートのテーマ](templates.md)とCLIの組み込み既定値 |

- 提出先は最初の提案で一覧に登録される。未承認の値は適用しない。未登録名を指定した生成は誤字による取り違えを避けるため停止する。
- validate、build、review は同じルールを使う。`--no-profile` は保存設定を無視する。PowerPointを描画するだけの操作は書式を変更しない。
- 差分JSONで値を null にして承認すると、その提出先での上書きを解除する。共通設定に戻す場合も承認が必要。配列は項目ごと入れ替える。
- 提案後に同一項目の共通設定や提出先設定が変わると、その候補の承認を拒否する。古い候補は却下して最新の値から再提案する。
- Python APIはファイルを暗黙に参照しない。必要な場合は `preferences.apply_settings(spec, preferences.read_profile("社内報告"))` の結果をbuildに渡す。

## 3. 設定キー

[入力例](../examples/audience.json)のように図形に role を指定する。省略した文字入り図形は body として扱う。文字も role もない装飾図形には適用しない。

| キー | 指定できる値 |
|---|---|
| gantt.symbols | `{"milestone":"star","deadline":"triangle"}` などの[ガント記号](spec.md#ガントチャート)。設計 JSON の symbols で指定した種類と個別の symbol が優先 |
| aspect | 16:9 または 4:3。座標の自動変換なし。はみ出しは検証エラー |
| title / statement / heading / body / caption / note | 接頭辞に .font、.font_pt、.color、.bold、.align、.fill、.stroke、.line_pt。例は heading.font_pt。既定サイズは順に24、20、18、16、16、12pt |
| chart / table | 共通で .font と .font_pt。chart はさらに .colors、.gridlines、.legend。table は .header_fill、.align |
| route | .stroke、.line_pt、.start、.end |
| guidance | AI用の自然言語の文字列配列。Skillが設計前に読む。CLI単体では文章を解釈しない |

## 4. 修正からの推定

**会話から**。Skillが修正指示を許可された設定キーに変換し、変更差分をJSONに保存する。prefs propose の --reason には短い根拠を渡す。CLIは会話を監視しない。根拠に機密情報を入れない。

**PPTXから**。利用者が比較対象を指定した場合だけ実行する。例は outputs/report.pptx で見出しを2つ変更し、outputs/edited.pptx に別名保存した場合。

```powershell
py -3 -m pptx_forge prefs infer 社内報告 outputs\report.pptx outputs\edited.pptx
py -3 -m pptx_forge prefs pending 社内報告
```

| 試験 | 期待結果 |
|---|---|
| P1 承認前後 | 提案直後は出力に影響なし。承認した項目だけが変わり、別の提出先には波及しない。default への承認だけは全提出先の継承対象 |
| P2 変更検出 | 一意な追跡ID・同じページ番号・同じrole・同じ本文の通常図形から、文字サイズ、フォント、太字、文字色、塗りの差分を候補化 |
| P3 重複 | 同じ資料ペアを再指定しても同じ根拠は二重計上しない。observations は異なる根拠の数。資料数や信頼確率ではない |
| P4 訂正と欠損 | 本文変更、IDの重複や消失、role不明は該当図形を除外。ページ数変更時は停止。テーマ参照色、段落ごとの異なる書式、配置・表・グラフの手動変更は推定対象外 |
| P5 失効 | 同じ項目の別案を先に承認した後、古い案の承認は拒否。却下済み・承認済み候補の再承認も拒否 |

untracked_after が増えた場合は元の生成ファイルと保存後のファイルを [Windows診断](windows.md) の --inspect で比較する。推定できない場合は手動で差分案を出し、名前だけで自動適用しない。

## 5. 記録と修正箇所

- [preferences.py](../src/pptx_forge/preferences.py) はローカルSQLiteの設定・提案・状態遷移を管理。DBは暗号化されない。ユーザー名や社内情報を含む設定・根拠は共有しない。
- [learning.py](../src/pptx_forge/learning.py) は明示された2ファイルを読取専用で比較。PPTX由来の根拠は資料ペアと図形IDのハッシュ、ページ番号と変更値を保存。本文とパスを根拠に保存しない。
- [cli.py](../src/pptx_forge/cli.py) は review の metadata.json に提出先と有効設定を保存する。spec.json には適用した書式が残る。再現時は --no-profile を使う。新しい提出先で生成する際は元の設計JSONを使う。
- [Skill](../skills/pptx-forge/SKILL.md) は利用者への確認を担当する。approve は明示的な決定コマンドであり、CLI内の追加確認画面や承認者認証はない。候補を提示しただけでは承認を実行しない。
