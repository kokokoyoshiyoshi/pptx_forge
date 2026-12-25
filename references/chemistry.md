# 有機分子構造・反応式の描画（RDKit・`asvg:svgBlip`）

`pptx-forge` は、PowerPoint 2019 / Microsoft 365 以降が対応するベクタ埋め込み仕様（`asvg:svgBlip`）と PNG/JPEG フォールバックを組み合わせて、拡大しても劣化しない有機分子構造式・反応式をスライドへ配置できます。

コア本体は Python 3.11+ 標準ライブラリのみを維持しています。RDKit は任意依存（optional dependency）です。

## 1. 導入と実行環境の解決順

### 同じ Python 環境へ導入する

```sh
python -m pip install "pptx-forge[chem]"
```

または既存の環境へ `rdkit` を直接導入します（`python -m pip install rdkit`）。

### 別の conda / venv 環境の RDKit を使う

メインの Python 環境へ RDKit を入れず、RDKit 導入済みの別 Python 実行ファイルをサブプロセスで呼び出すこともできます。

```sh
export PPTX_FORGE_RDKIT_PYTHON=/path/to/chem-env/bin/python
pptx-forge build deck.json -o outputs/deck.pptx
```

RDKit 実行環境は次の優先順で解決されます。

1. `molecule` オブジェクトの `rdkit_python`（または `render-mol --rdkit-python`）
2. 現在の Python プロセス内での遅延 `import rdkit`
3. 環境変数 `PPTX_FORGE_RDKIT_PYTHON`

いずれも見つからない場合は、導入手順と環境変数を案内するエラーを送出します。

## 2. 設計 JSON：`type: "molecule"`

最上位、`group` 内、テンプレートの `slot`（最上位のみ）のいずれでも配置できます。生成した SVG と PNG フォールバックの両方を `ppt/media/` へ格納し、`asvg:svgBlip`（URI `{96DAC541-7B7A-43D3-8B79-37D633B846F1}`）と `a:blip` で関連付けます。

```json
{
  "version": 1,
  "unit": "mm",
  "aspect": "16:9",
  "slides": [
    {
      "objects": [
        {
          "id": "aspirin",
          "name": "アスピリン構造式",
          "type": "molecule",
          "box": [20, 35, 130, 90],
          "smiles": "CC(=O)Oc1ccccc1C(=O)O",
          "style": "acs1996",
          "highlight_smarts": [
            {"smarts": "C(=O)O", "color": "#F4A261"},
            {"smarts": "c1ccccc1", "color": "#A8DADC"}
          ],
          "legend": "Aspirin (MW 180.16)",
          "transparent": true,
          "dpi": 300
        },
        {
          "id": "esterification",
          "name": "フィッシャーエステル化",
          "type": "molecule",
          "box": [165, 45, 155, 70],
          "reaction": "CC(=O)O.CCO>>CC(=O)OCC.O",
          "transparent": false,
          "dpi": 300
        }
      ]
    }
  ]
}
```

| 項目 | 必須 | 説明 |
|---|---|---|
| `smiles` / `reaction` | いずれか一方 | 分子の SMILES または反応式の SMILES / SMARTS（排他必須） |
| `box` / `slot` | 必須 | 配置領域（mm 等の資料単位、またはテンプレート最上位の `slot` 番号） |
| `style` | 任意 | `"acs1996"`（既定・パディング／二重結合間隔／サンセリフ体に ACS 1996 様式を適用し、`box` 寸法へ自動フィットしつつ線幅・文字サイズをスライド寸法比例で調整）または `"standard"` |
| `highlight_smarts` | 任意 | `smiles` 専用。SMARTS 文字列、または `[{"smarts": "...", "color": "#RRGGBB"}]` |
| `highlight_atoms` | 任意 | `smiles` 専用。強調する 0 始まりの原子番号配列 |
| `highlight_color` | 任意 | 6 桁 RGB 16 進（例: `"#FFB3B3"`）。`highlight_atoms` と色省略時の既定色 |
| `legend` | 任意 | `smiles` 専用。構造式下部のラベル文字列（RDKit 内蔵フォントは ASCII / ラテン文字向け。日本語ラベルは別の `textbox` を使用） |
| `transparent` | 任意 | 真偽値（既定 `false`）。`true` で透過背景（`clearBackground = False`） |
| `dpi` | 任意 | 72〜600 の数値（既定 `300`）。`box` 寸法から縦横比を保ち `[120, 4096]` px へ算出 |
| `alt_text` | 任意 | 代替テキスト（`p:cNvPr/@descr`）。省略時は `name`、次に `smiles` / `reaction` を自動設定 |
| `crop` | 任意 | 左・上・右・下のトリミング百分率（4 値配列） |
| `rdkit_python` | 任意 | この要素に使う RDKit 導入済み Python 実行ファイルのパス |

### `review` 時のスナップショット凍結

`pptx-forge review` は `molecule` を事前に SVG と PNG へ描画して履歴フォルダーへ保存し、履歴内の `spec.json` 上は `type: "image"`（`source` + `svg_source`）へ変換します。これにより、**RDKit を導入していない環境でも過去の `review` 履歴をそのまま再ビルドできます**。

## 3. 既存 SVG のベクタ埋め込み：`image` + `svg_source`

RDKit を使わず、手元の SVG と PNG/JPEG フォールバックを対にして埋め込むこともできます。

```json
{
  "id": "mol_fig",
  "name": "構造図",
  "type": "image",
  "box": [20, 30, 120, 80],
  "source": "mol.png",
  "svg_source": "mol.svg",
  "alt_text": "目的化合物の2次元構造式"
}
```

- `svg_source` を指定すると、PNG/JPEG（`source`）と SVG（`svg_source`）の両方を `ppt/media/` へ格納し、`[Content_Types].xml` に `image/svg+xml` を登録して `asvg:svgBlip` 形式で埋め込みます。
- 取り込む SVG は UTF-8 へ正規化（XML 宣言の `iso-8859-1` も UTF-8 へ変換）し、`<svg` ルート要素の存在を確認します。安全性のため `<!DOCTYPE`、`<?xml-stylesheet`、`<script` を含む SVG は拒否します。
- `svg_source` を省略した従来の `image` は従来どおり PNG/JPEG のみを埋め込みます。

## 4. 単体出力コマンド：`render-mol`

SVG と任意の PNG フォールバックをファイルへ直接出力します。既存ファイルは上書きしません。

```sh
pptx-forge render-mol \
  --smiles "CC(=O)Oc1ccccc1C(=O)O" \
  -o outputs/aspirin.svg \
  --png outputs/aspirin.png \
  --width-mm 120 --height-mm 80 \
  --style acs1996 \
  --highlight-smarts "C(=O)O" \
  --legend "Aspirin" \
  --transparent \
  --dpi 300
```

反応式を出力する場合は `--smiles` の代わりに `--reaction` を指定します。外部 Python 環境を使う場合は `--rdkit-python` または環境変数 `PPTX_FORGE_RDKIT_PYTHON` を指定します。

## 5. ライセンスと互換性

- **RDKit ライセンス**：RDKit は **BSD-3-Clause** ライセンスで配布されている外部オープンソースライブラリです。`pptx-forge` 本体には同梱せず、任意依存（`[project.optional-dependencies] chem = ["rdkit"]`）として利用者が導入します。
- **PowerPoint 互換性**：`asvg:svgBlip` は PowerPoint 2019 / Microsoft 365 以降でベクタ表示され、非対応環境や `preflight` 簡易プレビューでは PNG/JPEG フォールバックが使用されます。Windows 版 PowerPoint 実機での描画確認は未実施です。
