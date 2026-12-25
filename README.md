# 一関営業所管轄 時刻表作成プロジェクト (`IchinosekiTimetable`)

岩手県交通 一関営業所管轄内の時刻表を作成・管理するための独立プロジェクトです（`DiaDesk` とは別管理）。
PDF や Excel 形式の元データ・フォーマットを読み込み、構造解析 → 中間データ（JSON）化 → 各種時刻表出力を行うための基盤を提供します。

## ディレクトリ構成

- `input/pdf/` : 解析対象の PDF ファイルを配置
- `input/excel/` : 解析対象の Excel ファイル（`.xlsx`, `.xlsm`, `.xls`）を配置
- `output/parsed/` : 解析結果（JSON / 構造診断レポート Markdown）の出力先
- `output/generated/` : 生成した時刻表データ・出力物の保存先
- `templates/` : 読み込みフォーマットごとのマッピング定義（プロファイルJSON）
- `parsers/` : PDF / Excel 解析プログラム
  - `parse_cli.py` : Python 統合CLI（PDF / Excel 両対応・構造診断・JSON出力）
  - `pdf_parser.py` : PDF 解析モジュール（`pdfplumber` ベース）
  - `excel_parser.py` : Excel 解析モジュール（`openpyxl` / `xlrd` 対応）
  - `common.py` : 時刻正規化・表記揺れ補正・検算・共通データモデル
  - `parse_excel.ps1` : **Python不要** の Windows PowerShell ネイティブ Excel 解析スクリプト
- `web/` : ブラウザ上で PDF / Excel をドラッグ＆ドロップして構造確認・JSON出力できるインスペクターUI
- `ツール起動.bat` : `web/` の解析インスペクターをローカルサーバーで起動

## 使い方

### 1. PowerShell で Excel を解析（追加ソフト不要・即実行可能）

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\parsers\parse_excel.ps1 -InputPath .\input\excel\sample.xlsx
```

### 2. ブラウザ UI で PDF / Excel を解析（追加ソフト不要）

`ツール起動.bat` をダブルクリックするとブラウザで解析インスペクターが開きます。
PDF または Excel ファイルをドラッグ＆ドロップすると、シート・ページ・表・結合セル・時刻セルを可視化し、JSON として保存できます。

### 3. Python CLI で PDF / Excel を一括解析（推奨・自動化向け）

Python 3.10+ 環境で依存パッケージをインストール後、実行します。

```powershell
pip install -r requirements.txt

# 単一ファイルを解析（PDF / Excel 自動判別）
python parsers/parse_cli.py input/pdf/sample.pdf

# フォルダ内を一括解析して構造診断レポートも出力
python parsers/parse_cli.py input/ --inspect --out-dir output/parsed
```

## 今後の拡張手順（フォーマット読み込み後）

1. 元となるフォーマット（PDF または Excel）を `input/pdf/` または `input/excel/` に配置
2. 解析ツールで構造診断レポートと中間JSONを出力し、セル配置・結合・時刻表記・注釈ルールを確認
3. `templates/` に専用プロファイルを作成し、出力先フォーマットに合わせた時刻表ジェネレーターを実装
