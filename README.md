# Excel-CSV-Converter

Excelファイル（.xlsx / .xlsm）をWeb画面に投げて、列ごとに処理を選んでCSVをダウンロードするツールです。
Excel横断検索（Excel_Multi-Sheet_Search）と同じ見た目・操作感に揃えています。

## できること

- 列ごとにプルダウンで処理を選択
  - そのまま
  - カット（列を削除）
  - 空白を削除（スペースだけのセルを空欄にし、前後の空白を除去。任意でセル内の空白も全部削除）
  - Round（ExcelのROUND互換＝四捨五入。小数桁は変更可、初期値2）
  - 空白削除＋Round
- 行のカット（Excelの行番号をカンマ区切り・範囲で指定。見出し行は対象外）
- プレビューで候補を色付け
  - 黄色：スペースだけのセル
  - 赤：`5.999999…` のように小数部が 9 や 0 の連続になっている数値（Round候補）
- CSV文字コード選択：UTF-8（BOM付き）／Shift_JIS／UTF-8
- 同じ見出し構成のファイルでは、前回の列の選択を自動で復元（`/data/settings.json` に保存）
- ODBC等の外部接続は実行しません。シートに保存されている値だけを読みます
  （数式・外部取得結果は Excel で最後に保存した時点の値になります）

## 使い方

1. Synology Container Manager で `docker-compose.yml` をプロジェクトとして取り込む
   （`/volume1/docker/excel-csv-converter/data` フォルダを作成）
2. ブラウザで `http://<NASのIP>:18090/` を開く
3. Excelファイルを選ぶ → 列ごとに処理を選ぶ → 「CSVをダウンロード」

## ローカル実行

```bash
pip install openpyxl
DATA_DIR=./data PORT=8080 python3 app/app.py
```
