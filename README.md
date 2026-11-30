# ToolNest Excel Merge

Merge every Excel / CSV file in a folder — and every sheet inside them — into one sheet.
Columns are matched **by header name**, so files with different column orders line up.

엑셀·CSV 파일 여러 개와 그 안의 시트를 한 시트로 합칩니다. 열 순서가 달라도 머리글 이름으로 맞춥니다.
フォルダー内のExcel・CSVファイルとすべてのシートを1枚に結合します。列の順番が違っても見出し名で揃えます。

## Features
- `.xlsx`, `.xlsm`, `.csv`, `.tsv` (old `.xls`: re-save as `.xlsx` first)
- Finds the real header row even under a title line
- Total / Subtotal / 합계 / 소계 / 合計 / 小計 rows go to a separate sheet
- Adds source file and sheet columns
- CSV: detects UTF-8, CP949 (Korean Excel), Shift_JIS (Japanese Excel); keeps leading zeros (`0012`); turns `1,250,000` into a number
- Korean / English / Japanese UI (auto from Windows language)
- 100% offline — nothing is uploaded

## Use it in your browser (no install)
The `web/` folder is a browser version with the same features. Files are read and merged
inside the browser and never uploaded. Embed it anywhere:

```html
<div id="toolnest-merge" data-lang="ko"></div>
<script src="https://cdn.jsdelivr.net/gh/balohani/toolnest-excel-merge@main/web/toolnest-merge.js"></script>
```
`data-lang`: `ko`, `en` or `ja`. Uses [ExcelJS](https://github.com/exceljs/exceljs) (MIT), bundled in `web/vendor/`.

## Sample files
`samples/` has a deliberately messy test set (title rows, different column orders, totals,
CP949 / Shift_JIS CSV). Merging it should give 16 rows and 5 excluded rows.

## Download (Windows app)
See **[Releases](https://github.com/balohani/toolnest-excel-merge/releases/latest)** → `ToolNest-ExcelMerge.exe`.

Windows may show "Windows protected your PC" because the app is new and unsigned.
Click **More info → Run anyway**. The full source code is in this repository.

## Build yourself
```
build.bat
```
or `python app.py` with `pip install openpyxl`.

Command line: `python merge_core.py <folder> [--lang ko|en|ja] [--keep-totals] [--no-source] [--source-row] [-o out.xlsx]`

## License
MIT
