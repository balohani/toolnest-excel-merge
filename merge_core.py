"""ToolNest Excel Merge - core logic (no GUI).

Merges every .xlsx / .xlsm / .csv file in a folder, and every sheet inside
them, into one sheet. Columns are matched by header name, not position.
Nothing leaves the PC.
"""
from __future__ import annotations

import csv
import io
import locale
import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from typing import Callable, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

VERSION = "1.0.0"
SUPPORTED_EXT = (".xlsx", ".xlsm", ".csv", ".tsv", ".txt")
HEADER_SCAN_ROWS = 20

# Words that mark a totals row (compared after NFKC + lowercase + no spaces)
TOTAL_WORDS = {
    "합계", "총계", "소계", "총합계", "누계",
    "total", "totals", "subtotal", "sub-total", "grandtotal", "sum",
    "合計", "小計", "総計", "総合計", "計",
}

# ---------------------------------------------------------------- i18n
TEXT = {
    "ko": {
        "out_name": "합친결과",
        "sheet_merged": "합친결과",
        "sheet_excluded": "제외된행",
        "sheet_report": "작업요약",
        "col_file": "원본파일",
        "col_sheet": "원본시트",
        "col_row": "원본행",
        "rep_header": ["파일", "시트", "머리글 행", "합친 행 수", "제외한 행 수", "메모"],
        "note_no_header": "머리글을 찾지 못해 건너뜀",
        "note_empty": "빈 시트",
        "note_read_fail": "읽기 실패: {err}",
        "note_encoding": "인코딩 {enc}",
        "log_found": "파일 {n}개를 찾았어요.",
        "log_file": "읽는 중: {name}",
        "log_done": "완료! {rows}행을 합쳐서 저장했어요: {path}",
        "log_none": "합칠 파일이 없어요. (.xlsx .xlsm .csv)",
        "log_xls": "옛날 .xls 파일은 엑셀에서 .xlsx로 다시 저장한 뒤 넣어 주세요: {name}",
    },
    "en": {
        "out_name": "Merged",
        "sheet_merged": "Merged",
        "sheet_excluded": "Excluded rows",
        "sheet_report": "Report",
        "col_file": "Source file",
        "col_sheet": "Source sheet",
        "col_row": "Source row",
        "rep_header": ["File", "Sheet", "Header row", "Rows merged", "Rows excluded", "Note"],
        "note_no_header": "No header row found, skipped",
        "note_empty": "Empty sheet",
        "note_read_fail": "Could not read: {err}",
        "note_encoding": "Encoding {enc}",
        "log_found": "Found {n} file(s).",
        "log_file": "Reading: {name}",
        "log_done": "Done! Merged {rows} rows into: {path}",
        "log_none": "No files to merge. (.xlsx .xlsm .csv)",
        "log_xls": "Old .xls files: please re-save as .xlsx in Excel first: {name}",
    },
    "ja": {
        "out_name": "結合結果",
        "sheet_merged": "結合結果",
        "sheet_excluded": "除外した行",
        "sheet_report": "処理結果",
        "col_file": "元ファイル",
        "col_sheet": "元シート",
        "col_row": "元の行",
        "rep_header": ["ファイル", "シート", "見出し行", "結合した行数", "除外した行数", "メモ"],
        "note_no_header": "見出し行が見つからないためスキップ",
        "note_empty": "空のシート",
        "note_read_fail": "読み込み失敗: {err}",
        "note_encoding": "文字コード {enc}",
        "log_found": "{n} 個のファイルが見つかりました。",
        "log_file": "読み込み中: {name}",
        "log_done": "完了しました! {rows} 行を結合して保存しました: {path}",
        "log_none": "結合するファイルがありません。(.xlsx .xlsm .csv)",
        "log_xls": "古い .xls ファイルは Excel で .xlsx に保存し直してください: {name}",
    },
}


def detect_language() -> str:
    """Pick ko / ja / en from the OS locale."""
    candidates = []
    try:
        candidates.append(locale.getlocale()[0] or "")
    except Exception:
        pass
    for var in ("LANG", "LC_ALL", "LC_MESSAGES"):
        candidates.append(os.environ.get(var, ""))
    if os.name == "nt":
        try:
            import ctypes
            lang_id = ctypes.windll.kernel32.GetUserDefaultUILanguage()
            candidates.append(locale.windows_locale.get(lang_id, ""))
        except Exception:
            pass
    joined = " ".join(c.lower() for c in candidates if c)
    if "ko" in joined or "korean" in joined:
        return "ko"
    if "ja" in joined or "japanese" in joined:
        return "ja"
    return "en"


# ---------------------------------------------------------------- helpers
def norm(text) -> str:
    """Normalize a header / label for matching: NFKC, lower, no spaces."""
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text))
    s = re.sub(r"\s+", "", s).strip().lower()
    return s


def is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


_NUM_RE = re.compile(r"^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$")
# 2026-03-01, 2026/3/1, 2026.03.01, 2026年3月1日 (date only; times stay text)
_DATE_RE = re.compile(r"^(\d{4})[-/.年]\s?(\d{1,2})[-/.月]\s?(\d{1,2})日?\.?$")


def coerce_csv_value(v: str):
    """Turn CSV text into a number where it clearly is one.

    '1,250,000' -> 1250000, '3.5' -> 3.5.
    Keeps text: '0012' (leading zero codes), '010-1234-5678', long IDs.
    """
    if v is None:
        return None
    s = v.strip()
    if s == "":
        return None
    s_nfkc = unicodedata.normalize("NFKC", s)
    m = _DATE_RE.match(s_nfkc)
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return s
    if not _NUM_RE.match(s_nfkc):
        return s
    digits = s_nfkc.lstrip("+-").split(".")[0].replace(",", "")
    if len(digits) > 1 and digits.startswith("0"):
        return s  # leading zero: product code, zip code, etc.
    if len(digits) > 15:
        return s  # too long for Excel precision (card numbers, IDs)
    try:
        num = float(s_nfkc.replace(",", ""))
        return int(num) if num.is_integer() and "." not in s_nfkc else num
    except ValueError:
        return s


def is_total_row(row: list) -> bool:
    for v in row[:4]:
        if isinstance(v, str) and norm(v) in TOTAL_WORDS:
            return True
    return False


def find_header_row(rows: list[list]) -> int | None:
    """Return index of the most likely header row in the first rows.

    A header row is the first row with many text cells that is as wide as
    the data below it. Title rows ("2026년 3월 매출") are narrower, so skipped.
    """
    scan = rows[:HEADER_SCAN_ROWS]
    if not scan:
        return None
    widths = [sum(1 for v in r if not is_blank(v)) for r in rows[:200]]
    data_width = max(widths) if widths else 0
    if data_width == 0:
        return None
    best = None
    for i, r in enumerate(scan):
        filled = [v for v in r if not is_blank(v)]
        if len(filled) < max(2, int(data_width * 0.6)):
            continue
        text_cells = sum(
            1 for v in filled
            if isinstance(v, str) and not _NUM_RE.match(unicodedata.normalize("NFKC", v.strip()))
        )
        if text_cells >= max(2, int(len(filled) * 0.7)):
            best = i
            break
    if best is None and data_width == 1:
        return 0
    return best


# ---------------------------------------------------------------- readers
@dataclass
class SheetData:
    file_name: str
    sheet_name: str
    rows: list[list]
    note: str = ""


def read_xlsx(path: str) -> list[SheetData]:
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    try:
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            out.append(SheetData(os.path.basename(path), ws.title, rows))
    finally:
        wb.close()
    return out


def _plausibility(text: str) -> float:
    """Score how much decoded text looks like real Korean / Japanese / Latin.

    Shift_JIS bytes are often valid CP949 (and the other way round), so we
    decode with every candidate and keep the one that reads most naturally.
    """
    score = 0.0
    for ch in text:
        o = ord(ch)
        if 0xAC00 <= o <= 0xD7A3:  # Hangul syllable
            # The 2,350 common syllables (KS X 1001) have a CP949 lead byte
            # of 0xB0+. Mis-decoded Shift_JIS lands in the rare UHC extension.
            if ch.encode("cp949")[0] >= 0xB0:
                score += 1
            else:
                score -= 2
        elif 0x3040 <= o <= 0x30FF:  # hiragana / katakana
            score += 1.5
        elif 0xFF61 <= o <= 0xFF9F:  # half-width katakana: rare in real data
            score -= 1
        elif 0x4E00 <= o <= 0x9FFF:  # CJK ideograph
            score += 0.3
        elif o == 0xFFFD or 0x80 <= o <= 0x9F:
            score -= 3
    return score


def decode_bytes(raw: bytes) -> tuple[str, str]:
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig"), "utf-8-sig"
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16"
    try:
        return raw.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        pass
    best = None
    for enc in ("cp949", "cp932"):
        try:
            txt = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        s = _plausibility(txt)
        if best is None or s > best[0]:
            best = (s, txt, enc)
    if best:
        return best[1], best[2]
    return raw.decode("latin-1"), "latin-1"


def read_csv(path: str) -> tuple[SheetData, str]:
    raw = open(path, "rb").read()
    text, used = decode_bytes(raw)
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
        delim = dialect.delimiter
    except csv.Error:
        delim = "\t" if path.lower().endswith(".tsv") else ","
    reader = csv.reader(io.StringIO(text), delimiter=delim)
    rows = [[coerce_csv_value(c) for c in r] for r in reader]
    return SheetData(os.path.basename(path), os.path.splitext(os.path.basename(path))[0], rows), used


# ---------------------------------------------------------------- merge
@dataclass
class MergeOptions:
    exclude_totals: bool = True
    add_source_columns: bool = True
    add_source_row: bool = False
    language: str = "en"
    output_path: str | None = None


@dataclass
class MergeResult:
    output_path: str
    merged_rows: int
    excluded_rows: int
    report: list[list] = field(default_factory=list)


def list_input_files(folder: str, output_path: str | None = None) -> tuple[list[str], list[str]]:
    files, old_xls = [], []
    out_abs = os.path.abspath(output_path) if output_path else None
    for name in sorted(os.listdir(folder), key=lambda s: s.lower()):
        p = os.path.join(folder, name)
        if not os.path.isfile(p) or name.startswith("~$") or name.startswith("."):
            continue
        if out_abs and os.path.abspath(p) == out_abs:
            continue
        low = name.lower()
        if low.endswith(".xls"):
            old_xls.append(name)
        elif low.endswith(SUPPORTED_EXT):
            if low.endswith(".txt"):
                continue  # only take .txt if user adds it explicitly later
            files.append(p)
    return files, old_xls


def default_output_path(folder: str, lang: str) -> str:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(folder, f"{TEXT[lang]['out_name']}_{stamp}.xlsx")


def merge_folder(
    folder: str,
    options: MergeOptions | None = None,
    log: Callable[[str], None] = print,
    files: Iterable[str] | None = None,
) -> MergeResult | None:
    opt = options or MergeOptions()
    t = TEXT.get(opt.language, TEXT["en"])
    out_path = opt.output_path or default_output_path(folder, opt.language)

    if files is None:
        files, old_xls = list_input_files(folder, out_path)
        for name in old_xls:
            log(t["log_xls"].format(name=name))
    files = list(files)
    if not files:
        log(t["log_none"])
        return None
    log(t["log_found"].format(n=len(files)))

    columns: list[str] = []          # display names, first-seen order
    col_index: dict[str, int] = {}   # normalized -> position
    merged: list[tuple[str, str, int, dict]] = []
    excluded: list[tuple[str, str, int, list]] = []
    report: list[list] = []

    for path in files:
        name = os.path.basename(path)
        log(t["log_file"].format(name=name))
        try:
            if path.lower().endswith((".xlsx", ".xlsm")):
                sheets = read_xlsx(path)
            else:
                sd, enc = read_csv(path)
                sd.note = t["note_encoding"].format(enc=enc)
                sheets = [sd]
        except Exception as e:  # noqa: BLE001 - report and continue
            report.append([name, "", "", 0, 0, t["note_read_fail"].format(err=e)])
            continue

        for sd in sheets:
            rows = sd.rows
            if not any(any(not is_blank(v) for v in r) for r in rows):
                report.append([sd.file_name, sd.sheet_name, "", 0, 0, t["note_empty"]])
                continue
            h = find_header_row(rows)
            if h is None:
                report.append([sd.file_name, sd.sheet_name, "", 0, 0, t["note_no_header"]])
                continue

            header = rows[h]
            mapping: dict[int, int] = {}
            seen_here: dict[str, int] = {}
            for ci, hv in enumerate(header):
                if is_blank(hv):
                    continue
                key = norm(hv)
                # same header twice in one sheet -> keep both as name, name(2)
                seen_here[key] = seen_here.get(key, 0) + 1
                if seen_here[key] > 1:
                    key = f"{key}#{seen_here[key]}"
                    display = f"{str(hv).strip()} ({seen_here[key.split('#')[0]]})"
                else:
                    display = str(hv).strip()
                if key not in col_index:
                    col_index[key] = len(columns)
                    columns.append(display)
                mapping[ci] = col_index[key]

            n_merged = n_excl = 0
            for ri in range(h + 1, len(rows)):
                r = rows[ri]
                if all(is_blank(v) for v in r):
                    continue
                rec = {}
                for ci, v in enumerate(r):
                    if ci in mapping and not is_blank(v):
                        rec[mapping[ci]] = v
                if opt.exclude_totals and is_total_row(r):
                    # keep the "합계/Total" label even if it sat under a blank header
                    label = next(v for v in r[:4] if isinstance(v, str) and norm(v) in TOTAL_WORDS)
                    if label not in rec.values() and mapping:
                        first = min(mapping.values())
                        rec.setdefault(first, label)
                    excluded.append((sd.file_name, sd.sheet_name, ri + 1, rec))
                    n_excl += 1
                    continue
                if rec:
                    merged.append((sd.file_name, sd.sheet_name, ri + 1, rec))
                    n_merged += 1
            report.append([sd.file_name, sd.sheet_name, h + 1, n_merged, n_excl, sd.note])

    _write_output(out_path, columns, merged, excluded, report, opt, t)
    log(t["log_done"].format(rows=len(merged), path=out_path))
    return MergeResult(out_path, len(merged), len(excluded), report)


def _write_output(out_path, columns, merged, excluded, report, opt, t):
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="EDEDED")
    bold = Font(bold=True)

    ws = wb.active
    ws.title = t["sheet_merged"]
    src_cols = []
    if opt.add_source_columns:
        src_cols = [t["col_file"], t["col_sheet"]]
        if opt.add_source_row:
            src_cols.append(t["col_row"])
    ws.append(src_cols + columns)
    for file_name, sheet_name, row_no, rec in merged:
        src = []
        if opt.add_source_columns:
            src = [file_name, sheet_name] + ([row_no] if opt.add_source_row else [])
        ws.append(src + [rec.get(i) for i in range(len(columns))])
    _style_header(ws, len(src_cols) + len(columns), head_fill, bold)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            v = cell.value
            if isinstance(v, datetime) and v.hour == v.minute == v.second == 0:
                cell.number_format = "yyyy-mm-dd"

    if excluded:
        we = wb.create_sheet(t["sheet_excluded"])
        we.append([t["col_file"], t["col_sheet"], t["col_row"]] + columns)
        for file_name, sheet_name, row_no, rec in excluded:
            we.append([file_name, sheet_name, row_no] + [rec.get(i) for i in range(len(columns))])
        _style_header(we, 3 + len(columns), head_fill, bold)

    wr = wb.create_sheet(t["sheet_report"])
    wr.append(t["rep_header"])
    for line in report:
        wr.append(line)
    _style_header(wr, len(t["rep_header"]), head_fill, bold)
    wr.append([])
    wr.append([f"ToolNest Excel Merge v{VERSION}"])

    wb.save(out_path)


def _style_header(ws, ncols, fill, font):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = fill
        cell.font = font
        width = max(10, min(40, len(str(cell.value or "")) * 2 + 4))
        ws.column_dimensions[get_column_letter(c)].width = width
    ws.freeze_panes = "A2"


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="Merge all Excel/CSV files in a folder")
    ap.add_argument("folder")
    ap.add_argument("--lang", choices=["ko", "en", "ja"], default=None)
    ap.add_argument("--keep-totals", action="store_true")
    ap.add_argument("--no-source", action="store_true")
    ap.add_argument("--source-row", action="store_true")
    ap.add_argument("-o", "--output")
    a = ap.parse_args()
    merge_folder(
        a.folder,
        MergeOptions(
            exclude_totals=not a.keep_totals,
            add_source_columns=not a.no_source,
            add_source_row=a.source_row,
            language=a.lang or detect_language(),
            output_path=a.output,
        ),
    )
