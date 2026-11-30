import os
import shutil
import sys
import tempfile
from datetime import date

from openpyxl import Workbook, load_workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from merge_core import MergeOptions, coerce_csv_value, find_header_row, merge_folder  # noqa: E402


def make_samples(d):
    # 1) Korean xlsx: title row + blank row + header + data + 합계 row, two sheets
    wb = Workbook()
    ws = wb.active
    ws.title = "1월"
    ws.append(["2026년 1월 매출 (서울지점)"])
    ws.append([])
    ws.append(["날짜", "거래처", "품목", "수량", "금액"])
    ws.append([date(2026, 1, 3), "한빛상사", "레벨게이지", 2, 1250000])
    ws.append([date(2026, 1, 9), "대성기계", "플로트", 5, 300000])
    ws.append([None, "합계", None, 7, 1550000])
    ws2 = wb.create_sheet("2월")
    # different column order + extra column
    ws2.append(["거래처", "날짜", "금액", "수량", "품목", "담당자"])
    ws2.append(["한빛상사", date(2026, 2, 4), 900000, 1, "레벨게이지", "김"])
    ws2.append(["소계", None, 900000, 1, None, None])
    wb.create_sheet("빈시트")
    wb.save(os.path.join(d, "서울_매출.xlsx"))

    # 2) cp949 CSV with comma numbers and a leading-zero code
    csv_kr = "날짜,거래처,품목코드,수량,금액\n2026-03-01,부산유통,0012,3,\"1,200,000\"\n2026-03-02,울산산업,0450,1,\"80,000\"\n"
    open(os.path.join(d, "부산_매출.csv"), "wb").write(csv_kr.encode("cp949"))

    # 3) Shift_JIS CSV with full-width header spaces
    csv_jp = "日付,取引先,数量,金額\n2026/03/05,東京商事,4,\"500,000\"\n合計,,4,\"500,000\"\n"
    open(os.path.join(d, "tokyo.csv"), "wb").write(csv_jp.encode("shift_jis"))

    # 4) English tab-separated with header spacing differences
    open(os.path.join(d, "us.tsv"), "w", encoding="utf-8").write(
        "Date\tCustomer\t Amount \nMar 6\tAcme\t42.5\nTotal\t\t42.5\n"
    )
    # 5) temp lock file and old xls should be skipped
    open(os.path.join(d, "~$서울_매출.xlsx"), "wb").write(b"lock")
    open(os.path.join(d, "old.xls"), "wb").write(b"\xd0\xcf")


def test_end_to_end():
    d = tempfile.mkdtemp()
    try:
        make_samples(d)
        logs = []
        out = os.path.join(d, "result.xlsx")
        res = merge_folder(d, MergeOptions(language="ko", output_path=out), log=logs.append)
        assert res is not None
        wb = load_workbook(out)
        ws = wb["합친결과"]
        header = [c.value for c in ws[1]]
        assert header[:2] == ["원본파일", "원본시트"]
        # columns matched by name across files; new columns appended
        for col in ["날짜", "거래처", "품목", "수량", "금액", "담당자", "품목코드", "日付", "Amount"]:
            assert col in header, col
        assert header.count("금액") == 1
        rows = [[c.value for c in r] for r in ws.iter_rows(min_row=2)]
        # 2 (1월) + 1 (2월) + 2 (부산) + 1 (tokyo) + 1 (us) = 7 data rows
        assert len(rows) == 7, rows
        idx = {h: i for i, h in enumerate(header)}
        busan = [r for r in rows if r[0] == "부산_매출.csv"]
        assert busan[0][idx["금액"]] == 1200000            # comma number -> int
        assert busan[0][idx["품목코드"]] == "0012"          # leading zero kept
        feb = [r for r in rows if r[1] == "2월"][0]
        assert feb[idx["거래처"]] == "한빛상사" and feb[idx["금액"]] == 900000  # reordered cols OK
        assert feb[idx["담당자"]] == "김"
        # totals moved
        ex = wb["제외된행"]
        assert ex.max_row - 1 == 4  # 합계, 소계, 合計, Total
        # report lists empty sheet
        rep = [[c.value for c in r] for r in wb["작업요약"].iter_rows(min_row=2)]
        assert any(r[1] == "빈시트" and r[5] == "빈 시트" for r in rep)
        assert any("xls" in m for m in logs)
        assert not any("~$" in (r[0] or "") for r in rows)
    finally:
        shutil.rmtree(d)


def test_keep_totals_and_no_source():
    d = tempfile.mkdtemp()
    try:
        make_samples(d)
        out = os.path.join(d, "r.xlsx")
        merge_folder(d, MergeOptions(language="en", output_path=out,
                                     exclude_totals=False, add_source_columns=False), log=lambda m: None)
        wb = load_workbook(out)
        ws = wb["Merged"]
        header = [c.value for c in ws[1]]
        assert "원본파일" not in header and "Source file" not in header
        assert "날짜" in header
        assert ws.max_row - 1 == 11  # 7 + 4 total rows kept
        assert "Excluded rows" not in wb.sheetnames
    finally:
        shutil.rmtree(d)


def test_helpers():
    assert coerce_csv_value("1,250,000") == 1250000
    assert coerce_csv_value("3.5") == 3.5
    assert coerce_csv_value("0012") == "0012"
    assert coerce_csv_value("010-1234-5678") == "010-1234-5678"
    assert coerce_csv_value("1234567890123456789") == "1234567890123456789"
    assert coerce_csv_value("１２３") == 123  # full-width digits
    rows = [["2026 report"], [], ["A", "B", "C"], [1, 2, 3]]
    assert find_header_row(rows) == 2


if __name__ == "__main__":
    test_helpers()
    test_end_to_end()
    test_keep_totals_and_no_source()
    print("ALL TESTS PASSED")
