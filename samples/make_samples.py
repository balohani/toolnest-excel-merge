"""Create a realistic, deliberately messy sample set for testing ToolNest Excel Merge.

Every case below is one of the things the tool is supposed to handle.
Expected totals are printed so the result can be checked by eye.
"""
import os
import sys
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Font

out = sys.argv[1] if len(sys.argv) > 1 else "samples"
os.makedirs(out, exist_ok=True)


def save(wb, name):
    wb.save(os.path.join(out, name))


# 1) 서울지점: 제목 줄 + 빈 줄 + 머리글 + 합계 줄, 시트 3개(1월·2월·메모)
wb = Workbook()
ws = wb.active
ws.title = "1월"
ws.append(["2026년 1월 매출 현황 (서울지점)"])
ws["A1"].font = Font(bold=True, size=14)
ws.append([])
ws.append(["날짜", "거래처", "품목", "수량", "단가", "금액"])
r1 = [
    [date(2026, 1, 5), "한빛상사", "레벨게이지 LG-200", 2, 625000],
    [date(2026, 1, 12), "대성기계", "마그네틱 플로트", 10, 38000],
    [date(2026, 1, 19), "새한산업", "레벨게이지 LG-300", 1, 890000],
    [date(2026, 1, 27), "동원테크", "리미트 스위치", 6, 54000],
]
for d, c, p, q, u in r1:
    ws.append([d, c, p, q, u, q * u])
ws.append([None, "합계", None, sum(x[3] for x in r1), None, sum(x[3] * x[4] for x in r1)])

ws2 = wb.create_sheet("2월")
ws2.append(["2026년 2월 매출 현황 (서울지점)"])
ws2.append(["날짜", "거래처", "품목", "수량", "단가", "금액"])
r2 = [
    [date(2026, 2, 3), "한빛상사", "레벨게이지 LG-200", 3, 625000],
    [date(2026, 2, 17), "대성기계", "마그네틱 플로트", 4, 38000],
]
for d, c, p, q, u in r2:
    ws2.append([d, c, p, q, u, q * u])
ws2.append([None, "합계", None, sum(x[3] for x in r2), None, sum(x[3] * x[4] for x in r2)])

ws3 = wb.create_sheet("메모")  # 빈 시트 → 작업요약에 '빈 시트'로 표시돼야 함
save(wb, "01_서울지점_1-2월.xlsx")

# 2) 부산지점: 열 순서가 다름 + 담당자 열 추가 + '소계' 줄
wb = Workbook()
ws = wb.active
ws.title = "부산"
ws.append(["거래처", "날짜", "금액", "수량", "품목", "담당자"])
r3 = [
    ["해성기공", date(2026, 1, 8), 1250000, 2, "레벨게이지 LG-200", "김민수"],
    ["부산유통", date(2026, 1, 22), 380000, 10, "마그네틱 플로트", "이지은"],
    ["해성기공", date(2026, 2, 14), 890000, 1, "레벨게이지 LG-300", "김민수"],
]
for row in r3:
    ws.append(row)
ws.append(["소계", None, sum(x[2] for x in r3), sum(x[3] for x in r3), None, None])
save(wb, "02_부산지점_열순서다름.xlsx")

# 3) 대구지점 CSV: 엑셀에서 'CSV(쉼표로 분리)'로 저장한 형태(CP949), 천 단위 쉼표, 앞자리 0 품목코드
csv = (
    "날짜,거래처,품목코드,품목,수량,금액\n"
    "2026-03-02,대구정밀,0012,마그네틱 플로트,4,\"152,000\"\n"
    "2026-03-09,성서산업,0450,레벨게이지 LG-200,2,\"1,250,000\"\n"
    "2026-03-23,대구정밀,0012,마그네틱 플로트,6,\"228,000\"\n"
)
open(os.path.join(out, "03_대구지점_CP949.csv"), "wb").write(csv.encode("cp949"))

# 4) 일본 거래처 CSV: Shift_JIS (한국어 CP949로 잘못 읽으면 글자가 깨짐) + 合計 줄
csv_jp = (
    "日付,取引先,品目,数量,金額\n"
    "2026/03/05,東京商事,レベル計 LG-200,2,\"1,250,000\"\n"
    "2026/03/18,大阪機工,フロート,5,\"190,000\"\n"
    "合計,,,7,\"1,440,000\"\n"
)
open(os.path.join(out, "04_일본거래처_ShiftJIS.csv"), "wb").write(csv_jp.encode("shift_jis"))

# 5) 영문 TSV(탭 구분, UTF-8): 머리글 앞뒤 공백 + Total 줄
open(os.path.join(out, "05_US_customer.tsv"), "w", encoding="utf-8").write(
    "Date\t Customer \tAmount\n2026-03-11\tAcme Corp\t2400\n2026-03-25\tGlobex\t1850.5\nTotal\t\t4250.5\n"
)

# 6) 함정 파일들: 건너뛰어야 정상
open(os.path.join(out, "06_옛날형식.xls"), "wb").write(b"\xd0\xcf\x11\xe0 old xls placeholder")
open(os.path.join(out, "07_메모.txt"), "w", encoding="utf-8").write("합칠 파일이 아님")

expected = {
    "합친결과 행 수": len(r1) + len(r2) + len(r3) + 3 + 2 + 2,
    "제외된행 행 수": 2 + 1 + 1 + 1,
    "서울 1월 금액 합계": sum(x[3] * x[4] for x in r1),
}
print("samples ->", out)
for k, v in expected.items():
    print(f"  {k}: {v:,}")
