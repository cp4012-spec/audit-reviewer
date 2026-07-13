"""samples/standard_E-001.csv 를 동일 내용의 xlsx(시트명 STD)로 변환한다.

용도: 실제 감사팀이 쓰는 .xlsx 표준시트 형태를 시연/테스트하기 위함.
실행: py -3 samples/make_sample.py
"""
import csv
import os

from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(HERE, "standard_E-001.csv")
XLSX_PATH = os.path.join(HERE, "standard_E-001.xlsx")


def main():
    with open(CSV_PATH, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh))
    wb = Workbook()
    ws = wb.active
    ws.title = "STD"
    for r in rows:
        # 숫자 컬럼(amount, index 6)은 수치로 저장
        out = []
        for i, cell in enumerate(r):
            if i == 6 and cell.strip().lstrip("-").isdigit():
                out.append(int(cell))
            else:
                out.append(cell)
        ws.append(out)
    wb.save(XLSX_PATH)
    print("생성:", XLSX_PATH)


if __name__ == "__main__":
    main()
