"""매월 수기 입력용 엑셀 템플릿 생성 (자동 집계되지 않는 항목만 남김).

사용법: py -3 scripts/generate_input_template.py 2026-06 [출력경로]
정산일(주차) 컬럼은 --month 기준으로 자동 계산해 미리 채워준다.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook
from openpyxl.styles import Font

from src.weekly_buckets import week_buckets

TITLE_FONT = Font(bold=True, size=12)
NOTE_FONT = Font(italic=True, size=9, color="808080")
HEADER_FONT = Font(bold=True)


def write_block(ws, row, title, headers, data_rows):
    ws.cell(row=row, column=1, value=title).font = TITLE_FONT
    row += 1
    for c, h in enumerate(headers, start=1):
        ws.cell(row=row, column=c, value=h).font = HEADER_FONT
    header_row = row
    row += 1
    for data_row in data_rows:
        for c, v in enumerate(data_row, start=1):
            ws.cell(row=row, column=c, value=v)
        row += 1
    for c in range(1, len(headers) + 1):
        ws.column_dimensions[ws.cell(row=header_row, column=c).column_letter].width = 16
    return row + 1


def build(year: int, month: int, output_path: Path):
    buckets = week_buckets(year, month)
    settle_dates = [end.isoformat() for _, end in buckets]

    wb = Workbook()
    ws = wb.active
    ws.title = "수기입력"

    ws.cell(row=1, column=1,
            value="※ 자동 집계되는 항목(수수료·예상정산금액 등)은 여기 없음 — 원본 파일에서 자동 계산됩니다. "
                  "Box·매입금액·매출금액 등 여기 있는 항목은 직접 입력하세요.").font = NOTE_FONT
    row = 3

    for title in ["배민", "캐시노트", "마켓보로(식봄)"]:
        row = write_block(ws, row, f"{title} - 매입금액/물류비",
                           ["정산일", "Box", "매입금액", "매출금액", "대한통운예상물류비"],
                           [[d, None, None, None, None] for d in settle_dates])

    row = write_block(ws, row, "미트박스 - 매입금액",
                       ["정산일", "Box", "매입금액", "매출금액"],
                       [[d, None, None, None] for d in settle_dates])

    row = write_block(ws, row, "미트박스 MIT/클레임 처리비용",
                       ["품목", "건수", "금액(VAT포함)", "사유", "처리방안"],
                       [[None] * 5 for _ in range(5)])

    row = write_block(ws, row, "미트박스 손실처리 품목",
                       ["품목", "Box", "중량(kg)", "금액", "사유", "처리방안"],
                       [[None] * 6 for _ in range(5)])

    row = write_block(ws, row, "대한통운 정산내역",
                       ["거래처", "건수", "금액(VAT포함)"],
                       [[v, None, None] for v in
                        ["우아한형제들", "캐시노트", "마켓보로", "소매", "오출고"]])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"생성됨: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("사용법: generate_input_template.py YYYY-MM [출력경로]")
        sys.exit(1)
    year, month = (int(x) for x in sys.argv[1].split("-"))
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(f"data/input/{sys.argv[1]}_manual.xlsx")
    build(year, month, out)
