"""수기입력 엑셀(scripts/generate_input_template.py 산출물) 읽기.

블록 제목으로 위치를 찾기 때문에 행 번호가 밀려도(빈 행 추가/삭제) 안전하다.
"""
from openpyxl import load_workbook

from .util import to_date, to_float

WEEKLY_BLOCKS = {
    "baemin": "배민 - 매입금액/물류비",
    "cashnote": "캐시노트 - 매입금액/물류비",
    "sikbom": "마켓보로(식봄) - 매입금액/물류비",
}
MEATBOX_BLOCK = "미트박스 - 매입금액"
LIST_BLOCKS = {
    "mit_claim": "미트박스 MIT/클레임 처리비용",
    "loss": "미트박스 손실처리 품목",
    "daehan": "대한통운 정산내역",
}


def _find_title_row(ws, title: str) -> int:
    for r in range(1, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == title:
            return r
    raise ValueError(f"블록을 찾을 수 없음: {title}")


def _read_rows(ws, title: str, ncols: int) -> list[list]:
    title_row = _find_title_row(ws, title)
    r = title_row + 2  # 제목행 다음 = 헤더행, 그 다음부터 데이터
    rows = []
    while r <= ws.max_row:
        vals = [ws.cell(row=r, column=c).value for c in range(1, ncols + 1)]
        if all(v is None for v in vals):
            break
        rows.append(vals)
        r += 1
    return rows


def load_manual(path: str) -> dict:
    wb = load_workbook(path, data_only=True)
    ws = wb["수기입력"]
    result = {}

    for key, title in WEEKLY_BLOCKS.items():
        by_date = {}
        for date_str, box, maeip, maechul, mulyu in _read_rows(ws, title, 5):
            d = to_date(date_str)
            if d:
                by_date[d] = {"Box": to_float(box), "매입금액": to_float(maeip),
                              "매출금액": to_float(maechul), "물류비": to_float(mulyu)}
        result[key] = by_date

    meatbox = {}
    for date_str, box, maeip, maechul in _read_rows(ws, MEATBOX_BLOCK, 4):
        d = to_date(date_str)
        if d:
            meatbox[d] = {"Box": to_float(box), "매입금액": to_float(maeip), "매출금액": to_float(maechul)}
    result["meatbox"] = meatbox

    result["mit_claim"] = _read_rows(ws, LIST_BLOCKS["mit_claim"], 5)
    result["loss"] = _read_rows(ws, LIST_BLOCKS["loss"], 6)
    result["daehan"] = _read_rows(ws, LIST_BLOCKS["daehan"], 3)
    return result
