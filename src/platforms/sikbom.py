"""식봄(마켓보로).xlsx 파서.

정산기준일 컬럼이 없어 '배송완료일시' 기준으로 주차를 나눈다(사용자 확인:
결제일시 대비 실제 정산이 대략 1주일 밀려서 처리됨 -> 배송완료일시가 더 근접).
Box는 원본에 수량 컬럼이 없어 주문 행 수로 집계(1행=1건).
실제정산금액은 원본 '정산금액' 컬럼을 그대로 합산(예상정산금액과 다를 수 있음).
"""
from ..util import load_workbook_maybe_encrypted, to_date, to_float
from ..weekly_buckets import bucket_for, week_buckets

SHEET = "Sheet1"
COL_배송완료일시 = 3
COL_주문금액 = 11
COL_수수료 = 14
COL_정산금액 = 15


def parse(path: str, year: int, month: int) -> list[dict]:
    wb = load_workbook_maybe_encrypted(path)
    ws = wb[SHEET]
    buckets = week_buckets(year, month)
    agg = {end: {"box": 0.0, "매출금액": 0.0, "수수료": 0.0, "실제정산금액": 0.0} for _, end in buckets}

    for row in ws.iter_rows(min_row=2, values_only=True):
        d = to_date(row[COL_배송완료일시 - 1])
        if d is None:
            continue
        b = bucket_for(d, buckets)
        if b is None:
            continue
        a = agg[b]
        a["box"] += 1
        a["매출금액"] += to_float(row[COL_주문금액 - 1])
        a["수수료"] += to_float(row[COL_수수료 - 1])
        a["실제정산금액"] += to_float(row[COL_정산금액 - 1])

    rows = []
    for _, end in buckets:
        a = agg[end]
        rows.append({
            "정산일": end,
            "Box": a["box"],
            "매출금액": a["매출금액"],
            "부가세신고금액": a["매출금액"],
            "수수료": a["수수료"],
            "예상정산금액": a["매출금액"] - a["수수료"],
            "실제정산금액": a["실제정산금액"],
        })
    return rows
