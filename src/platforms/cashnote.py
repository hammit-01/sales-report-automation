"""캐시노트.xlsx ('정산 상세' 시트) 파서.

버킷 기준일: '정산기준일 (배송완료, 주문취소)' 컬럼.
※ Box·수수료 계산이 원본 보고서와 완전히 일치하지 않음(1~13% 오차, 확인 중 — REQUIREMENTS.md 참고).
"""
from ..util import load_workbook_maybe_encrypted, to_date, to_float
from ..weekly_buckets import bucket_for, week_buckets

SHEET = "정산 상세"
COL_정산기준일 = 7
COL_수량 = 12
COL_상품별총주문금액 = 13
COL_상품수수료 = 15
COL_수수료부가세 = 16


def parse(path: str, year: int, month: int) -> list[dict]:
    wb = load_workbook_maybe_encrypted(path)
    ws = wb[SHEET]
    buckets = week_buckets(year, month)
    agg = {end: {"box": 0.0, "매출금액": 0.0, "수수료": 0.0} for _, end in buckets}

    for row in ws.iter_rows(min_row=2, values_only=True):
        d = to_date(row[COL_정산기준일 - 1])
        if d is None:
            continue
        b = bucket_for(d, buckets)
        if b is None:
            continue
        a = agg[b]
        a["box"] += to_float(row[COL_수량 - 1])
        a["매출금액"] += to_float(row[COL_상품별총주문금액 - 1])
        a["수수료"] += to_float(row[COL_상품수수료 - 1])
        a["수수료"] += to_float(row[COL_수수료부가세 - 1])

    rows = []
    for _, end in buckets:
        a = agg[end]
        예상정산 = a["매출금액"] - a["수수료"]
        rows.append({
            "정산일": end,
            "Box": a["box"],
            "매출금액": a["매출금액"],
            "부가세신고금액": a["매출금액"],
            "수수료": a["수수료"],
            "예상정산금액": 예상정산,
            "실제정산금액": 예상정산,
        })
    return rows
