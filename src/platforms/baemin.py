"""배민상회.xls (암호화된 xlsx) 파서.

컬럼(A~Y): 거래일자,확정일자,지급예정일,몰타입,정산주기,판매사번호,판매사명,매출규모,
주문번호,아이템주문번호,전시상품번호,전시상품명,전시옵션번호,전시옵션명,판매가,
주문수량,주문금액,배송비,셀러부담쿠폰,결제정산수수료,기준수수료,우대수수료,중개이용료,부가세,정산예정금액

버킷 기준일: 확정일자(컬럼 2). 매입금액·물류비는 원본에 없어 수기 입력으로 남겨둠(이익 계산은 build_report에서).
"""
from ..util import load_workbook_maybe_encrypted, to_date, to_float
from ..weekly_buckets import bucket_for, week_buckets

COL_확정일자 = 2
COL_주문수량 = 16
COL_주문금액 = 17
COL_셀러부담쿠폰 = 19
COL_결제정산수수료 = 20
COL_중개이용료 = 23
COL_부가세 = 24


def parse(path: str, password: str, year: int, month: int) -> list[dict]:
    wb = load_workbook_maybe_encrypted(path, password)
    ws = wb[wb.sheetnames[0]]
    buckets = week_buckets(year, month)
    agg = {end: {"box": 0.0, "매출금액": 0.0, "수수료": 0.0, "쿠폰": 0.0} for _, end in buckets}

    for row in ws.iter_rows(min_row=2, values_only=True):
        d = to_date(row[COL_확정일자 - 1])
        if d is None:
            continue
        b = bucket_for(d, buckets)
        if b is None:
            continue
        a = agg[b]
        a["box"] += to_float(row[COL_주문수량 - 1])
        a["매출금액"] += to_float(row[COL_주문금액 - 1])
        a["수수료"] += to_float(row[COL_결제정산수수료 - 1])
        a["수수료"] += to_float(row[COL_중개이용료 - 1])
        a["수수료"] += to_float(row[COL_부가세 - 1])
        a["쿠폰"] += to_float(row[COL_셀러부담쿠폰 - 1])

    rows = []
    for _, end in buckets:
        a = agg[end]
        예상정산 = a["매출금액"] - a["수수료"]
        rows.append({
            "정산일": end,
            "Box": a["box"],
            "매출금액": a["매출금액"],
            "부가세신고금액": a["매출금액"],
            "수수료": abs(a["수수료"]),
            "예상정산금액": 예상정산,
            "실제정산금액": 예상정산,
            "자사부담쿠폰금": abs(a["쿠폰"]),
        })
    return rows
