"""미트박스 '입고료,보관료.xlsx' (창고 보관료조회 상세) 파서.

헤더가 3행에 있고(1~2행은 제목/건수, 4행은 입고/출고/재고 병합헤더의 하위라벨),
실제 데이터는 5행부터 시작.
버킷 기준일: '일자' 컬럼(사용자 확인, 미트박스 출고일과 별개 파일).
보관료 = 보관료 컬럼 그대로. 입고료 = 입고료+출고료 컬럼 합(사용자 확인).
"""
from openpyxl import load_workbook

from ..util import to_date, to_float
from ..weekly_buckets import bucket_for, week_buckets

COL_일자 = 2
COL_보관료 = 20
COL_입고료 = 22
COL_출고료 = 23


def parse(path: str, year: int, month: int) -> list[dict]:
    wb = load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    buckets = week_buckets(year, month)
    agg = {end: {"보관료": 0.0, "입고료": 0.0} for _, end in buckets}

    for row in ws.iter_rows(min_row=5, values_only=True):
        d = to_date(row[COL_일자 - 1])
        if d is None:
            continue
        b = bucket_for(d, buckets)
        if b is None:
            continue
        a = agg[b]
        a["보관료"] += to_float(row[COL_보관료 - 1])
        a["입고료"] += to_float(row[COL_입고료 - 1]) + to_float(row[COL_출고료 - 1])

    return [{"정산일": end, "보관료": agg[end]["보관료"], "입고료": agg[end]["입고료"]} for _, end in buckets]
