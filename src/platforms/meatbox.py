"""미트박스.xls 파서 (실제로는 HTML 표 형식이라 pandas.read_html 사용).

버킷 기준일: '출고일' 컬럼(사용자 확인, 다른 플랫폼과 기준 다름).
입고료·보관료는 이 파일에 없어 별도 파일(meatbox_storage.py)에서 가져옴. 매입금액은 계속 수기 입력.
신용카드수수료/간편결제수수료/배송비및대행비용은 원본의 세부 수수료 컬럼을 합산한 근사치.
"""
from datetime import datetime

import pandas as pd

from ..util import to_float
from ..weekly_buckets import bucket_for, week_buckets


def _flatten(col):
    a, b = col
    return a if a == b else f"{a}|{b}"


def parse(path: str, year: int, month: int) -> list[dict]:
    df = pd.read_html(path, encoding="utf-8")[0]
    df.columns = [_flatten(c) for c in df.columns]

    buckets = week_buckets(year, month)
    agg = {end: {"box": 0.0, "매출금액": 0.0, "현금결제": 0.0, "카드결제": 0.0,
                 "신용카드수수료": 0.0, "간편결제수수료": 0.0, "배송비및대행비용": 0.0}
           for _, end in buckets}

    for _, row in df.iterrows():
        raw_d = str(row.get("출고일", "")).strip()
        try:
            d = datetime.strptime(raw_d[:10], "%Y-%m-%d").date()
        except ValueError:
            continue
        b = bucket_for(d, buckets)
        if b is None:
            continue
        a = agg[b]
        a["box"] += to_float(row.get("수량"))
        a["매출금액"] += to_float(row.get("결제금액 (계근금액)"))
        a["현금결제"] += to_float(row.get("결제수단 상세|현금입금"))
        a["현금결제"] += to_float(row.get("결제수단 상세|쿠폰사용"))
        a["현금결제"] += to_float(row.get("결제수단 상세|포인트사용"))
        a["카드결제"] += to_float(row.get("결제수단 상세|카드결제"))
        a["신용카드수수료"] += abs(to_float(row.get("중개상품 수수료(중개수수료)|카드결제수수료")))
        a["신용카드수수료"] += abs(to_float(row.get("매입상품 플랫폼 이용료|카드결제수수료")))
        a["간편결제수수료"] += abs(to_float(row.get("중개상품 수수료(중개수수료)|판매수수료")))
        a["간편결제수수료"] += abs(to_float(row.get("중개상품 수수료(중개수수료)|결제수수료")))
        a["배송비및대행비용"] += abs(to_float(row.get("배송비")))
        a["배송비및대행비용"] += abs(to_float(row.get("중개상품 수수료(중개수수료)|업무대행수수료")))
        a["배송비및대행비용"] += abs(to_float(row.get("매입상품 플랫폼 이용료|업무대행수수료")))

    rows = []
    for _, end in buckets:
        a = agg[end]
        rows.append({
            "정산일": end,
            "BOX": a["box"],
            "매출금액": a["매출금액"],
            "현금결제": a["현금결제"],
            "카드결제": a["카드결제"],
            "신용카드수수료": a["신용카드수수료"],
            "간편결제수수료": a["간편결제수수료"],
            "배송비및대행비용": a["배송비및대행비용"],
        })
    return rows
