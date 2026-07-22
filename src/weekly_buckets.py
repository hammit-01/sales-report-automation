"""월간 정산 주차 버킷 계산.

규칙(사용자 확인): 매월 1일부터 해당 주 금요일 단위로 묶는다. 그 달의 마지막
금요일은 버킷 경계로 쓰지 않고, 마지막 버킷은 월말까지 확장한다.
예) 2026-06: 금요일 6/5,6/12,6/19,6/26 -> 버킷 종료일 6/5,6/12,6/19,6/30
"""
import calendar
from datetime import date, timedelta


def month_bounds(year: int, month: int) -> tuple[date, date]:
    last_day = calendar.monthrange(year, month)[1]
    return date(year, month, 1), date(year, month, last_day)


def fridays_in_month(year: int, month: int) -> list[date]:
    start, end = month_bounds(year, month)
    d = start
    fridays = []
    while d <= end:
        if d.weekday() == 4:  # Monday=0 ... Friday=4
            fridays.append(d)
        d += timedelta(days=1)
    return fridays


def week_buckets(year: int, month: int) -> list[tuple[date, date]]:
    """[(구간시작, 구간종료), ...] 반환. 마지막 구간은 월말까지 확장."""
    start, end = month_bounds(year, month)
    fridays = fridays_in_month(year, month)
    ends = fridays[:-1] + [end] if fridays else [end]
    buckets = []
    cursor = start
    for e in ends:
        buckets.append((cursor, e))
        cursor = e + timedelta(days=1)
    return buckets


def bucket_for(d: date, buckets: list[tuple[date, date]]) -> date | None:
    """날짜 d가 속한 버킷의 종료일(=보고서의 '정산일') 반환. 범위 밖이면 None."""
    for start, end in buckets:
        if start <= d <= end:
            return end
    return None


if __name__ == "__main__":
    b = week_buckets(2026, 6)
    assert [e for _, e in b] == [date(2026, 6, 5), date(2026, 6, 12), date(2026, 6, 19), date(2026, 6, 30)]
    assert bucket_for(date(2026, 6, 27), b) == date(2026, 6, 30)
    assert bucket_for(date(2026, 5, 31), b) is None
    print("ok", b)
