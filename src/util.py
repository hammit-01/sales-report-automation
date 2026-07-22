"""공통 유틸: 원본 파일 숫자 컬럼이 문자열/숫자가 섞여 나오는 경우가 많아 안전 변환."""
import io
from datetime import date, datetime

import msoffcrypto
import openpyxl


def to_float(v) -> float:
    if v is None or v == "" or v == "-":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def to_date(v) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str) and v.strip():
        return datetime.strptime(v.strip()[:10], "%Y-%m-%d").date()
    return None


def load_workbook_maybe_encrypted(path, password: str | None = None):
    if password:
        with open(path, "rb") as f:
            office = msoffcrypto.OfficeFile(f)
            office.load_key(password=password)
            buf = io.BytesIO()
            office.decrypt(buf)
        return openpyxl.load_workbook(buf, data_only=True)
    return openpyxl.load_workbook(path, data_only=True)
