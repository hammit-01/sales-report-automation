"""최종 월간 실적 보고서(xlsx) 작성. 샘플(`플랫폼 월간 실적 보고`) 레이아웃을 따른다."""
from openpyxl import Workbook
from openpyxl.styles import Font

TITLE_FONT = Font(bold=True, size=12)
HEADER_FONT = Font(bold=True)
TOTAL_FONT = Font(bold=True)


def _write_title(ws, row, title, period=None):
    ws.cell(row=row, column=1, value=title).font = TITLE_FONT
    row += 1
    if period:
        ws.cell(row=row, column=1, value=period)
        row += 1
    return row


def write_weekly_block(ws, row, title, period, headers, rows, sum_cols, profit_col_idx, sales_col_idx):
    """headers: 표시할 컬럼명 리스트(정산일 포함). rows: dict 리스트(헤더와 같은 키).
    sum_cols: 합계낼 컬럼명 집합. profit_col_idx/sales_col_idx: 1-based, 이익률 계산용."""
    row = _write_title(ws, row, title, period)
    for c, h in enumerate(headers, start=1):
        ws.cell(row=row, column=c, value=h).font = HEADER_FONT
    row += 1

    totals = {h: 0.0 for h in headers if h in sum_cols}
    for data in rows:
        for c, h in enumerate(headers, start=1):
            ws.cell(row=row, column=c, value=data.get(h))
            if h in sum_cols:
                totals[h] += data.get(h) or 0.0
        row += 1

    ws.cell(row=row, column=1, value="합 계").font = TOTAL_FONT
    for c, h in enumerate(headers, start=1):
        if h in totals:
            ws.cell(row=row, column=c, value=totals[h]).font = TOTAL_FONT
    profit = totals.get(headers[profit_col_idx - 1], 0.0)
    sales = totals.get(headers[sales_col_idx - 1], 0.0)
    ratio = (profit / sales) if sales else 0.0
    ws.cell(row=row, column=len(headers) + 1, value=ratio).font = TOTAL_FONT
    return row + 2


def write_list_block(ws, row, title, headers, rows, sum_cols):
    row = _write_title(ws, row, title)
    for c, h in enumerate(headers, start=1):
        ws.cell(row=row, column=c, value=h).font = HEADER_FONT
    row += 1
    totals = {h: 0.0 for h in headers if h in sum_cols}
    for data_row in rows:
        for c, v in enumerate(data_row, start=1):
            ws.cell(row=row, column=c, value=v)
        for h in sum_cols:
            idx = headers.index(h)
            v = data_row[idx] if idx < len(data_row) else None
            if isinstance(v, (int, float)):
                totals[h] += v
        row += 1
    ws.cell(row=row, column=1, value="합 계").font = TOTAL_FONT
    for h, v in totals.items():
        c = headers.index(h) + 1
        ws.cell(row=row, column=c, value=v).font = TOTAL_FONT
    return row + 2


def build_workbook(year: int, month: int, platform_blocks: list[dict], list_blocks: list[dict]) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = f"{year % 100}.{month}월"
    period = f"기간 : {year}년 {month:02d}월 01일 ~ {year}년 {month:02d}월 말일"

    row = 1
    for block in platform_blocks:
        row = write_weekly_block(
            ws, row, block["title"], period, block["headers"], block["rows"],
            block["sum_cols"], block["profit_col_idx"], block["sales_col_idx"],
        )
    for block in list_blocks:
        row = write_list_block(ws, row, block["title"], block["headers"], block["rows"], block["sum_cols"])

    for c in range(1, 14):
        ws.column_dimensions[ws.cell(row=1, column=c).column_letter].width = 16
    return wb
