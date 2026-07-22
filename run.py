"""매출 보고서 자동화 실행 진입점.

사용법: py -3 run.py 2026-06
매월 각 플랫폼 관리자 페이지에서 정산 파일을 새로 받아 Downloads 폴더의 동일한
파일명으로 덮어쓴 뒤 실행한다고 가정한다(경로는 --baemin 등으로 덮어쓰기 가능).
"""
import argparse
from pathlib import Path

from src import manual_input, report_writer
from src.platforms import baemin, cashnote, meatbox, meatbox_storage, sikbom

DOWNLOADS = Path.home() / "Downloads"


def load_env(path=".env") -> dict:
    p = Path(path)
    if not p.exists():
        return {}
    out = {}
    for line in p.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        out[k.strip()] = v.strip()
    return out


def build_baemin_block(rows, manual):
    headers = ["정산일", "Box", "매입금액", "매출금액", "부가세신고금액", "수수료",
               "예상정산금액", "실제정산금액", "대한통운예상물류비", "자사부담쿠폰금", "이익(매출금액-비용)"]
    out_rows = []
    for r in rows:
        m = manual.get(r["정산일"], {"Box": 0.0, "매입금액": 0.0, "매출금액": 0.0, "물류비": 0.0})
        profit = r["실제정산금액"] - m["매입금액"] - m["물류비"] - r["자사부담쿠폰금"]
        out_rows.append({
            "정산일": r["정산일"], "Box": m["Box"], "매입금액": m["매입금액"], "매출금액": m["매출금액"],
            "부가세신고금액": r["부가세신고금액"], "수수료": r["수수료"], "예상정산금액": r["예상정산금액"],
            "실제정산금액": r["실제정산금액"], "대한통운예상물류비": m["물류비"], "자사부담쿠폰금": r["자사부담쿠폰금"],
            "이익(매출금액-비용)": profit,
        })
    return {"title": "우아한형제들 월간 실적", "headers": headers, "rows": out_rows,
            "sum_cols": set(headers) - {"정산일"}, "profit_col_idx": 11, "sales_col_idx": 4}


def build_simple_block(title, rows, manual):
    """캐시노트/마켓보로 공통 (쿠폰 항목 없음)."""
    headers = ["정산일", "Box", "매입금액", "매출금액", "부가세신고금액", "수수료",
               "예상정산금액", "실제정산금액", "대한통운예상물류비", "이익(매출금액-비용)"]
    out_rows = []
    for r in rows:
        m = manual.get(r["정산일"], {"Box": 0.0, "매입금액": 0.0, "매출금액": 0.0, "물류비": 0.0})
        profit = r["실제정산금액"] - m["매입금액"] - m["물류비"]
        out_rows.append({
            "정산일": r["정산일"], "Box": m["Box"], "매입금액": m["매입금액"], "매출금액": m["매출금액"],
            "부가세신고금액": r["부가세신고금액"], "수수료": r["수수료"], "예상정산금액": r["예상정산금액"],
            "실제정산금액": r["실제정산금액"], "대한통운예상물류비": m["물류비"], "이익(매출금액-비용)": profit,
        })
    return {"title": title, "headers": headers, "rows": out_rows,
            "sum_cols": set(headers) - {"정산일"}, "profit_col_idx": 10, "sales_col_idx": 4}


def build_meatbox_block(rows, storage, manual):
    headers = ["정산일", "BOX", "매입금액", "매출금액", "현금결제", "카드결제", "입고료(KG당 10원)",
               "보관료", "신용카드 결제시 수수료", "간편결제시 수수료", "배송비 및 대행비용", "이익(매출금액-비용)"]
    out_rows = []
    for r in rows:
        m = manual.get(r["정산일"], {"Box": 0.0, "매입금액": 0.0, "매출금액": 0.0})
        s = storage.get(r["정산일"], {"입고료": 0.0, "보관료": 0.0})
        profit = (m["매출금액"] - m["매입금액"] - s["입고료"] - s["보관료"]
                  - r["신용카드수수료"] - r["간편결제수수료"] - r["배송비및대행비용"])
        out_rows.append({
            "정산일": r["정산일"], "BOX": m["Box"], "매입금액": m["매입금액"], "매출금액": m["매출금액"],
            "현금결제": r["현금결제"], "카드결제": r["카드결제"], "입고료(KG당 10원)": s["입고료"],
            "보관료": s["보관료"], "신용카드 결제시 수수료": r["신용카드수수료"],
            "간편결제시 수수료": r["간편결제수수료"], "배송비 및 대행비용": r["배송비및대행비용"],
            "이익(매출금액-비용)": profit,
        })
    return {"title": "미트박스 월간 실적", "headers": headers, "rows": out_rows,
            "sum_cols": set(headers) - {"정산일"}, "profit_col_idx": 12, "sales_col_idx": 4}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("month", help="YYYY-MM")
    ap.add_argument("--baemin", default=str(DOWNLOADS / "배민상회.xls"))
    ap.add_argument("--cashnote", default=str(DOWNLOADS / "캐시노트.xlsx"))
    ap.add_argument("--sikbom", default=str(DOWNLOADS / "식봄.xlsx"))
    ap.add_argument("--meatbox", default=str(DOWNLOADS / "미트박스.xls"))
    ap.add_argument("--meatbox-storage", default=str(DOWNLOADS / "입고료,보관료.xlsx"))
    ap.add_argument("--manual", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    year, month = (int(x) for x in args.month.split("-"))
    manual_path = args.manual or f"data/input/{args.month}_manual.xlsx"
    out_path = args.out or f"output/{args.month}_매출보고서.xlsx"

    env = load_env()
    password = env.get("BAEMIN_PASSWORD")

    manual = manual_input.load_manual(manual_path)

    baemin_rows = baemin.parse(args.baemin, password, year, month)
    cashnote_rows = cashnote.parse(args.cashnote, year, month)
    sikbom_rows = sikbom.parse(args.sikbom, year, month)
    meatbox_rows = meatbox.parse(args.meatbox, year, month)
    meatbox_storage_rows = meatbox_storage.parse(args.meatbox_storage, year, month)
    meatbox_storage_by_date = {r["정산일"]: r for r in meatbox_storage_rows}

    platform_blocks = [
        build_baemin_block(baemin_rows, manual["baemin"]),
        build_simple_block("한국신용데이터(캐시노트) 월간 실적", cashnote_rows, manual["cashnote"]),
        build_simple_block("마켓보로(식봄) 월간 실적", sikbom_rows, manual["sikbom"]),
        build_meatbox_block(meatbox_rows, meatbox_storage_by_date, manual["meatbox"]),
    ]
    list_blocks = [
        {"title": "미트박스 MIT/클레임 처리비용", "headers": ["품목", "건수", "금액(VAT포함)", "사유", "처리방안"],
         "rows": manual["mit_claim"], "sum_cols": {"건수", "금액(VAT포함)"}},
        {"title": "미트박스 손실처리 품목", "headers": ["품목", "Box", "중량(kg)", "금액", "사유", "처리방안"],
         "rows": manual["loss"], "sum_cols": {"Box", "중량(kg)", "금액"}},
        {"title": "대한통운 정산내역", "headers": ["거래처", "건수", "금액(VAT포함)"],
         "rows": manual["daehan"], "sum_cols": {"건수", "금액(VAT포함)"}},
    ]

    wb = report_writer.build_workbook(year, month, platform_blocks, list_blocks)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"생성됨: {out_path}")


if __name__ == "__main__":
    main()
