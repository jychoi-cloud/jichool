# /// script
# requires-python = ">=3.10"
# dependencies = ["pypdfium2>=4.30", "openpyxl>=3.1"]
# ///
"""실행: uv run test_vatrefund.py  (네트워크 없음) — vatrefund.py 검사: 제목 월 바꾸기, 첨부 엑셀 총계(L - J)."""
import tempfile
from pathlib import Path

import openpyxl

import vatrefund as vr
from expense import ExpenseError


def check_retitle():
    title = "자금이체_국민 운영비 계좌-> 신한 D_테스트 사업비계좌_부가세 환급(26년 10월)"
    assert vr.retitle(title, "2026-11").endswith("부가세 환급(26년 11월)")
    assert vr.retitle(title, "2027-01").endswith("부가세 환급(27년 1월)")
    try:
        vr.retitle("자금이체_원천세 이체", "2026-11")
    except ExpenseError:
        pass
    else:
        raise AssertionError("부가세 환급 문구가 없는 제목을 받아들였습니다.")


def check_sheet_total():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "부가가치세 환급 내역"
    ws["A7"] = "No."
    rows = [(1, 0, 990), (2, 0, 7245), (3, 100, 3864), (4, None, None)]
    for index, (no, j, l) in enumerate(rows, 8):
        ws[f"A{index}"], ws[f"J{index}"], ws[f"L{index}"] = no, j, l
    ws["A12"] = "합계"
    ws["L12"] = "=SUM(L8:L11)"
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "vat.xlsx"
        wb.save(path)
        assert vr.sheet_total(path) == (990 + 7245 + 3864 - 100, 4)


if __name__ == "__main__":
    check_retitle()
    check_sheet_total()
    print("test_vatrefund OK")
