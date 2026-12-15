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


def check_build_sheet():
    import datetime as dt
    master = openpyxl.Workbook()
    ws = master.active
    ws.title = "사용내역(통장내역기준)"
    ws.append(["안내"])
    ws.append(["<입금합계>"])
    ws.append(["작성자", "No.", "거래일시", "[기준]\n통장 실제 입출금 거래일", "해당주차", "지출구분", "비목", "세목",
               "세세목\n(있을 시에만)", "cashflow항목", "통장잔액", "통장에 찍힌\n입/출금액", "입금액\n(사업비)",
               "(결제액 반환시)\n매입부가세 반환(공급가액정산인 경우)", "사업비 사용액 \n(공급가액)",
               "매입부가세\n(공급가액정산인 경우)", "지급처", "상세 적요", "카드끝 4자리", "지출결의\n일자", "지출결의서 NO"])
    ws.append(["가", 1.0, None, dt.datetime(2026, 10, 30), "", "법인카드", "a", "b", "c", "", 100, 1100, None, None, 1000, 100, "이전달", "x"])
    ws.append(["가", 2.0, None, dt.datetime(2026, 11, 2), "", "법인카드", "a", "b", "c", "", 5000000, 3116100, None, None, 3116100, 0, "항공", "y", None, None, "MYSC-1"])
    ws.append(["가", 3.0, None, dt.datetime(2026, 11, 12), "", "법인카드", "a", "b", "c", "", 4000000, 10890, None, 0, 9900, 990, "다날", "z"])
    ws.append(["가", 4.0, None, dt.datetime(2026, 11, 19), "", None, None, None, None, "", 4000990, 990, 990, 0, None, None, None,
               "자금이체_국민 운영비 계좌-> 신한 사업비계좌_부가세 환급(26년 10월)"])
    template = openpyxl.Workbook()
    tw = template.active
    tw["A1"], tw["A2"], tw["A3"] = "부가가치세 환급 내역", "1. 사업명: 테스트", "2. 기간 : 2026년 10월"
    tw.merge_cells("A1:O1")
    tw["A7"], tw["O6"] = "No.", "지출결의서번호"
    tw["A8"], tw["O8"], tw["A9"], tw["A10"] = 1, "MYSC-0", "합계", "총계"
    with tempfile.TemporaryDirectory() as folder:
        folder = Path(folder)
        master.save(folder / "m.xlsx")
        template.save(folder / "t.xlsx")
        result = vr.build_sheet(folder / "m.xlsx", folder / "t.xlsx", "2026-11", folder / "o.xlsx")
        assert result["rows"] == 3 and result["total"] == 990
        out = openpyxl.load_workbook(folder / "o.xlsx").active
        assert out.max_column == 14 and out["A3"].value == "2. 기간 : 2026년 11월"
        assert out["A8"].value == 2 and out["H8"].value == 3116100 and out["H8"].number_format == "#,##0"
        assert out["M9"].value == "다날" and out["M10"].value == "(주)엠와이소셜컴퍼니"
        assert out["A11"].value == "합계" and out["L12"].value == "=L11-J11" and out["L12"].number_format == "#,##0"
        assert "A1:N1" in {str(m) for m in out.merged_cells.ranges}
        try:
            vr.build_sheet(folder / "m.xlsx", folder / "t.xlsx", "2026-11", folder / "o.xlsx")
        except ExpenseError:
            pass
        else:
            raise AssertionError("기존 파일을 덮어썼습니다.")


def check_split_header_sheet():
    """머리글이 2·3행에 나뉘고 거래일이 글자인 시트, 합계·총계 칸 합침 유지, 부가세 환입 지급처 덮어쓰기."""
    master = openpyxl.Workbook()
    ws = master.active
    ws.title = "사용내역(통장내역기준)"
    ws.append(["안내"])
    ws.append(["작성자", "No.", "거래일시", "[기준] 통장 실제 입출금 거래일", "해당주차", "지출구분", "비목", "세목", "세세목",
               "국가", "세부구분", "cashflow항목", "통장잔액", "통장에 찍힌 입/출금액", "<입금합계>", None, "<출금합계>"])
    ws.append([None] * 14 + ["입금액 (사업비)", "(결제액 반환시) 매입부가세 반환", "사업비 사용액", "매입부가세 (공급가액정산인 경우)",
                             "지급처", "상세 적요", "지출결의 일자", "지출결의서 NO"])
    ws.append([None] * 11 + ["매출액(입금)", 100, 100, 100])
    ws.append(["가", 7.0, "x", "2026.11.12\n 15:52:02", "", "계좌이체", "a", "b", "c", "", "", "", 9, 1839044, None, None, 1827091, 11953, "문카데미", "예약 대행"])
    ws.append(["가", 8.0, "x", "2026.11.19\n 16:34:01", "", "계좌이체", None, None, None, "", "", "", 9, 14815, 14815, 0, None, None, "IBS부가세환급",
               "자금이체_국민운영비계좌-> 사업비계좌_부가세 환급(26년 10월)"])
    ws.append(["가", 9.0, "x", "2026.12.01\n 10:00:00", "", "계좌이체", "a", "b", "c", "", "", "", 9, 5, None, None, 5, 0, "다음달", "z"])
    template = openpyxl.Workbook()
    tw = template.active
    tw["A2"], tw["A3"], tw["A6"] = "1. 사업명: 테스트", "2. 기간 : 2026년 10월", "No."
    tw["A7"], tw["A8"], tw["A9"], tw["M9"] = 1, "합계", "총계", "*"
    tw.merge_cells("A8:F8")
    tw.merge_cells("A9:F9")
    tw.merge_cells("M9:N9")
    with tempfile.TemporaryDirectory() as folder:
        folder = Path(folder)
        master.save(folder / "m.xlsx")
        template.save(folder / "t.xlsx")
        result = vr.build_sheet(folder / "m.xlsx", folder / "t.xlsx", "2026-11", folder / "o.xlsx")
        assert result["rows"] == 2 and result["total"] == 11953 and result["vatRows"][0]["날짜"] == "11/12"
        out = openpyxl.load_workbook(folder / "o.xlsx").active
        assert out["A7"].value == 7 and out["L7"].value == 11953 and out["M8"].value == "(주)엠와이소셜컴퍼니"
        assert out["A9"].value == "합계" and out["A10"].value == "총계"
        assert {"A9:F9", "A10:F10", "M10:N10"} <= {str(m) for m in out.merged_cells.ranges}


if __name__ == "__main__":
    check_split_header_sheet()
    check_retitle()
    check_sheet_total()
    check_build_sheet()
    print("test_vatrefund OK")
