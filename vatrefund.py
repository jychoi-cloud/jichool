# /// script
# requires-python = ">=3.10"
# dependencies = ["pypdfium2>=4.30", "openpyxl>=3.1"]
# ///
"""사업별 부가세 환급 자금이체(양식 1212): 국민 운영비 계좌 -> 사업비 계좌.

매월 15일 주간에 전월 매입부가세를 사업비 계좌로 돌려준다. 승인된 지난달 문서(--precedent)를
그대로 본뜬다: 계정·증빙·프로젝트·예산부서·수취 계좌·거래처는 그 문서 값만 쓰고 새로 입력하지 않는다.
바뀌는 것은 금액, 제목·적요의 'N월', 회계·지급일, 첨부(그 달 부가세 환입 내역 엑셀)뿐이다.
금액은 첨부 엑셀 L열(매입부가세) 합계 - J열(결제액 반환 매입부가세) 합계와 같아야 한다.
"""
import argparse
import datetime as dt
import hashlib
import json
from pathlib import Path
import re
import secrets
import sys

import expense as ex
import taxinvoice as tx
from expense import API, CONFIG, Client, ExpenseError, date_value, read_private, won, write_private

FORM_ID = "1212"
DRAFTS = CONFIG / "vat-drafts"
COPY_FIELDS = ("cashCd", "attrCd", "pjtCd", "deptCd", "deptNm", "bankCd", "bankNm", "depositorDc",
               "trCd", "trNm", "regNb", "realDepositorDc", "realDepositorFg")


def month_label(month):
    year, mon = month.split("-")
    return f"{year[2:]}년 {int(mon)}월"


def retitle(title, month):
    new, count = re.subn(r"부가세 환급\(\d{2}년 \d{1,2}월\)", f"부가세 환급({month_label(month)})", title)
    if count != 1:
        raise ExpenseError("지난 문서 제목에서 '부가세 환급(YY년 N월)'을 찾지 못했습니다.")
    return new


def sheet_total(path):
    """첨부 엑셀의 합계·총계 행에서 매입부가세(L) - 반환 매입부가세(J)를 직접 다시 계산한다."""
    import openpyxl
    ws = openpyxl.load_workbook(path, data_only=False).active
    header = next(r for r in range(1, 15) if str(ws.cell(r, 1).value or "").strip() == "No.")
    total_row = next(r for r in range(header + 1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip() == "합계")
    def column(letter):
        return sum(won(ws[f"{letter}{r}"].value or 0) for r in range(header + 1, total_row))
    return column("L") - column("J"), total_row - header - 1


USAGE_TAB = "사용내역"
# 사업비 관리 시트 '사용내역' 탭(3행 머리글) → 첨부 A~N열. 머리글 글자로 위치를 확인한다.
USAGE_COLUMNS = (("No.", "No."), ("[기준]", "통장 실제"), ("지출구분", "지출구분"), ("비목", "비목"), ("세목", "세목"),
                 ("세세목", "세세목"), ("통장잔액", "통장잔액"), ("통장에 찍힌", "통장에 찍힌"), ("입금액", "입금액"),
                 ("(결제액 반환시)", "매입부가세 반환"), ("사업비 사용액", "사업비 사용액"), ("매입부가세", "매입부가세"),
                 ("지급처", "지급처"), ("상세 적요", "상세 적요"))
MONEY_COLUMNS = "GHIJKL"
MONEY_FORMAT = "#,##0"   # 사용자 요청: 3116100이 아니라 3,116,100
REFUND_PAYEE = "(주)엠와이소셜컴퍼니"


def usage_rows(master, month):
    """사업비 관리 시트에서 통장 거래일(D열)이 그 달인 행을 첨부 14열 순서로 돌려준다."""
    import openpyxl
    book = openpyxl.load_workbook(master, data_only=True, read_only=True)
    tabs = [ws for ws in book.worksheets if ws.title.startswith(USAGE_TAB)]
    try:
        if len(tabs) != 1:
            raise ExpenseError("사업비 관리 시트에서 '사용내역' 탭을 하나로 찾지 못했습니다.")
        rows = list(tabs[0].iter_rows(values_only=True))
    finally:
        book.close()   # 읽기 전용 모드는 파일을 열어 둔다(Windows에서 잠김)
    # 머리글이 한 줄(3행)인 시트도, 2·3행에 나뉜 시트도 있다. 3행 글자가 있으면 3행, 없으면 2행.
    header = [str(low or high or "").replace("\n", " ").strip()
              for high, low in zip(rows[1], rows[2])]
    index = []
    for _, words in USAGE_COLUMNS:
        found = [i for i, text in enumerate(header) if text.startswith(words) or words in text]
        if words == "매입부가세":
            found = [i for i in found if text_is(header[i], "매입부가세")]
        if not found:
            raise ExpenseError(f"사용내역 탭 머리글에서 '{words}' 열을 찾지 못했습니다.")
        index.append(found[0])
    year, mon = (int(x) for x in month.split("-"))
    picked = []
    for row in rows[3:]:
        if in_month(row[index[1]], year, mon):
            values = [row[i] for i in index]
            no = values[0]
            values[0] = int(no) if isinstance(no, float) and no.is_integer() else no
            if "부가세 환급" in str(values[13] or ""):
                values[12] = REFUND_PAYEE   # 사용자 요청: 부가세 환입 거래의 지급처는 회사명
            picked.append(values)
    if not picked:
        raise ExpenseError(f"{month} 통장 거래 행이 없습니다.")
    return picked


def in_month(value, year, mon):
    """통장 거래일: 날짜 값이거나 '2026.11.12\n 15:49:26'·'2026-11-12' 같은 글자."""
    if isinstance(value, dt.datetime):
        return (value.year, value.month) == (year, mon)
    found = re.match(r"\s*(\d{4})[.\-/](\d{1,2})[.\-/]", str(value or ""))
    return bool(found) and (int(found[1]), int(found[2])) == (year, mon)


def short_date(value):
    if isinstance(value, dt.datetime):
        return value.strftime("%m/%d")
    found = re.match(r"\s*\d{4}[.\-/](\d{1,2})[.\-/](\d{1,2})", str(value))
    return f"{int(found[1]):02d}/{int(found[2]):02d}"


def text_is(text, word):
    return text.strip().startswith(word)


def build_sheet(master, template, month, out, program=None):
    """지난달 첨부 엑셀을 양식으로 그 달 부가세 환입 내역을 만든다. 지출결의서 번호 열은 넣지 않고 금액은 천 단위 쉼표."""
    import copy
    import openpyxl
    out = Path(out)
    if out.exists():
        raise ExpenseError(f"이미 있는 파일입니다: {out.name}")
    data = usage_rows(master, month)
    book = openpyxl.load_workbook(template)
    ws = book.active
    header = next(r for r in range(1, 15) if str(ws.cell(r, 1).value or "").strip() == "No.")
    first = header + 1
    total = next(r for r in range(first, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip() == "합계")
    remerge, footer = [], []
    for merged in list(ws.merged_cells.ranges):
        if merged.min_row in (total, total + 1) and merged.max_col <= 14:   # 합계·총계 행 칸 합침은 새 위치로 옮긴다
            footer.append((merged.min_row - total, merged.min_col, merged.max_col))
        if merged.max_col > 14 or merged.min_row >= first:
            ws.unmerge_cells(str(merged))
            if merged.min_row < first and merged.min_col <= 14 and (merged.max_row > merged.min_row or merged.min_col < 14):
                remerge.append((merged.min_row, merged.min_col, merged.max_row, min(merged.max_col, 14)))
    if ws.max_column > 14:   # O열 이후(지출결의서 번호 등)는 빼기
        ws.delete_cols(15, ws.max_column - 14)
    for top, left, bottom, right in remerge:
        ws.merge_cells(start_row=top, start_column=left, end_row=bottom, end_column=right)
    body = [copy.copy(ws.cell(first, c)._style) for c in range(1, 15)]
    sums = [copy.copy(ws.cell(total, c)._style) for c in range(1, 15)]
    grand = [copy.copy(ws.cell(total + 1, c)._style) for c in range(1, 15)]
    for r in range(first, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).value = None
    for r in range(1, header):
        cell = ws.cell(r, 1)
        if str(cell.value or "").startswith("2. 기간"):
            cell.value = f"2. 기간 : {month[:4]}년 {int(month[5:])}월"
        if program and str(cell.value or "").startswith("1. 사업명"):
            cell.value = f"1. 사업명: {program}"
    for offset, values in enumerate(data):
        for c, value in enumerate(values, 1):
            cell = ws.cell(first + offset, c)
            cell._style = copy.copy(body[c - 1])
            cell.value = value
    last = first + len(data) - 1
    sum_row, grand_row = last + 1, last + 2
    for c in range(1, 15):
        ws.cell(sum_row, c)._style = copy.copy(sums[c - 1])
        ws.cell(grand_row, c)._style = copy.copy(grand[c - 1])
    ws.cell(sum_row, 1).value = "합계"
    for letter in "IJKL":
        ws[f"{letter}{sum_row}"] = f"=SUM({letter}{first}:{letter}{last})"
    ws.cell(grand_row, 1).value = "총계"
    ws[f"L{grand_row}"] = f"=L{sum_row}-J{sum_row}"
    ws[f"M{grand_row}"] = "* [매입부가세-취소매입부가세]"
    for offset, left, right in footer:
        ws.merge_cells(start_row=sum_row + offset, start_column=left, end_row=sum_row + offset, end_column=right)
    for letter in MONEY_COLUMNS:
        for r in range(first, grand_row + 1):
            ws[f"{letter}{r}"].number_format = MONEY_FORMAT
    book.save(out)
    vat = sum(won(v[11] or 0) for v in data) - sum(won(v[9] or 0) for v in data)
    return {"file": str(out), "rows": len(data), "total": vat,
            "vatRows": [{"No.": v[0], "날짜": short_date(v[1]), "지급처": v[12], "매입부가세": won(v[11])}
                        for v in data if won(v[11] or 0)]}


def sheet_command(args):
    print(json.dumps(build_sheet(Path(args.master).expanduser(), Path(args.template).expanduser(), args.month,
                                 Path(args.out).expanduser(), args.program), ensure_ascii=False, indent=2))


def find_document(client, doc_no):
    today = tx.today_kst()
    since = (dt.datetime.strptime(today, "%Y%m%d") - dt.timedelta(days=366)).strftime("%Y%m%d")
    found = [d for d in client.post(API + "0ap00001", {"appDateFrom": since, "appDateTo": today, "docTitle": "", "fromAm": "",
                                                        "toAm": "", "docNo": doc_no, "docStatus": "", "dateFg": "1"})
             if d.get("docNo") == doc_no]
    if len(found) != 1:
        raise ExpenseError(f"{doc_no} 문서를 하나로 찾지 못했습니다.")
    if str(found[0].get("formId")) != FORM_ID or str(found[0].get("approState")) != "1":
        raise ExpenseError(f"{doc_no}는 승인된 1212 자금이체 문서가 아닙니다.")
    return found[0]


def prepare(args):
    client = Client()
    doc = find_document(client, args.precedent)
    saved = client.document(doc["linkKey"])
    if len(saved["detail"]) != 1:
        raise ExpenseError("지난 문서가 한 행이 아닙니다. 부가세 환급 문서인지 확인하세요.")
    source = saved["detail"][0]
    if "부가세 환급" not in (source.get("rmkDc") or ""):
        raise ExpenseError("지난 문서 적요에 '부가세 환급'이 없습니다.")
    attachment = Path(args.attach).expanduser()
    total, rows = sheet_total(attachment)
    if total != args.amount:
        raise ExpenseError(f"첨부 엑셀 총계({total:,}원)와 금액({args.amount:,}원)이 다릅니다.")
    account = client.erp
    today = tx.today_kst()
    accounting = date_value(args.accounting_date or today)
    divisions = client.post(API + "0ap00017", {"empCd": account["userCode"]})
    if len(divisions) != 1:
        raise ExpenseError("회계단위가 여러 개입니다.")
    title = retitle(saved["head"]["docTitle"], args.month)
    memo = retitle(source["rmkDc"], args.month)
    row = {"coCd": account["companyCode"], "cardDt": "", "cardSq": 0, "sunginNb": "", "vatGroupDc": "",
           "cardCd": "", "cardNm": "", "cardTrCd": "", "cardFg": "",
           "issDt": accounting, "sumAm": args.amount, "vatAm": 0, "supAm": args.amount,
           "empCd": account["userCode"], "empNm": account["userName"],
           "baNb": tx.plain_account(source.get("decryptBaNb") or ""),
           "cashNm": "", "rmkDc": memo, "pjtNm": "", "carCd": "", "carNb": "",
           "issNo": "", "issSq": 0, "cashDt": "", "cashSq": None, "taxTy": "",
           "payDt": date_value(args.pay_date or today),
           "fileGroup": "0", "fileDc": "", "fileInfoList": [], "budgetSts": "0",
           "formId": int(FORM_ID), "linkKey": ""}
    row.update({key: source.get(key) or "" for key in COPY_FIELDS})
    if not row["baNb"]:
        raise ExpenseError("지난 문서의 수취 계좌를 읽지 못했습니다.")
    snapshot = {"dateRules": client.post("/personal/modulecommon/config/getConfig", {
                    "syscfg": [{"moduleCd": "A", "ctrCd": key} for key in ("51", "60")]}),
                "accountingDate": accounting,
                "cashTypes": client.post("/personal/APCodePicker/ApAcashcdTypeCode", {
                    "helpTy": "ACASHCD_TYPE_CODE", "langkind": "KOR", "multiCode": [int(FORM_ID)]}),
                "projects": client.codepicker("SPJT_CODE_AUTH", empCd=account["userCode"], useYn="ALL")}
    issues = list(ex.row_issues(row, snapshot))
    raw = attachment.read_bytes()
    plan = {"schema": 1, "kind": "vatrefund", "formId": FORM_ID, "month": args.month, "precedent": args.precedent,
            "head": {"title": title, "docTitle": title, "coCd": account["companyCode"], "empCd": account["userCode"],
                     "empNm": account["userName"], "deptCd": account["deptCode"], "deptNm": account["deptName"],
                     "divCd": divisions[0]["divCd"], "divNm": divisions[0]["divNm"],
                     "gisu": client.post("/system/financialApi/selectGisuData", {"frDt": accounting})["gisu"],
                     "isuDt": accounting, "docugroupYn": "Y", "onlyCashFg": "1", "fileGroup": "0", "fileDc": "",
                     "pjtCd": saved["head"].get("pjtCd") or "", "pjtNm": "", "consDocTitle": "", "exdocuYn": "N"},
            "rows": [row],
            "body": {"withdraw": [args.withdraw], "notes": args.note or []},
            "attachments": [{"name": attachment.stem, "path": str(attachment), "sha256": hashlib.sha256(raw).hexdigest(),
                             "bytes": len(raw)}],
            "sheetRows": rows, "issues": issues,
            "source": {"form": tx.form_record(client, FORM_ID),
                       "gisu": client.post("/system/financialApi/selectGisuData", {"frDt": accounting})}}
    write_private(Path(args.out).expanduser(), plan)
    print(json.dumps(summary(plan), ensure_ascii=False, indent=2))


def summary(plan):
    row = plan["rows"][0]
    return {"양식": "1212 자금이체", "제목": plan["head"]["docTitle"], "본뜬 문서": plan["precedent"],
            "회계일": plan["head"]["isuDt"], "지급요청일": row["payDt"], "금액": row["sumAm"], "적요": row["rmkDc"],
            "계정·증빙": f"{row['cashCd']} / {row['attrCd']}", "프로젝트": row["pjtCd"], "예산부서": row["deptNm"],
            "수취": f"{row['bankNm']} …{row['baNb'][-4:]} {row['depositorDc']}", "거래처": row["trNm"],
            "출금계좌": plan["body"]["withdraw"], "비고": plan["body"]["notes"],
            "첨부": [a["name"] for a in plan["attachments"]], "첨부 행 수": plan["sheetRows"], "확인필요": plan["issues"]}


def validate(client, plan):
    head = plan["head"]
    if plan.get("kind") != "vatrefund":
        raise ExpenseError("부가세 환급 검토안이 아닙니다.")
    if str(head["coCd"]) != str(client.erp["companyCode"]) or str(head["empCd"]) != str(client.erp["userCode"]):
        raise ExpenseError("검토 파일과 현재 로그인 계정이 다릅니다.")
    if plan["issues"]:
        raise ExpenseError("확인할 항목이 남았습니다:\n" + "\n".join(plan["issues"]))
    for item in plan["attachments"]:
        if hashlib.sha256(Path(item["path"]).read_bytes()).hexdigest() != item["sha256"]:
            raise ExpenseError("첨부할 파일이 검토 이후 변경됐습니다: " + item["name"])
    since = (dt.datetime.strptime(head["isuDt"], "%Y%m%d") - dt.timedelta(days=366)).strftime("%Y%m%d")
    for document in client.post(API + "0ap00001", {"appDateFrom": since, "appDateTo": tx.today_kst(), "docTitle": "", "fromAm": "",
                                                   "toAm": "", "docNo": "", "docStatus": "", "dateFg": "1"}):
        if str(document.get("formId")) == FORM_ID and str(document.get("approState")) not in ("-3", "4") \
                and document.get("docTitle") == head["docTitle"]:
            raise ExpenseError(f"같은 제목의 1212 문서가 이미 있습니다: {document.get('docNo') or document.get('linkKey')}")
    close_date = client.post(API + "0ap00050", {"divCd": head["divCd"]})
    if close_date and close_date != "00000000" and head["isuDt"] <= str(close_date):
        raise ExpenseError("회계처리일자가 지출결의 마감일 이전입니다.")


def verify(client, journal):
    plan = journal["plan"]
    saved = client.document(journal["linkKey"])
    if str(saved["head"]["approState"]) != "5" or len(saved["detail"]) != 1:
        raise ExpenseError(f"ERP 상태={saved['head']['approState']}, 행 수={len(saved['detail'])}. 임시보관 1행이 필요합니다.")
    if saved["head"].get("docTitle") != plan["head"]["docTitle"]:
        raise ExpenseError("저장된 제목이 검토안과 다릅니다.")
    loaded, row = saved["detail"][0], plan["rows"][0]
    for field in ("sumAm", "supAm", "vatAm", "issDt", "payDt", "cashCd", "rmkDc", "pjtCd", "deptCd", "attrCd",
                  "bankCd", "depositorDc", "trNm"):
        left, right = loaded.get(field), row.get(field)
        if (won(left) != won(right)) if field in ("sumAm", "supAm", "vatAm") else str(left or "") != str(right or ""):
            raise ExpenseError(f"저장 후 재조회 값이 다릅니다: {field}")
    if tx.plain_account(loaded.get("decryptBaNb") or "") != row["baNb"]:
        raise ExpenseError("저장 후 재조회한 수취 계좌가 검토안과 다릅니다.")
    eap = ex.eap_init(client, FORM_ID, journal["approKey"], journal["docId"])
    info = eap["resultMap"]["appdocinfo"]
    if len(info) != 1 or str(info[0]["doc_sts"]) != "10":
        raise ExpenseError("전자결재 임시보관 상태를 확인할 수 없습니다.")
    if len(eap["resultMap"]["fileAttachInfo"]) != len(plan["attachments"]):
        raise ExpenseError("전자결재 첨부 개수가 검토안과 다릅니다.")
    journal["status"] = "verified"


def draft(args):
    client = Client()
    plan = read_private(Path(args.plan).expanduser())
    if plan.get("kind") != "vatrefund":
        raise ExpenseError("부가세 환급 검토안이 아닙니다.")
    DRAFTS.mkdir(mode=0o700, parents=True, exist_ok=True)
    key = hashlib.sha256(("vat:" + plan["head"]["docTitle"] + f":{plan['rows'][0]['sumAm']}").encode()).hexdigest()
    path = DRAFTS / (key + ".json")
    with ex.exclusive(DRAFTS / ".lock"):
        if path.exists():
            journal = read_private(path)
            if journal["plan"] != plan:
                raise ExpenseError("이 건은 이미 저장을 시도했습니다. status로 먼저 확인하세요.")
        else:
            journal = {"status": "prepared", "approKey": "ERP_" + "_".join(secrets.token_hex(2) for _ in range(5)), "plan": plan}
            write_private(path, journal)
        tx.continue_draft(client, journal, path, validate_plan=validate, verify=verify)
        print(f"임시보관 및 재조회 확인 완료: 문서 {journal['docId']} / {plan['head']['docTitle']}")
        print(f"작업 기록: {path}")


def status(args):
    out = []
    for path in sorted(DRAFTS.glob("*.json")) if DRAFTS.exists() else []:
        journal = read_private(path)
        out.append({"journal": str(path), "status": journal["status"], "docId": journal.get("docId"),
                    "title": journal["plan"]["head"]["docTitle"]})
    print(json.dumps(out, ensure_ascii=False, indent=2))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser("sheet", help="사업비 관리 시트로 그 달 부가세 환입 내역 첨부 엑셀 만들기 (네트워크 없음)")
    command.add_argument("--master", required=True, help="사업비 관리 시트 xlsx")
    command.add_argument("--template", required=True, help="지난달 첨부 엑셀 (양식)")
    command.add_argument("--month", required=True, help="YYYY-MM")
    command.add_argument("--program", help="사업명 바꾸기 (없으면 양식 그대로)")
    command.add_argument("--out", required=True)
    command.set_defaults(func=sheet_command)
    command = commands.add_parser("prepare", help="지난달 승인 문서를 본떠 검토안 만들기 (쓰기 없음)")
    command.add_argument("--precedent", required=True, help="본뜰 승인 문서번호 (예: MYSC-2026-5810)")
    command.add_argument("--month", required=True, help="환급 대상 월 YYYY-MM")
    command.add_argument("--amount", required=True, type=int)
    command.add_argument("--attach", required=True, help="그 달 부가세 환입 내역 엑셀")
    command.add_argument("--withdraw", required=True, help="출금계좌 표기 (지난 문서와 같게)")
    command.add_argument("--note", action="append", help="비고 줄 (없으면 빈 칸)")
    command.add_argument("--accounting-date")
    command.add_argument("--pay-date")
    command.add_argument("--out", required=True)
    command.set_defaults(func=prepare)
    command = commands.add_parser("draft", help="임시보관 후 재조회 확인")
    command.add_argument("plan")
    command.set_defaults(func=draft)
    command = commands.add_parser("status")
    command.set_defaults(func=status)
    args = parser.parse_args()
    try:
        args.func(args)
    except ExpenseError as error:
        print(f"오류: {error}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
