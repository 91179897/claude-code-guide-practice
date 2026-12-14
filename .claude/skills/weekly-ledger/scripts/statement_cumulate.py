"""카드 명세서 한 달 치를 명세서 누적 통합문서(xlsx)에 더한다.

사용:
  python3 statement_cumulate.py <누적.xlsx> <명세서행.csv> <결제일 YYYY-MM-DD> <출금일 YYYY-MM-DD> <명세서 청구액>
      <이용내역 누적.csv> <새 누적.xlsx> [--actual <실제 결제: 출금은 양수, 환급 입금은 음수>] [--note <비고>]

<누적.xlsx>는 Drive의 `누적_06_BC바로카드_명세서` 시트를 xlsx로 내려받은 것이다. <명세서행.csv>는 bc_statement.py 출력이다.
통합문서 구조(시트 이름과 열 순서는 아래 상수와 같아야 한다):
  - 월별: 결제월마다 한 줄. 예상 청구액·차이·상세 행수는 수식이다. 맨 아래 '합계' 줄은 매번 다시 만든다.
  - 상세: 명세서 항목마다 한 줄. 할인·복지 차감은 대상 이용 행의 열에 붙인다. 청구액은 수식이다.
  - 가계부 입력안, 안내: 이 스크립트는 건드리지 않는다.
같은 결제월의 상세가 이미 있으면 바꾼다. 월별 줄의 해외·누락, 취소·환급, 할부 시차, 비고는 사람이 적은 값이라 유지한다.
"""
import csv
import sys
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill

MONTH_H = ["결제월", "결제일", "사용합계", "복지할인", "생활할인", "기타할인", "수수료", "해외·누락 사용", "취소·환급",
           "할부 시차", "예상 청구액", "명세서 청구액", "실제 결제", "차이", "상세 행수", "상태", "비고"]
DET_H = ["결제월", "이용일자", "가맹점", "구분", "청구 원금", "할인액", "할인 종류", "복지 차감", "수수료", "청구액",
         "현지금액(USD)", "적용 환율", "분류", "소분류", "비고"]
FEE_PREFIX = "fiÎ˘fi√ˆ"  # bc_statement.py가 깨진 글자 그대로 내는 바로알림서비스 이용료 행
WELFARE = "복지후생서비스대금"
NUM = "#,##0;-#,##0;0"
HEAD_FILL = PatternFill("solid", fgColor="DDE5F0")


def read_rows(ws, width):
    rows = []
    for r in ws.iter_rows(min_row=2, max_col=width, values_only=True):
        if r[0] in (None, "합계"):
            continue
        rows.append(list(r))
    return rows


def write_month(ws, rows):
    ws.delete_rows(1, ws.max_row)
    ws.append(MONTH_H)
    rows.sort(key=lambda r: str(r[0]))
    for i, r in enumerate(rows, start=2):
        r = r[:]
        r[10] = f"=SUM(C{i}:J{i})"
        r[13] = f'=IF(M{i}="","",K{i}-M{i})'
        r[14] = f"=COUNTIF(상세!A:A,A{i})"
        ws.append(r)
    n = len(rows) + 1
    total = ["합계", None] + [f"=SUM({c}2:{c}{n})" for c in "CDEFGHIJKLM"] + [f"=SUM(N2:N{n})", f"=SUM(O2:O{n})", None, None]
    ws.append(total)
    style(ws, [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15], {1: 9, 2: 11, 16: 16, 17: 70})
    for c in ws[n + 1]:
        c.font = Font(bold=True)


def write_detail(ws, rows):
    ws.delete_rows(1, ws.max_row)
    ws.append(DET_H)
    rows.sort(key=lambda r: (str(r[0]), str(r[1])))
    for i, r in enumerate(rows, start=2):
        r = r[:]
        r[9] = f"=E{i}+F{i}+H{i}+I{i}"
        ws.append(r)
        ws.cell(i, 2).number_format = "yyyy-mm-dd"
    style(ws, [5, 6, 8, 9, 10, 11], {1: 9, 2: 11, 3: 40, 4: 8, 7: 16, 13: 14, 14: 10, 15: 40})


def style(ws, num_cols, widths):
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = HEAD_FILL
    ws.freeze_panes = "B2"
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.column in num_cols:
                c.number_format = NUM
    for col, w in widths.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w


def statement_rows(stmt, month, usage):
    """bc_statement.py 출력 → 상세 행과 월별 합계."""
    taken, det = set(), []
    tot = {"use": 0, "welfare": 0, "life": 0, "other": 0, "fee": 0}
    with open(stmt, encoding="utf-8") as f:
        lines = list(csv.DictReader(f))
    for r in lines:
        d, o, i = r["날짜시각"][:10], int(r["출금"] or 0), int(r["입금"] or 0)
        if r["구분"] == "명세서 이용":
            if r["내용"].startswith(FEE_PREFIX):
                if o:
                    tot["fee"] += o
                    det.append(row(month, d, "바로알림서비스 이용료", "SMS", o))
                continue
            if not o:
                continue
            k = next((k for k, u in enumerate(usage) if k not in taken and u["날짜시각"][:10] == d
                      and int(u["출금"] or 0) == o), None)
            name = usage[k]["내용"] if k is not None else "(이용내역에 없음)"
            if k is not None:
                taken.add(k)
            tot["use"] += o
            det.append(row(month, d, name, "일시불", o))
            continue
        kind = r["내용"]
        same_day = [x for x in det if x[1].strftime("%Y-%m-%d") == d and x[3] in ("일시불", "SMS")]
        if kind == WELFARE:
            tot["welfare"] -= i
            t = next((x for x in same_day if x[7] == 0 and x[4] == i), None) or \
                next((x for x in reversed(same_day) if x[7] == 0), None)
            if t:
                t[7] = -i
            else:
                det.append(row(month, d, "(대상 미확인) 복지 차감", "복지", 0, welfare=-i))
        else:
            tot["life" if kind == "생활할인" else "other"] -= i
            t = next((x for x in reversed(same_day) if x[5] == 0), None)
            if t:
                t[5], t[6] = -i, kind
            else:
                tgt = same_day[-1][2] if same_day else "(대상 미확인)"
                det.append(row(month, d, f"{tgt} 추가 할인", "할인", 0, disc=-i, disc_kind=kind))
    return det, tot


def row(month, d, name, kind, amt, disc=0, disc_kind=None, welfare=0):
    return [month, datetime.strptime(d, "%Y-%m-%d"), name, kind, amt, disc, disc_kind, welfare, 0,
            None, None, None, None, None, None]


def main(argv):
    opts = {}
    while len(argv) > 8 and argv[-2].startswith("--"):
        opts[argv[-2]] = argv[-1]
        argv = argv[:-2]
    if len(argv) != 8:
        print(__doc__)
        return 2
    book, stmt, pay, out, due, usage_path, new = argv[1:]
    due = int(due.replace(",", ""))
    month = pay[:7]
    with open(usage_path, encoding="utf-8") as f:
        usage = list(csv.DictReader(f))
    det, t = statement_rows(stmt, month, usage)
    calc = t["use"] + t["fee"] + t["welfare"] + t["life"] + t["other"]
    if calc != due:
        print(f"검산 불일치: 이용 {t['use']:,} + 수수료 {t['fee']:,} 복지 {t['welfare']:,} 생활 {t['life']:,} "
              f"기타 {t['other']:,} = {calc:,} / 명세서 {due:,}")
        return 1
    wb = openpyxl.load_workbook(book)
    months = read_rows(wb["월별"], len(MONTH_H))
    details = [r for r in read_rows(wb["상세"], len(DET_H)) if r[0] != month] + det
    m = next((r for r in months if r[0] == month), None)
    if m is None:
        m = [month] + [None] * (len(MONTH_H) - 1)
        months.append(m)
    m[1] = pay
    m[2:7] = [t["use"], t["welfare"], t["life"], t["other"], t["fee"]]
    for j in (7, 8, 9):
        m[j] = m[j] or 0
    m[11] = due
    if "--actual" in opts:
        m[12] = int(opts["--actual"].replace(",", ""))
    m[15] = "명세서 확인" if m[12] is not None else "명세서 확인 (출금 확인 전)"
    if "--note" in opts:
        m[16] = opts["--note"] if not m[16] else f"{m[16]} / {opts['--note']}"
    write_month(wb["월별"], months)
    write_detail(wb["상세"], details)
    wb.save(new)
    miss = sum(1 for x in det if x[2].startswith("(이용내역에 없음)") or x[2].startswith("(대상 미확인)"))
    print(f"{month}: 이용 {t['use']:,} 복지 {t['welfare']:,} 생활 {t['life']:,} 기타 {t['other']:,} 수수료 {t['fee']:,} "
          f"= {due:,} (검산 일치). 상세 {len(det)}행, 대상·가맹점 못 찾음 {miss}행")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
