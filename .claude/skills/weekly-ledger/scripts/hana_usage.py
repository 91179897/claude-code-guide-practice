"""하나카드 '카드이용내역 조회' 엑셀(xls)을 누적 시트용 CSV와 대조용 표준 CSV로 바꾼다.

사용: python3 hana_usage.py <누적 출력.csv> <대조 출력.csv> <입력 ...>
입력: 하나카드 이용내역 xls(여러 개 가능)와 이전 누적 CSV(이 스크립트의 누적 출력 형식).
같은 승인번호·이용일시는 한 건이다. 뒤에 준 입력이 앞의 것을 덮는다. 매입 상태가 바뀌므로 최신 파일을 뒤에 준다.

누적 열: 이용일시, 승인번호, 가맹점명, 이용구분, 할부기간, 승인금액, 매입, 매입금액, 매입할인금액, 매입취소금액, 상태, 청구금액
  청구금액 = 매입금액 - 매입취소금액(매입금액은 이미 매입할인을 뺀 금액이다). 미매입이고 상태가 정상이면 승인금액(아직 매입 전), 상태가 취소면 0.

대조 출력(normalize.py 표준 열: 날짜시각, 자산, 구분, 내용, 출금, 입금, 잔액)은 가계부 적는 방식에 맞춘다.
  - 금액은 승인 시점 금액이다. 신판(해외)은 승인금액, 부분취소는 원래 매입금액을 쓴다. 해외 환율 차이와 매입할인은 월간 조정 대상이라 따로 집계한다.
  - 부분취소는 매입취소금액을 입금 행으로 한 줄 더 둔다(날짜는 이용일. 실제 취소일은 파일에 없다).
  - 할부는 할부기간 개월 수로 나눠 이용월부터 매월 말일 행을 만든다. 나머지 원은 첫 회차에 붙인다.
  - 전액 취소(상태 취소)는 빼고, 건수만 보고한다.
"""
import calendar
import csv
import sys
from datetime import datetime

import xlrd

CUM_H = ["이용일시", "승인번호", "가맹점명", "이용구분", "할부기간", "승인금액", "매입", "매입금액", "매입할인금액",
         "매입취소금액", "상태", "청구금액"]
STD_H = ["날짜시각", "자산", "구분", "내용", "출금", "입금", "잔액"]
ASSET = "하나카드"


def num(v):
    if v in ("", None, "-"):
        return 0
    return int(round(float(str(v).replace(",", ""))))


def read_xls(path):
    sh = xlrd.open_workbook(path, logfile=open("/dev/null", "w")).sheet_by_index(0)
    hdr = None
    out = []
    for i in range(sh.nrows):
        row = [str(sh.cell_value(i, j)).strip() for j in range(sh.ncols)]
        names = [c.replace("\n", "") for c in row]
        if hdr is None:
            if "이용일" in names and "승인번호" in names:
                hdr = names
            continue
        g = dict(zip(hdr, row))
        if not g.get("이용일", "")[:4].isdigit():
            continue
        out.append({
            "이용일시": f"{g['이용일'].replace('.', '-')} {g.get('이용시간', '00:00:00')}",
            "승인번호": g["승인번호"].split(".")[0].zfill(8),
            "가맹점명": " ".join(g["가맹점명"].split()),
            "이용구분": g["이용구분"], "할부기간": g.get("할부기간", "-"),
            "승인금액": num(g["승인금액"]), "매입": g["매입"], "매입금액": num(g["매입금액"]),
            "매입할인금액": num(g["매입할인금액"]), "매입취소금액": num(g["매입취소금액"]), "상태": g["상태"],
        })
    if hdr is None:
        raise SystemExit(f"{path}: 머리행(이용일·승인번호)을 찾지 못함")
    return out


def read_cum(path):
    with open(path, encoding="utf-8") as f:
        rows = list(csv.DictReader(f))
    for r in rows:
        for k in ("승인금액", "매입금액", "매입할인금액", "매입취소금액"):
            r[k] = num(r[k])
        r["승인번호"] = r["승인번호"].zfill(8)
    return rows


def billed(r):
    if r["상태"] == "취소":
        return 0
    if r["매입"] == "미매입":
        return r["승인금액"]
    return r["매입금액"] - r["매입취소금액"]


def month_end(y, m):
    return datetime(y, m, calendar.monthrange(y, m)[1])


def std_rows(r):
    """가계부 대조용 표준 행."""
    if r["상태"] == "취소":
        return []
    dt = datetime.strptime(r["이용일시"], "%Y-%m-%d %H:%M:%S")
    kind = f"{r['이용구분']} #{r['승인번호']}"
    if r["이용구분"] == "신판" or r["매입"] == "미매입":
        base = r["승인금액"]
    elif r["매입취소금액"]:
        base = r["매입금액"]
    else:
        base = r["승인금액"]
    n = num(r["할부기간"])
    out = []
    if r["이용구분"] == "할부" and n > 1:
        each, rest = divmod(base, n)
        y, m = dt.year, dt.month
        for k in range(n):
            d = month_end(y, m)
            out.append([d.strftime("%Y-%m-%d 23:59:00"), ASSET, f"{kind} {k + 1}/{n}", r["가맹점명"],
                        each + (rest if k == 0 else 0), 0, ""])
            y, m = (y, m + 1) if m < 12 else (y + 1, 1)
    else:
        out.append([r["이용일시"], ASSET, kind, r["가맹점명"], base, 0, ""])
    if r["매입취소금액"]:
        out.append([r["이용일시"], ASSET, f"부분취소 #{r['승인번호']}", r["가맹점명"], 0, r["매입취소금액"], ""])
    return out


def main(argv):
    if len(argv) < 4:
        print(__doc__)
        return 2
    cum_out, std_out, inputs = argv[1], argv[2], argv[3:]
    merged, dup = {}, 0
    for p in inputs:
        rows = read_cum(p) if p.endswith(".csv") else read_xls(p)
        for r in rows:
            k = (r["승인번호"], r["이용일시"])
            dup += k in merged
            merged[k] = r
    rows = sorted(merged.values(), key=lambda r: r["이용일시"])
    for r in rows:
        r["청구금액"] = billed(r)
    with open(cum_out, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=CUM_H)
        w.writeheader()
        w.writerows(rows)
    std = [s for r in rows for s in std_rows(r)]
    std.sort(key=lambda s: s[0])
    with open(std_out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(STD_H)
        w.writerows(std)
    fx = sum(r["매입금액"] - r["승인금액"] for r in rows if r["이용구분"] == "신판" and r["매입"] == "매입")
    disc = sum(r["매입할인금액"] for r in rows)
    cancel = sum(1 for r in rows if r["상태"] == "취소")
    print(f"누적 {len(rows)}건 ({rows[0]['이용일시'][:10]} ~ {rows[-1]['이용일시'][:10]}), 겹친 건 {dup}건 → {cum_out}")
    print(f"대조용 {len(std)}행 → {std_out}. 전액 취소 {cancel}건 제외")
    print(f"해외 환율 차이(매입-승인) 합계 {fx:+,} / 매입할인 합계 {disc:,} (월간 조정 대상)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
