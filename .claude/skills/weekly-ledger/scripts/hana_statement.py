"""하나카드 이용대금명세서(복호화된 html) → 명세서 누적 xlsx에 한 달 추가.

usage: hana_statement.py <누적.xlsx|-> <복호화.html> <새 누적.xlsx> [--actual N] [--note T]
  누적.xlsx 자리에 '-'를 주면 새로 만든다. 같은 결제월이 있으면 그 달을 다시 쓴다
  (사람이 적은 '실제 결제'·'비고'는 유지).

탭
  안내   : 열 설명
  월별   : 결제월, 결제일, 이용기간, 이용원금, 수수료, 할인, 명세서 청구액, 확인합계, 실제 결제, 차이, 상세 행수, 비고
  상세   : 결제월, 이용일, 가맹점, 이용금액, 이번달 원금, 수수료, 할인, 할부(회차/기간), 해외 현지금액, 통화, 환율, 원자료
'확인합계'(=원금+수수료)가 명세서 청구액과 다르면 멈춘다.
"""
import html, re, sys
import openpyxl
from openpyxl.styles import Font

MONTH_H = ["결제월", "결제일", "이용기간", "이용원금", "수수료", "할인", "명세서 청구액",
           "확인합계", "실제 결제", "차이", "상세 행수", "비고"]
DET_H = ["결제월", "이용일", "가맹점", "이용금액", "이번달 원금", "수수료", "할인", "할부(회차/기간)",
         "해외 현지금액", "통화", "환율", "원자료"]
GUIDE = [
    ["하나카드(5249) 명세서 누적", ""],
    ["", ""],
    ["출처", "Gmail hanacard@hanacard.co.kr 보안메일(html, 생년월일 6자리). hana_open.js로 복호화 후 hana_statement.py로 추가"],
    ["이용기간", "전월 13일 ~ 당월 12일(작성기준일 13일까지 매입분). 결제일 25일, 우리은행"],
    ["확인합계", "이용원금 + 수수료. 명세서 청구액과 같아야 함"],
    ["할인", "매입할인(주유·커피 등). 이용원금에 이미 빠져 있는 참고값"],
    ["차이", "실제 결제 - 명세서 청구액 (결제일 매출취소 대체 등)"],
    ["수수료", "할부수수료 + 해외서비스수수료(0.2%). 연회비는 상세에 가맹점 '연회비' 행으로 나옴"],
    ["가계부", "가계부 입력은 하나카드_전체기간대조 파일의 '가계부 입력안' 탭 기준"],
]

NUM = re.compile(r"^-?[\d,]+(\.\d+)?$")


def num(s):
    return float(s.replace(",", "")) if "." in s else int(s.replace(",", ""))


def text_lines(path):
    s = open(path, encoding="utf-8").read()
    s = re.sub(r"<(script|style)[^>]*>.*?</\1>", "", s, flags=re.S | re.I)
    s = re.sub(r"<!--|-->", "", s)
    s = re.sub(r"<br\s*/?>|</tr>|</p>|</div>|</li>|</t[dh]>", "\n", s, flags=re.I)
    s = html.unescape(re.sub(r"<[^>]+>", "", s))
    return [re.sub(r"\s+", " ", l).strip() for l in s.split("\n") if l.strip()]


def parse(path):
    L = text_lines(path)
    get = lambda pat: next(m for l in L if (m := re.search(pat, l)))
    i = L.index("원결제일") if "원결제일" in L else next(k for k, l in enumerate(L) if l.startswith("결제일"))
    pay = re.search(r"(\d{4})년 (\d{2})월 (\d{2})일", " ".join(L[i:i + 2]))
    pay_date = f"{pay[1]}-{pay[2]}-{pay[3]}"
    amt_i = next(k for k, l in enumerate(L) if "입금하실 금액" in l)
    total = num(next(l for l in L[amt_i + 1:] if NUM.match(l)))
    per = get(r"일시불 및 할부: ?([\d. ]+~[\d. ]+)")[1].replace(" ", "")

    # 이용내역: 명세서 html 안의 '라벨 값' 레코드. 'A (매출내역)' 같은 구역 표시 뒤에
    # 레코드가 오고, 'C (소계)'는 카드별 소계, 'D (합계)'는 전체 합계.
    LAB = ("이용일자", "가맹점명", "사용금액", "할부기간", "회차", "원금", "수수료",
           "할인구분", "할인금액", "결제후잔액", "포인트")
    recs, cur, sec = [], None, None
    start = next(k for k, l in enumerate(L) if l.startswith("(본인"))
    for l in L[start:]:
        if l.startswith("* 상기 이용내역"):
            break
        if re.match(r"^[A-Z] \(.+\)$", l):
            sec, cur = l, None
            continue
        k = next((x for x in LAB if l == x or l.startswith(x + " ")), None)
        if k is None:
            continue
        v = l[len(k):].strip()
        if k == "이용일자" or cur is None or (k == "가맹점명" and "가맹점명" in cur):
            cur = {"sec": sec}
            recs.append(cur)
        if v:
            cur[k] = v
    N = lambda r, k: num(r[k]) if r.get(k) and NUM.match(r[k]) else 0
    tot = next(r for r in recs if (r["sec"] or "").startswith("D"))
    principal, fee, disc = N(tot, "원금"), N(tot, "수수료"), abs(N(tot, "할인금액"))
    rows = [r for r in recs if r["sec"] and r["sec"][0] not in "CD" and r.get("가맹점명")
            and not r["가맹점명"].startswith("카드소계")]

    # 해외 이용내역 표: 날짜 … 통화, 현지금액, 미화, 환율, 원금, 수수료
    fx = {}
    for k, l in enumerate(L):
        if re.match(r"^[A-Z]{3}$", l) and k >= 3:
            ns = [x for x in L[k + 1:k + 6] if NUM.match(x)]
            d = next((L[j] for j in range(k, k - 6, -1) if re.match(r"^\d{2}/\d{2}$", L[j])), None)
            if d and len(ns) >= 4:
                fx.setdefault(d, []).append((l, num(ns[0]), num(ns[2]), num(ns[3])))
    det = []
    for r in rows:
        d = r.get("이용일자", "")
        hit = next((x for x in fx.get(d, []) if x[3] == N(r, "원금")), None)
        inst = f"{r.get('회차', '')}/{r['할부기간']}" if r.get("할부기간") else ""
        det.append([d, r["가맹점명"], N(r, "사용금액"), N(r, "원금"), N(r, "수수료"),
                    abs(N(r, "할인금액")), inst,
                    hit[1] if hit else None, hit[0] if hit else None, hit[2] if hit else None,
                    " / ".join(f"{k} {v}" for k, v in r.items()
                               if k not in ("sec", "이용일자", "가맹점명"))])
    return dict(pay_date=pay_date, period=per, total=total, principal=principal,
                fee=fee, disc=disc, det=det)


def main(a):
    actual = note = None
    if "--actual" in a:
        i = a.index("--actual"); actual = int(a[i + 1]); del a[i:i + 2]
    if "--note" in a:
        i = a.index("--note"); note = a[i + 1]; del a[i:i + 2]
    src, dec, out = a
    p = parse(dec)
    ym = p["pay_date"][:7]
    check = p["principal"] + p["fee"]
    if check != p["total"]:
        sys.exit(f"확인합계 {check:,} != 청구액 {p['total']:,}: 파싱 확인 필요")
    if src == "-":
        wb = openpyxl.Workbook(); g = wb.active; g.title = "안내"
        for r in GUIDE: g.append(r)
        g["A1"].font = Font(bold=True, size=13)
        for t, h in (("월별", MONTH_H), ("상세", DET_H)):
            w = wb.create_sheet(t); w.append(h)
            for c in w[1]: c.font = Font(bold=True)
    else:
        wb = openpyxl.load_workbook(src)
    mon, det = wb["월별"], wb["상세"]
    old = {}
    for r in range(mon.max_row, 1, -1):
        v = mon.cell(r, 1).value
        if v == "합계":
            mon.delete_rows(r)
        elif v == ym:
            old = {"actual": mon.cell(r, 9).value, "note": mon.cell(r, 12).value}
            mon.delete_rows(r)
    for r in range(det.max_row, 1, -1):
        if det.cell(r, 1).value == ym:
            det.delete_rows(r)
    for d in p["det"]:
        det.append([ym] + d)
    mon.append([ym, p["pay_date"], p["period"], p["principal"], p["fee"], p["disc"], p["total"],
                None, actual if actual is not None else old.get("actual"), None, None,
                note if note is not None else old.get("note")])
    body = sorted([list(r) for r in mon.iter_rows(min_row=2, values_only=True)], key=lambda r: r[0])
    mon.delete_rows(2, mon.max_row)
    for k, r in enumerate(body, 2):
        r[7] = f"=D{k}+E{k}"
        r[9] = f'=IF(I{k}="","",I{k}-G{k})'
        r[10] = f"=COUNTIF(상세!A:A,A{k})"
        mon.append(r)
    n = len(body) + 1
    mon.append(["합계", None, None] + [f"=SUM({c}2:{c}{n})" for c in "DEFGHIJ"])
    drows = sorted([list(r) for r in det.iter_rows(min_row=2, values_only=True)], key=lambda r: (r[0] or "", r[1] or ""))
    det.delete_rows(2, det.max_row)
    for r in drows: det.append(r)
    wb.save(out)
    print(f"{ym}: 청구 {p['total']:,} = 원금 {p['principal']:,} + 수수료 {p['fee']:,} (할인 {p['disc']:,}은 원금에 반영), 상세 {len(p['det'])}행")


if __name__ == "__main__":
    main(sys.argv[1:])
