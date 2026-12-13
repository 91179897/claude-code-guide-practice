"""은행·페이 거래내역(복호화된 xlsx, 우리은행 복호화 HTML, 기존 누적 원본)을 표준 CSV로 바꾼다.

사용: python3 normalize.py <자산번호 01~05> <출력.csv> <입력파일> [<입력파일> ...]

표준 열: 날짜시각, 자산, 구분, 내용, 출금, 입금, 잔액
- 머리행은 '거래일시' 또는 '거래 일시'가 있는 행을 시트마다 찾는다.
- 이름이 '연결계좌'인 시트는 다른 계좌라서 건너뛴다.
- 여러 입력을 합칠 때 중복 키(분 단위 시각, 출금, 입금, 잔액)가 같으면 하나만 남긴다.
"""
import csv
import io
import re
import sys
from datetime import datetime

ASSET = {"01": "우리은행", "02": "케이뱅크", "03": "토스뱅크", "04": "카카오뱅크", "05": "카카오페이머니"}
SKIP_SHEETS = {"연결계좌"}

# 자산별 열 이름 후보. 앞에 있는 이름이 먼저 쓰인다.
COLS = {
    "date": ["거래일시", "거래 일시"],
    "kind": ["거래구분", "거래 유형", "적요", "구분"],
    "desc": ["기재내용", "적요내용", "적요", "내용", "계좌 정보 / 결제 정보"],
    "out": ["찾으신금액", "출금금액"],
    "in": ["맡기신금액", "입금금액"],
    "signed": ["거래 금액", "거래금액"],
    "bal": ["거래후 잔액", "거래 후 잔액", "잔액"],
    "party": ["상대 예금주명"],
}


def money(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[원,\s]", "", str(v))
    try:
        return float(s)
    except ValueError:
        return None


def parse_dt(v):
    if isinstance(v, datetime):
        return v
    if v is None:
        return None
    s = re.sub(r"\s+", " ", str(v).strip()).replace(". ", ".")
    for fmt in ("%Y.%m.%d %H:%M:%S", "%Y.%m.%d %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def pick(header, names, used=()):
    for n in names:
        for i, h in enumerate(header):
            if h is not None and str(h).strip() == n and i not in used:
                return i
    return None


def rows_from_table(table, asset):
    """table: 행 리스트. 머리행을 찾아 표준 행을 돌려준다."""
    out = []
    hi = next((i for i, r in enumerate(table) if any(str(c).strip() in COLS["date"] for c in r if c is not None)), None)
    if hi is None:
        return out
    h = table[hi]
    c_date = pick(h, COLS["date"])
    c_out, c_in = pick(h, COLS["out"]), pick(h, COLS["in"])
    c_signed = pick(h, COLS["signed"])
    c_bal = pick(h, COLS["bal"])
    c_desc = pick(h, COLS["desc"])
    c_kind = pick(h, COLS["kind"], used={c_desc})
    c_party = pick(h, COLS["party"])
    for r in table[hi + 1:]:
        if c_date is None or c_date >= len(r):
            continue
        dt = parse_dt(r[c_date])
        if dt is None:
            continue
        kind = "" if c_kind is None or r[c_kind] is None else str(r[c_kind]).strip()
        desc = "" if c_desc is None or r[c_desc] is None else str(r[c_desc]).strip()
        if c_party is not None and r[c_party]:
            desc = f"{desc} ({r[c_party]})" if desc else str(r[c_party])
        if c_out is not None or c_in is not None:
            o = money(r[c_out]) if c_out is not None else 0
            i = money(r[c_in]) if c_in is not None else 0
        else:
            amt = money(r[c_signed]) or 0
            if kind.startswith("[-]") or kind == "출금":
                amt = -abs(amt)
            elif kind.startswith("[+]") or kind == "입금":
                amt = abs(amt)
            o, i = (-amt, 0) if amt < 0 else (0, amt)
        out.append({
            "날짜시각": dt.strftime("%Y-%m-%d %H:%M:%S"),
            "자산": asset,
            "구분": kind,
            "내용": desc,
            "출금": int(o or 0),
            "입금": int(i or 0),
            "잔액": "" if c_bal is None or money(r[c_bal]) is None else int(money(r[c_bal])),
        })
    return out


def tables_from_file(path):
    if path.lower().endswith(".csv"):  # 지난주 누적 시트(표준 열)를 CSV로 내려받은 것
        with open(path, encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
        h = rows[0]
        # 표준 열 이름을 원본 열 이름처럼 바꿔 같은 경로로 처리한다
        rename = {"날짜시각": "거래일시", "구분": "거래구분", "내용": "기재내용", "출금": "출금금액", "입금": "입금금액", "잔액": "잔액"}
        yield [[rename.get(c, c) for c in h]] + rows[1:]
        return
    if path.lower().endswith((".html", ".htm")):
        import pandas as pd
        html = open(path, encoding="utf-8").read()
        for t in pd.read_html(io.StringIO(html)):
            yield [list(t.columns)] + t.astype(object).where(t.notna(), None).values.tolist()
        return
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb:
        if ws.title.strip() in SKIP_SHEETS:
            continue
        yield [list(r) for r in ws.iter_rows(values_only=True)]


def key(r):
    return (r["날짜시각"][:16], r["출금"], r["입금"], r["잔액"])


def main():
    if len(sys.argv) < 4 or sys.argv[1] not in ASSET:
        print(__doc__)
        return 2
    asset = ASSET[sys.argv[1]]
    seen, rows, dup = set(), [], 0
    for p in sys.argv[3:]:
        for t in tables_from_file(p):
            for r in rows_from_table(t, asset):
                k = key(r)
                if k in seen:
                    dup += 1
                    continue
                seen.add(k)
                rows.append(r)
    rows.sort(key=lambda r: r["날짜시각"])
    with open(sys.argv[2], "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["날짜시각", "자산", "구분", "내용", "출금", "입금", "잔액"])
        w.writeheader()
        w.writerows(rows)
    span = f"{rows[0]['날짜시각'][:10]} ~ {rows[-1]['날짜시각'][:10]}" if rows else "없음"
    print(f"{asset}: {len(rows)}건 ({span}), 중복 제외 {dup}건 -> {sys.argv[2]}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
