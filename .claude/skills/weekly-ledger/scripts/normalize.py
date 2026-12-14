"""은행·페이 거래내역(복호화된 xlsx, 우리은행 복호화 HTML, 기존 누적 원본)을 표준 CSV로 바꾼다.

사용: python3 normalize.py <자산번호> <출력.csv> [--card <이용카드코드>] <입력파일> [<입력파일> ...]

표준 열: 날짜시각, 자산, 구분, 내용, 출금, 입금, 잔액
- 자산번호와 자산 이름은 ../assets.md 표에서 읽는다.
- 머리행은 날짜 열('거래일시', '승인일시' 등)이 있는 행을 시트마다 찾는다. 열 이름의 공백·줄바꿈은 무시한다.
- 이름이 '연결계좌'인 시트는 다른 계좌라서 건너뛴다.
- 카드: --card를 주면 '이용카드' 열이 그 코드인 행만 쓴다. 승인금액은 출금, 취소금액은 취소일자에 입금으로 기록한다.
  잔액이 없으므로 구분 열에 '#승인번호'를 붙여 중복 키로 쓴다.
- 여러 입력을 합칠 때 중복 키(분 단위 시각, 출금, 입금, 잔액 또는 구분)가 같으면 하나만 남긴다.
"""
import csv
import io
import re
import sys
from datetime import datetime

import os

HERE = os.path.dirname(os.path.abspath(__file__))


def asset_names():
    """assets.md 표에서 {번호: 자산}."""
    m = {}
    for line in open(os.path.join(HERE, "..", "assets.md"), encoding="utf-8"):
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) >= 2 and re.fullmatch(r"\d{2}", cells[0]):
            m[cells[0]] = cells[1]
    return m

SKIP_SHEETS = {"연결계좌"}

# 자산별 열 이름 후보. 앞에 있는 이름이 먼저 쓰인다.
COLS = {
    "date": ["거래일시", "승인일시"],
    "kind": ["거래구분", "거래유형", "적요", "구분", "이용구분(개월수)"],
    "desc": ["가맹점명", "기재내용", "적요내용", "적요", "내용", "계좌정보/결제정보"],
    "out": ["찾으신금액", "출금금액", "승인금액"],
    "in": ["맡기신금액", "입금금액"],
    "signed": ["거래금액"],
    "bal": ["거래후잔액", "잔액"],
    "party": ["상대예금주명"],
    "card": ["이용카드"],
    "approval": ["승인번호"],
    "cancel": ["취소일자취소금액"],
}


def hname(h):
    return re.sub(r"\s+", "", str(h)) if h is not None else ""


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
            if hname(h) == n and i not in used:
                return i
    return None


def rows_from_table(table, asset, card=None):
    """table: 행 리스트. 머리행을 찾아 표준 행을 돌려준다."""
    out = []
    hi = next((i for i, r in enumerate(table) if any(hname(c) in COLS["date"] for c in r if c is not None)), None)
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
    c_card, c_appr, c_cancel = pick(h, COLS["card"]), pick(h, COLS["approval"]), pick(h, COLS["cancel"])
    card = card if c_card is not None else None  # 이용카드 열이 없는 표(지난 누적 CSV 등)는 거르지 않는다
    for r in table[hi + 1:]:
        if c_date is None or c_date >= len(r):
            continue
        dt = parse_dt(r[c_date])
        if dt is None:
            continue
        if card and str(r[c_card]).strip() != card:
            continue
        kind = "" if c_kind is None or r[c_kind] is None else re.sub(r"\s+", " ", str(r[c_kind])).strip()
        if c_appr is not None and r[c_appr] not in (None, ""):
            a = r[c_appr]
            kind = f"{kind} #{int(a) if isinstance(a, float) else str(a).strip()}"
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
        # 카드 취소: '2026.01.16 \n-617,050 원' 형식 → 취소일자에 입금으로 기록
        if c_cancel is not None and r[c_cancel] not in (None, "", "-"):
            m = re.match(r"\s*(\d{4}\.\d{2}\.\d{2})\s*(-?[\d,]+)", str(r[c_cancel]))
            if m:
                out.append({**out[-1], "날짜시각": datetime.strptime(m.group(1), "%Y.%m.%d").strftime("%Y-%m-%d 00:00:00"),
                            "구분": "취소 " + kind, "출금": 0, "입금": abs(int(money(m.group(2))))})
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
    if path.lower().endswith(".xls"):  # 옛 Excel 형식(BC 이용내역 등). pip install xlrd
        import xlrd
        for sh in xlrd.open_workbook(path).sheets():
            if sh.name.strip() not in SKIP_SHEETS:
                yield [sh.row_values(i) for i in range(sh.nrows)]
        return
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb:
        if ws.title.strip() in SKIP_SHEETS:
            continue
        yield [list(r) for r in ws.iter_rows(values_only=True)]


def key(r):
    return (r["날짜시각"][:16], r["출금"], r["입금"], r["잔액"] if r["잔액"] not in ("", None) else r["구분"])


def main():
    args = sys.argv[1:]
    card = None
    if "--card" in args:
        i = args.index("--card")
        card = args[i + 1]
        del args[i:i + 2]
    names = asset_names()
    if len(args) < 3 or args[0] not in names:
        print(__doc__)
        return 2
    asset, outp, inputs = names[args[0]], args[1], args[2:]
    seen, rows, dup = set(), [], 0
    for p in inputs:
        for t in tables_from_file(p):
            for r in rows_from_table(t, asset, card):
                k = key(r)
                if k in seen:
                    dup += 1
                    continue
                seen.add(k)
                rows.append(r)
    rows.sort(key=lambda r: r["날짜시각"])
    with open(outp, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["날짜시각", "자산", "구분", "내용", "출금", "입금", "잔액"])
        w.writeheader()
        w.writerows(rows)
    span = f"{rows[0]['날짜시각'][:10]} ~ {rows[-1]['날짜시각'][:10]}" if rows else "없음"
    print(f"{asset}: {len(rows)}건 ({span}), 중복 제외 {dup}건 -> {outp}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
