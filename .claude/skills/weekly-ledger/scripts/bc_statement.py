"""BC카드 이용대금명세서 PDF(복호화본)를 읽어 결제 요약과 이용·할인 행을 뽑는다.

사용: python3 bc_statement.py <명세서.pdf> <출력_행.csv>
출력: 표준 열 CSV(날짜시각, 자산, 구분, 내용, 출금, 입금, 잔액)와 요약 출력(결제일, 출금일, 결제액, 이용합계, 할인합계, 수수료)

이 명세서의 한글은 폰트 매핑이 없어 글자가 깨진다. 숫자와 날짜만 믿고 쓴다.
- 이용 행: 'YY.MM.DD … 금액 수수료 [할인표시] 잔액'. 금액이 음수인 행은 할인 행이다.
- 할인 종류는 깨진 글자를 아래 LABELS로 되돌린다. 깨지는 방식은 명세서마다 같다. 표에 없는 종류는
  '할인(종류 미확인)'으로 나오니, 페이지를 이미지로 그려서(pdfplumber page.to_image) 읽고 LABELS에 더한다.
- 결제일·출금일은 'YYYY‚ MM˘ DDœ' 꼴로 깨져 나온다. 숫자만 뽑아 쓴다.
"""
import csv
import re
import sys

import pdfplumber


# 깨진 글자 → 할인 종류. 2026-05·06·07·12 명세서 이미지로 확인했다
LABELS = {
    "˝∞“Œ": "생활할인",
    "÷Ø“Œ": "주유할인",
    "ø«“Œ": "커피할인",
    "Ì«°“Œ": "편의점할인",
    "Îfl≥Î“Œ": "대중교통할인",
    "´Â¸ ¬©ÆÛ∞«": "카드형 온누리상품권",
    "πˆƒ˝≠Ò∫Î›": "복지후생서비스대금",
}


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        return 2
    with pdfplumber.open(sys.argv[1]) as pdf:
        text = "\n".join((p.extract_text() or "") for p in pdf.pages)
    rows = []
    num = re.compile(r"^-?[\d,]+$")
    for line in text.splitlines():
        m = re.match(r"^(\d{2})\.(\d{2})\.(\d{2})\s+(.*)$", line.strip())
        if not m:
            continue
        yy, mm, dd, rest = m.groups()
        tok = rest.split()
        # 끝에서부터: 잔액, [할인표시], 수수료, 금액. 금액 앞의 숫자(TOP포인트 등)는 이름 쪽에 남는다
        try:
            bal = tok.pop()
            if not num.match(tok[-1]):
                tok.pop()
            fee, amt = tok.pop(), tok.pop()
        except IndexError:
            continue
        if not (num.match(bal) and num.match(fee) and num.match(amt)):
            continue
        amt = int(amt.replace(",", ""))
        rows.append({
            "날짜시각": f"20{yy}-{mm}-{dd} 00:00:00", "자산": "BC바로카드",
            "구분": "명세서 할인" if amt < 0 else "명세서 이용",
            "내용": LABELS.get(" ".join(tok), "할인(종류 미확인)") if amt < 0 else " ".join(tok),
            "출금": max(amt, 0), "입금": max(-amt, 0), "잔액": "",
            "_fee": int(fee.replace(",", "")),
        })
    dates = re.findall(r"(20\d{2})\D{1,3}(\d{1,2})\D{1,3}(\d{1,2})\D", text)
    # 요약: 첫 페이지 '결제일', '출금일' 근처 날짜는 이용내역 날짜보다 뒤다
    pay = sorted({f"{y}-{int(m):02d}-{int(d):02d}" for y, m, d in dates})
    use = sum(r["출금"] for r in rows)
    disc = sum(r["입금"] for r in rows)
    fee = sum(r["_fee"] for r in rows)
    # 굵은 글씨는 글자가 두 번씩 찍혀 '11,,334455,,777700'처럼 나온다. 두 글자씩 겹친 숫자열을 되돌린다
    doubled = [t for t in re.findall(r"[\d,]{8,}", text) if len(t) % 2 == 0 and t[0::2] == t[1::2]]
    total = doubled[0][0::2] if doubled else None
    with open(sys.argv[2], "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["날짜시각", "자산", "구분", "내용", "출금", "입금", "잔액"], extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    print(f"이용 {sum(1 for r in rows if r['출금'])}건 합계 {use:,} / 할인 {sum(1 for r in rows if r['입금'])}건 합계 {disc:,} / 수수료 {fee:,}")
    print(f"계산 결제액(이용 - 할인 + 수수료) = {use - disc + fee:,}")
    if total:
        print(f"명세서 결제액(1쪽 굵은 글씨) = {total}")
    print(f"문서 안 날짜(결제일·출금일 후보): {', '.join(pay[-4:])}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
