"""카드 명세서 한 달 치를 명세서 누적(요약)·명세서상세 CSV에 더한다.

사용:
  python3 statement_cumulate.py <명세서행.csv> <결제일 YYYY-MM-DD> <출금일 YYYY-MM-DD> <명세서 결제액>
      <이용내역 누적.csv> <이전 요약.csv|-> <이전 상세.csv|-> <새 요약.csv> <새 상세.csv>
      [--actual <실제 결제액: 출금은 양수, 환급 입금은 음수>] [--note <비고>]

<명세서행.csv>는 bc_statement.py의 출력이다. 이전 누적 시트는 Drive에서 CSV로 받아 넘기고, 처음이면 '-'를 준다.
같은 결제일이 이전 요약에 이미 있으면 그 달의 요약·상세를 새것으로 바꾼다.
상세의 가맹점은 이용내역 누적에서 이용일과 금액이 같은 행을 찾아 채운다. 할인 행은 같은 날 바로 앞 이용 행에 붙이고,
복지후생서비스대금은 같은 날 같은 금액의 이용 행을 먼저 찾는다.
"""
import csv
import sys
from datetime import date, timedelta

SUM_H = ["결제일", "출금일", "이용기간", "이용건수", "이용합계", "할인합계", "할인 내역", "수수료",
         "명세서 결제액", "실제 결제(우리은행)", "차이", "비고"]
DET_H = ["결제일", "이용일", "구분", "가맹점/항목", "할인 종류", "금액"]
FEE_PREFIX = "fiÎ˘fi√ˆ"  # 바로알림서비스 이용료 행(깨진 글자)


def read(path):
    if path == "-":
        return []
    with open(path, encoding="utf-8") as f:
        rows = list(csv.reader(f))
    return rows[1:]


def main(argv):
    opts = {}
    while len(argv) > 10 and argv[-2].startswith("--"):
        opts[argv[-2]] = argv[-1]
        argv = argv[:-2]
    if len(argv) != 10:
        print(__doc__)
        return 2
    stmt, pay, out, due, usage, old_s, old_d, new_s, new_d = argv[1:]
    due = int(due.replace(",", ""))
    with open(usage, encoding="utf-8") as f:
        use = list(csv.DictReader(f))
    with open(stmt, encoding="utf-8") as f:
        rows = list(csv.DictReader(f))
    taken, det, last, disc = set(), [], {}, {}
    n = total = fee = 0
    for r in rows:
        d, o, i = r["날짜시각"][:10], int(r["출금"] or 0), int(r["입금"] or 0)
        if r["구분"] == "명세서 이용":
            if r["내용"].startswith(FEE_PREFIX):
                if o:
                    fee += o
                    det.append([pay, d, "수수료", "바로알림서비스 이용료", "", o])
                continue
            if not o:
                continue
            m = next((k for k, u in enumerate(use) if k not in taken and u["날짜시각"][:10] == d
                      and int(u["출금"] or 0) == o), None)
            name = use[m]["내용"] if m is not None else "(이용내역에 없음)"
            if m is not None:
                taken.add(m)
            last[d] = name
            n += 1
            total += o
            det.append([pay, d, "이용", name, "", o])
        else:
            kind = r["내용"]
            disc[kind] = disc.get(kind, 0) + i
            tgt = None
            if kind == "복지후생서비스대금":
                tgt = next((x[3] for x in det if x[1] == d and x[2] in ("이용", "수수료") and x[5] == i), None)
            if tgt is None and d in last:
                tgt = last[d] + (" (일부)" if kind == "복지후생서비스대금" else "")
            det.append([pay, d, "할인", tgt or "", kind, -i])
    dsum = sum(disc.values())
    calc = total + fee - dsum
    if calc != due:
        print(f"검산 불일치: 이용 {total:,} + 수수료 {fee:,} - 할인 {dsum:,} = {calc:,} / 명세서 {due:,}")
        return 1
    # BC 이용기간은 결제 전월 1일~말일이다(전월 말일 이용분이 다음 달로 넘어가는 경우는 비고에 적는다)
    y, m = int(pay[:4]), int(pay[5:7])
    py, pm = (y, m - 1) if m > 1 else (y - 1, 12)
    end = (date(y, m, 1) - timedelta(days=1)).day
    period = f"{py}-{pm:02d}-01~{py}-{pm:02d}-{end:02d}"
    actual = opts.get("--actual")
    if actual is None:
        act, diff = "", ""
    else:
        a = int(actual.replace(",", ""))
        act = f"{a:,} 출금" if a >= 0 else f"{-a:,} 입금"
        diff = a - due
    summ = [r for r in read(old_s) if r[0] != pay]
    summ.append([pay, out, period, n, total, dsum, " / ".join(f"{k} {v:,}" for k, v in disc.items()),
                 fee, due, act, diff, opts.get("--note", "")])
    summ.sort(key=lambda r: r[0])
    details = [r for r in read(old_d) if r[0] != pay] + det
    details.sort(key=lambda r: (r[0], r[1]))
    for path, head, body in ((new_s, SUM_H, summ), (new_d, DET_H, details)):
        with open(path, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(head)
            w.writerows(body)
    print(f"{pay}: 이용 {n}건 {total:,} / 할인 {dsum:,} / 수수료 {fee:,} = {due:,} (검산 일치)")
    print(f"요약 {len(summ)}개월, 상세 {len(details)}행. 가맹점 못 찾음 {sum(1 for x in det if x[3] == '(이용내역에 없음)')}건")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
