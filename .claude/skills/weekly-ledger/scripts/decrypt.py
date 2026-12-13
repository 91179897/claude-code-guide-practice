"""암호 걸린 xlsx를 복호화한다.

사용: LEDGER_PW=<비밀번호> python3 decrypt.py <입력.xlsx> <출력.xlsx>

비밀번호는 환경변수로만 받는다. 인자나 파일로 받지 않아 셸 기록과 디스크에 남지 않는다.
"""
import os
import sys

import msoffcrypto  # pip install msoffcrypto-tool


def main() -> int:
    if len(sys.argv) != 3:
        print(__doc__)
        return 2
    password = os.environ.get("LEDGER_PW")
    if not password:
        print("LEDGER_PW 환경변수가 비어 있습니다.", file=sys.stderr)
        return 2
    src, dst = sys.argv[1], sys.argv[2]
    with open(src, "rb") as f:
        office = msoffcrypto.OfficeFile(f)
        if not office.is_encrypted():
            with open(dst, "wb") as out:
                f.seek(0)
                out.write(f.read())
            print(f"암호 없음, 그대로 복사: {dst}")
            return 0
        office.load_key(password=password)
        with open(dst, "wb") as out:
            try:
                office.decrypt(out)
            except Exception as e:  # 비밀번호 오류 등
                print(f"복호화 실패: {src}: {e}", file=sys.stderr)
                return 1
    print(f"복호화 완료: {dst}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
