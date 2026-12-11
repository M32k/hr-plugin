"""식별 정보 검사 — 원본의 실제 사번·이름이 결과 파일에 들어갔는지 확인한다.

사용법:
  python3 <스킬 폴더>/scripts/check_pii.py <원본.xlsx> <검사할 파일...>   # 결과를 넘기기 전
  python3 <스킬 폴더>/scripts/check_pii.py <원본.xlsx>                    # 커밋 전: git에 스테이징된 파일 검사

화면에는 시트(파일)별 발견 건수와 처음 3건의 위치만 보여 주고, 전체 위치 목록은 --list 파일에 저장한다.
값(사번·이름)은 화면에도 파일에도 쓰지 않는다. 발견이 있으면 종료 코드 1.
검사할 파일을 찾지 못하면 건너뛰지 않고 종료 코드 2로 멈춘다 (못 찾은 파일을 '발견 0건'으로 통과시키지 않도록).
한글 폴더·파일 이름은 NFC/NFD 차이를 무시하고 찾는다 (nfc_path.py).
"""
import argparse, os, pathlib, subprocess, sys
sys.dont_write_bytecode = True  # 스킬 폴더에 __pycache__를 만들지 않음 (플러그인 설치 폴더는 읽기 전용일 수 있음)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nfc_path import resolve, ensure_dir, nfc
from collections import OrderedDict
from datetime import datetime
import openpyxl, pandas as pd
from openpyxl.utils import get_column_letter

ap = argparse.ArgumentParser()
ap.add_argument("src"); ap.add_argument("targets", nargs="*")
ap.add_argument("--list", default=None, help="전체 목록 저장 경로 (기본: 비공개/식별정보검사_YYYYMMDD-HHMMSS.txt)")
A = ap.parse_args()

SRC = resolve(A.src)
if not os.path.exists(SRC):
    sys.exit(f"원본 파일 없음: {A.src}")
emp = pd.read_excel(SRC, sheet_name="v_employees_current", dtype=str)
ids = set(emp["employee_id"].dropna())
names = set(emp["name"].dropna()) if "name" in emp else set()

targets = A.targets
if not targets:
    out = subprocess.run(["git", "-c", "core.quotepath=false", "diff", "--cached", "--name-only", "--diff-filter=ACM"],
                         capture_output=True, text=True).stdout
    targets = [t for t in out.splitlines() if t]

def cells(p):
    if p.suffix == ".xlsx":
        wb = openpyxl.load_workbook(p, read_only=True)
        for ws in wb:
            for r, row in enumerate(ws.iter_rows(values_only=True), 1):
                for c, v in enumerate(row, 1):
                    if v is not None:
                        yield f"{p}:{ws.title}", f"{get_column_letter(c)}{r}", str(v)
    elif p.suffix in (".csv", ".md", ".txt", ".json"):
        for i, line in enumerate(p.read_text(errors="ignore").splitlines(), 1):
            yield str(p), f"{i}행", line

missing = [t for t in targets if not os.path.exists(resolve(t))]
if missing:
    print("검사할 파일을 찾지 못했습니다 — 검사를 통과시키지 않고 멈춥니다:")
    for t in missing:
        print(f"  - {nfc(t)}")
    sys.exit(2)

hits = OrderedDict()  # (파일:시트) -> [(위치, 종류)]
for t in targets:
    p = pathlib.Path(resolve(t))
    for where, loc, text in cells(p):
        kinds = [k for k, s in (("사번", ids), ("이름", names)) if any(x in text for x in s)]
        for k in kinds:
            hits.setdefault(where, []).append((loc, k))

total = sum(len(v) for v in hits.values())
print(f"검사 파일 {len(targets)}개 · 발견 {total}건")
if not total:
    sys.exit(0)
for where, lst in hits.items():
    by = {k: sum(1 for _, kk in lst if kk == k) for k in ("사번", "이름")}
    first = ", ".join(f"{loc}({k})" for loc, k in lst[:3])
    print(f"- {where}: {len(lst)}건 (사번 {by['사번']}, 이름 {by['이름']}) · 처음 3건: {first}")
_lp = A.list or os.path.join("비공개", f"식별정보검사_{datetime.now():%Y%m%d-%H%M%S}.txt")
path = pathlib.Path(ensure_dir(os.path.dirname(_lp) or ".")) / os.path.basename(_lp)
with open(path, "w") as f:
    f.write("파일:시트\t위치\t종류\n")
    for where, lst in hits.items():
        for loc, k in lst:
            f.write(f"{where}\t{loc}\t{k}\n")
print(f"전체 목록: {nfc(str(path))}")
sys.exit(1)
