"""make-dashboard 생성 후 검사 (DASHBOARD_PLAN.md 5절).

- 공유본(dashboard_share.html): 익명 코드 형식(E-XXXX), 원본 employee_id, 원본 이름이 하나라도 있으면 실패
- 내부본(dashboard.html): 익명 코드는 허용, 원본 employee_id·이름이 있으면 실패
이름은 원본 v_employees_current의 name 열을 검사에만 쓰고 어디에도 옮기지 않는다.

build_dashboard.py가 파일을 쓰기 전에 이 검사를 부른다 (걸리면 파일을 쓰지 않음).
이미 만든 파일을 다시 검사할 때:
    python3 <스킬 폴더>/scripts/check_output.py --dir 출력/대시보드/YYYYMM [--raw <원본 인사 데이터.xlsx>]
종료 코드: 0 통과 · 3 실패
"""
import argparse
import os
import re
import sys

sys.dont_write_bytecode = True  # 스킬 폴더에 __pycache__를 만들지 않음

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import check_inputs as ci  # noqa: E402
from nfc_path import nfc, resolve  # noqa: E402  한글 경로 NFC/NFD 정규화

CODE_RE = re.compile(r'E-[0-9A-Z]{4}(?![0-9A-Z])')


def raw_identifiers(raw_path):
    """원본에서 사번·이름 목록만 읽는다 (검사용)."""
    import openpyxl
    ci.refuse_private(raw_path)
    wb = openpyxl.load_workbook(resolve(raw_path), read_only=True)
    ws = wb[{ci.nfc(n): n for n in wb.sheetnames}['v_employees_current']]
    rows = ws.iter_rows(values_only=True)
    header = [ci.nfc(h) if h is not None else None for h in next(rows)]
    i_id, i_nm = header.index('employee_id'), (header.index('name') if 'name' in header else None)
    ids, names = set(), set()
    for r in rows:
        if r[i_id] is not None:
            ids.add(str(r[i_id]).strip())
        if i_nm is not None and r[i_nm]:
            names.add(ci.nfc(r[i_nm]).strip())
    return {i for i in ids if i}, {n for n in names if len(n) >= 2}


def check_html(html_internal, html_share, raw_path=None):
    problems = []
    codes = sorted(set(CODE_RE.findall(html_share)))
    if codes:
        problems.append(f'공유본에 익명 코드 {len(codes)}개가 들어 있음 (예: {codes[0]})')
    if raw_path:
        ids, names = raw_identifiers(raw_path)
        for label, html in (('내부본', html_internal), ('공유본', html_share)):
            hit_ids = [i for i in ids if re.search(r'(?<![0-9A-Za-z])' + re.escape(i) + r'(?![0-9A-Za-z])', html)]
            hit_nm = [n for n in names if n in html]
            if hit_ids:
                problems.append(f'{label}에 원본 사번 {len(hit_ids)}개가 들어 있음')
            if hit_nm:
                problems.append(f'{label}에 원본 이름과 같은 글자 {len(hit_nm)}개가 들어 있음')
    return problems


def main():
    ap = argparse.ArgumentParser(description='대시보드 HTML 식별 정보 검사')
    ap.add_argument('--dir', required=True, help='dashboard.html, dashboard_share.html이 있는 폴더')
    ap.add_argument('--raw', help='원본 인사 데이터 (사번·이름 대조용, 없으면 익명 코드 검사만)')
    a = ap.parse_args()
    d = resolve(a.dir)
    with open(os.path.join(d, 'dashboard.html'), encoding='utf-8') as f:
        hi = f.read()
    with open(os.path.join(d, 'dashboard_share.html'), encoding='utf-8') as f:
        hs = f.read()
    try:
        problems = check_html(hi, hs, a.raw)
    except ci.Stop as e:
        print(f'멈춤: {e}', file=sys.stderr)
        sys.exit(3)
    if problems:
        for p in problems:
            print(f'실패: {p}', file=sys.stderr)
        sys.exit(3)
    print('통과: 공유본에 익명 코드·사번·이름 없음, 내부본에 사번·이름 없음' if a.raw
          else '통과: 공유본에 익명 코드 없음 (원본 미제공 — 사번·이름 대조는 하지 못함)')


if __name__ == '__main__':
    main()
