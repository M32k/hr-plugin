"""make-dashboard 입력 점검 (DASHBOARD_PLAN.md 2절).

결과 엑셀이 hr-risk 결과 엑셀 규격 1.2(hr-risk/references/output_spec.md)를 따르는지,
원본 인사 데이터와 기준일이 같은지 확인한다. 하나라도 어긋나면 대시보드를 만들지 않는다.

    python3 <스킬 폴더>/scripts/check_inputs.py --result <퇴직위험_결과_YYYYMM.xlsx> [--raw <원본 인사 데이터.xlsx>]

종료 코드: 0 통과 · 2 멈춤
이 스크립트는 '비공개/' 폴더를 읽지 않는다. 입력 경로가 그 아래면 바로 멈춘다.
"""
import argparse
import datetime as dt
import os
import re
import sys

sys.dont_write_bytecode = True  # 스킬 폴더에 __pycache__를 만들지 않음

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nfc_path import ensure_dir, nfc, resolve  # noqa: E402,F401  한글 경로 NFC/NFD 정규화 (이 스킬의 scripts/에 있음)

SPEC_VERSION = '1.3'  # 1.2 결과(근거 점수 시트 없음)도 받는다

# 규격 1.2의 시트·열 이름과 순서
SPEC = {
    '요약': ['항목', '내용'],
    '직원별 위험': ['익명 코드', '등급', '데이터 부족', '점수', '전사 백분위', '전월 등급', '본부', '팀', '직급',
                '근속 구간', '주요 사유', '권고 행동', '데이터 충족률', '기준 버전'],
    '조직별 위험': ['조직 단위', '본부', '팀', '인원', '상', '중', '하', '상 비율', '조직 등급', '두드러진 요인', '권고 행동'],
    '데이터 점검': ['점검 항목', '시트', '건수', '내용'],
    '산정 기준': ['구분', '항목', '값', '설명'],
    '검증': ['구분', '등급', '인원', '90일 자발 퇴사 인원', '90일 자발 퇴사율', '신뢰구간 하한', '신뢰구간 상한',
           '180일 자발 퇴사율', '180일 전체 퇴사율', '메모'],
}
REQUIRED_SHEETS = ['요약', '직원별 위험', '조직별 위험', '데이터 점검', '산정 기준']
OPTIONAL_SHEETS = ['검증', '근거 점수']
EVIDENCE = '근거 점수'  # 열: 익명 코드 + 점수에 쓰는 지표 이름(산정 기준의 지표 항목)
VALIDATION_KINDS = ['등급별', '전체', 'AUC', '교차검증', '반례']
SUMMARY_ITEMS = ['요약 1', '요약 2', '요약 3', '예측 질문', '기준일', '기준 버전', '상 인원', '중 인원', '하 인원',
                 '전월 대비', '주의 조직', '주요 사유 분포', '권고 행동', '안내']
# 결과 엑셀 어디에도 있으면 안 되는 식별 정보 열 (규격: 이름·사번·생년·직책·입사일)
PII_HEADERS = {'이름', '성명', '사번', '생년', '생년월일', '직책', '입사일',
               'name', 'employee_id', 'birth_date', 'hire_date', 'role_title'}

# 원본에서 읽는 시트·열 (DASHBOARD_PLAN 2-2). 퇴사라벨·hr_employees는 읽지 않는다.
RAW_COLUMNS = {
    'v_employees_current': ['employee_id', 'as_of', 'division_name', 'org_unit_name'],
    'v_attendance_monthly': ['employee_id', 'pay_month', 'overtime_hours'],
    'hr_performance_reviews': ['employee_id', 'final_rating', 'finalized_at', 'status'],
    'hr_compensation_history': ['employee_id', 'effective_from', 'change_pct', 'change_reason'],
}
PRIVATE_DIR = '비공개'


class Stop(Exception):
    """대시보드를 만들지 않고 멈춰야 하는 경우."""


def refuse_private(path):
    parts = [nfc(p) for p in os.path.abspath(os.path.expanduser(str(path))).split(os.sep)]
    if PRIVATE_DIR in parts:
        raise Stop(f'비공개 폴더 파일은 읽지 않습니다: {path}')


def as_date(v):
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()[:10]
    try:
        return dt.date.fromisoformat(s)
    except ValueError:
        return None


def read_sheet(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []
    header = [None if h is None else nfc(h).strip() for h in rows[0]]
    while header and header[-1] is None:
        header.pop()
    data = []
    for r in rows[1:]:
        r = list(r[:len(header)]) + [None] * (len(header) - len(r))
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
            continue
        data.append({h: (nfc(v) if isinstance(v, str) else v) for h, v in zip(header, r)})
    return header, data


def load_result(path):
    """결과 엑셀을 읽고 규격 1.2 점검을 한다. 시트별 행 목록을 돌려준다."""
    import openpyxl
    refuse_private(path)
    real = resolve(path)
    if not os.path.exists(real):
        raise Stop(f'결과 엑셀이 없습니다: {path}')
    m = re.fullmatch(r'퇴직위험_결과_(\d{6})\.xlsx', nfc(os.path.basename(real)))
    if not m:
        raise Stop(f'결과 엑셀 이름이 규격(퇴직위험_결과_YYYYMM.xlsx)과 다릅니다: {os.path.basename(real)}')
    yyyymm = m.group(1)
    wb = openpyxl.load_workbook(real, read_only=True, data_only=True)
    names = {nfc(n): n for n in wb.sheetnames}
    problems, pii, sheets = [], [], {}
    for s in REQUIRED_SHEETS + OPTIONAL_SHEETS:
        if s not in names:
            if s in REQUIRED_SHEETS:
                problems.append(f"필수 시트 '{s}' 없음")
            continue
        header, rows = read_sheet(wb[names[s]])
        pii += [f'{s}.{h}' for h in header if h and nfc(h).lower() in PII_HEADERS]
        if s == EVIDENCE:
            if not header or header[0] != '익명 코드':
                problems.append(f"'{s}' 시트 첫 열이 '익명 코드'가 아님 — 파일: {header[:3]}")
        elif header != SPEC[s]:
            problems.append(f"'{s}' 열이 규격과 다름 — 규격: {SPEC[s]} / 파일: {header}")
        sheets[s] = rows
    extra = [n for n in names if n not in SPEC and n != EVIDENCE]
    if extra:
        problems.append(f'규격에 없는 시트: {extra}')
    if pii:
        raise Stop(f'결과 엑셀에 식별 정보 열이 있습니다: {pii}')
    if problems:
        raise Stop(f'규격 {SPEC_VERSION}와 다른 시트·열: ' + ' · '.join(problems)
                   + ' (hr-risk 규격이 바뀌었으면 make-dashboard도 함께 고쳐야 함)')
    if '검증' in sheets:
        bad = sorted({str(r['구분']) for r in sheets['검증'] if r['구분'] not in VALIDATION_KINDS})
        if bad:
            raise Stop(f"규격 {SPEC_VERSION}와 다른 시트·열: '검증' 시트의 구분 값 {bad} "
                       f"(규격: {'/'.join(VALIDATION_KINDS)})")
    bad_grade = sorted({str(r['등급']) for r in sheets['직원별 위험']
                        if r['등급'] not in ('상', '중', '하') and str(r['등급'] or '').strip() != ''})
    if bad_grade:
        raise Stop(f"'직원별 위험' 시트의 등급 값 {bad_grade}은 규격에 없습니다 (상·중·하 또는 빈칸)")
    if sheets.get(EVIDENCE):
        inds = {r['항목'] for r in sheets['산정 기준'] if r['구분'] == '지표'}
        unknown = [k for k in sheets[EVIDENCE][0] if k != '익명 코드' and k not in inds]
        codes_e = [r['익명 코드'] for r in sheets[EVIDENCE]]
        codes_w = [r['익명 코드'] for r in sheets['직원별 위험']]
        if unknown or sorted(codes_e) != sorted(codes_w):
            raise Stop(f"'근거 점수' 시트가 규격 {SPEC_VERSION}와 다름 — 산정 기준에 없는 지표 {unknown}, "
                       f"직원별 위험과 익명 코드 일치 {sorted(codes_e) == sorted(codes_w)}")
    summary = {r['항목']: r['내용'] for r in sheets['요약']}
    missing = [k for k in SUMMARY_ITEMS if k not in summary]
    if missing:
        raise Stop(f"규격 {SPEC_VERSION}와 다른 시트·열: '요약' 시트에 항목 {missing} 없음")
    asof = as_date(summary['기준일'])
    if asof is None:
        raise Stop(f"'요약' 시트의 기준일을 읽을 수 없습니다: {summary['기준일']}")
    if asof.strftime('%Y%m') != yyyymm:
        raise Stop(f'파일 이름과 기준일이 맞지 않습니다 (파일 이름 {yyyymm}, 기준일 {asof.isoformat()})')
    return {'path': real, 'yyyymm': yyyymm, 'asof': asof, 'sheets': sheets, 'summary': summary}


def check_raw(path, asof):
    """원본의 기준일이 하나이고 결과 엑셀 기준일과 같은지 확인한다. 실제 경로를 돌려준다."""
    import openpyxl
    refuse_private(path)
    real = resolve(path)
    if not os.path.exists(real):
        raise Stop(f'원본 인사 데이터가 없습니다: {path}')
    wb = openpyxl.load_workbook(real, read_only=True)
    names = {nfc(n): n for n in wb.sheetnames}
    miss = []
    for s, cols in RAW_COLUMNS.items():
        if s not in names:
            miss.append(f"시트 '{s}'")
            continue
        header = [nfc(h) if h is not None else None for h in next(wb[names[s]].iter_rows(values_only=True))]
        miss += [f'{s}.{c}' for c in cols if c not in header]
    if miss:
        raise Stop(f'원본 인사 데이터에 필요한 시트·열이 없습니다: {miss}')
    ws = wb[names['v_employees_current']]
    rows = ws.iter_rows(values_only=True)
    header = [nfc(h) if h is not None else None for h in next(rows)]
    i = header.index('as_of')
    found = {as_date(r[i]) for r in rows if r and r[i] is not None}
    found.discard(None)
    if len(found) != 1:
        raise Stop(f"원본 기준일이 하나가 아닙니다: {sorted(d.isoformat() for d in found)}")
    raw_asof = found.pop()
    if raw_asof != asof:
        raise Stop(f'결과 엑셀 기준일 {asof.isoformat()}, 원본 기준일 {raw_asof.isoformat()} — 같은 달 원본을 넣어 주세요')
    return real


def main():
    ap = argparse.ArgumentParser(description='make-dashboard 입력 점검 (규격 1.2, 기준일 대조)')
    ap.add_argument('--result', required=True, help='퇴직위험_결과_YYYYMM.xlsx')
    ap.add_argument('--raw', help='같은 달 원본 인사 데이터 엑셀 (없어도 됨)')
    a = ap.parse_args()
    try:
        res = load_result(a.result)
        print(f"통과: 결과 엑셀 규격 {SPEC_VERSION} · 기준일 {res['asof'].isoformat()} · 직원 {len(res['sheets']['직원별 위험'])}명")
        if a.raw:
            check_raw(a.raw, res['asof'])
            print('통과: 원본 기준일이 결과 엑셀과 같음')
        else:
            print('원본 미제공 — 기준일 대조를 하지 못함 (대시보드는 만들 수 있음)')
    except Stop as e:
        print(f'멈춤: {e}', file=sys.stderr)
        sys.exit(2)


if __name__ == '__main__':
    main()
