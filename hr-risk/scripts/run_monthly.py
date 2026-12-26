"""[매월 실행] — 기본 기준(references/baseline_v1.json)의 고정 가중치·기준점으로 점수·등급을 매겨 결과 엑셀을 만든다.

사용법 (작업 폴더에서):
  python3 <스킬 폴더>/scripts/run_monthly.py "입력/<원본>.xlsx"
옵션:
  --baseline  기준 파일 (기본: 스킬 폴더 references/baseline_v1.json)
  --out-dir   결과 폴더 (기본: 출력)      --private-dir  대조표·비밀 값 폴더 (기본: 비공개)
  --force     같은 달 결과 파일(결과 엑셀·대조표)이 이미 있을 때 덮어쓴다. 없으면 덮어쓰지 않고 멈춘다
  --init-secret  익명 코드 비밀 값 파일을 처음 한 번 만든다. 파일이 없을 때 이 옵션이 없으면 멈춘다

- 지표 계산은 build_baseline.py와 같은 코드를 그대로 불러 쓴다 (정의가 어긋나지 않도록)
- 가중치·기준점은 바꾸지 않는다
- 결과: <out-dir>/퇴직위험_결과_YYYYMM.xlsx (식별 정보 없음), <private-dir>/대조표_YYYYMM.csv
- 같은 달 결과가 이미 있으면 아무것도 쓰지 않고 멈춘다 (덮어쓰기는 --force로만)
- 비밀 값 파일(<private-dir>/익명코드_비밀값.txt)이 없으면 멈춘다. 새로 만드는 것은 처음 한 번, --init-secret일 때만
  (비밀 값이 바뀌면 모든 익명 코드가 바뀌어 지난달 결과·면담 기록과 이어지지 않는다)
- 한글 폴더·파일 이름은 NFC/NFD 차이를 무시하고 찾는다 (nfc_path.py)
- 기준 파일에 한계 문구(limitation)가 없거나 비어 있으면 계산 전에 멈춘다 ([기준 만들기] 6번에서 사람이 적는 항목)
- 끝나면 결과 안내(3줄 요약, 등급별 인원, 파일 경로, 데이터 점검 경고, 기준 버전·한계)를 출력한다
"""
import os, sys, glob, json, hmac, hashlib, base64, secrets, argparse, unicodedata as u
sys.dont_write_bytecode = True  # 스킬 폴더에 __pycache__를 만들지 않음 (플러그인 설치 폴더는 읽기 전용일 수 있음)
import numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SK = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(SK, 'scripts'))
from nfc_path import resolve, ensure_dir, nfc
ap = argparse.ArgumentParser()
ap.add_argument('src'); ap.add_argument('--baseline', default=os.path.join(SK, 'references', 'baseline_v1.json'))
ap.add_argument('--out-dir', default='출력'); ap.add_argument('--private-dir', default='비공개')
ap.add_argument('--force', action='store_true', help='같은 달 결과 파일이 있으면 덮어쓴다')
ap.add_argument('--init-secret', action='store_true', help='익명 코드 비밀 값 파일을 처음 한 번 만든다')
A = ap.parse_args()
SRC = resolve(A.src)
if not os.path.exists(SRC): sys.exit(f'파일 없음: {SRC}')
if not os.path.exists(A.baseline): sys.exit(f'기준분포 파일 없음: {A.baseline} — [기준 만들기]부터 해야 합니다')
BL = json.load(open(A.baseline))
if not str(BL.get('limitation') or '').strip():
    sys.exit(f"기준 파일에 한계 문구(limitation)가 없습니다: {nfc(A.baseline)}\n"
             "  [기준 만들기] 6번: 검증 결과를 보고 한계 문구를 기준 파일에 직접 적은 뒤 다시 실행하세요.\n"
             "  결과 엑셀의 요약·산정 기준 시트에 이 문구가 들어가므로, 없으면 결과를 만들지 않습니다.")
LOW_COV = 0.5   # 데이터 충족률이 이보다 낮으면 '데이터 부족' 표시

SECRET_WARN = ('경고: 비밀 값이 바뀌면 모든 익명 코드가 바뀝니다. 지난달 결과·면담 기록·대조표와 이어지지 않습니다.\n'
               '  비밀 값 파일을 옮겼거나 잃어버렸다면 백업에서 되살리세요. 정말 처음 실행이면 --init-secret을 붙여 한 번만 만드세요.')
# 지표 계산은 기준 만들기와 같은 코드를 그대로 쓴다 (정의가 어긋나지 않도록)
code = open(os.path.join(SK, 'scripts', 'build_baseline.py')).read().splitlines()
def seg(start, stop):
    i = next(n for n, l in enumerate(code) if l.startswith(start)); j = next(n for n, l in enumerate(code) if n > i and l.startswith(stop))
    return '\n'.join(code[i:j])
x = pd.read_excel(SRC, sheet_name=None, dtype={'employee_id': str})
_e = x.get(next((k for k in x if u.normalize('NFC', k) == 'v_employees_current'), ''))
if _e is None: sys.exit('필수 시트 없음: v_employees_current')
_miss = [c for c in ['employee_id', 'as_of', 'employment_status', 'division_name', 'org_unit_name', 'grade_level', 'tenure_years'] if c not in _e]
if _miss: sys.exit(f'필수 열 없음 (v_employees_current): {_miss}')
if _e['as_of'].nunique() != 1: sys.exit(f"기준일이 둘 이상: {_e['as_of'].value_counts().to_dict()}")
x = {u.normalize('NFC', k): v for k, v in x.items()}
if 'grade_title' not in x['v_employees_current']:  # 직급 이름이 없으면 직급 번호로 표시
    x['v_employees_current']['grade_title'] = 'L' + x['v_employees_current']['grade_level'].astype(str)

# ---------- 없어도 되는 시트: 없으면 그 시트의 지표만 '값 없음'으로 두고 계산한다 (0이나 다른 값으로 메우지 않음)
# 지표 계산 코드가 그대로 돌도록 사번이 빈 자리 행 하나를 넣었다가, 계산이 끝나면 뺀다. 이 행은 어느 직원의 값도 되지 않는다.
OPT = {  # 시트: 지표 계산에 쓰는 열
    'v_attendance_monthly': ['employee_id', 'pay_month', 'overtime_hours', 'late_count', 'absent_days'],
    'hr_performance_reviews': ['employee_id', 'final_rating', 'self_score', 'finalized_at'],
    'hr_compensation_history': ['employee_id', 'effective_from', 'base_annual_krw10k', 'band_min_krw10k', 'band_max_krw10k', 'change_pct', 'change_reason'],
    'hr_promotion_reviews': ['employee_id', 'decided_at', 'result'],
    'hr_personnel_actions': ['effective_date'],
    'hr_training_enrollments': ['employee_id', 'completed_at', 'hours'],
    'hr_surveys': ['survey_id', 'closed_at'],
    'hr_survey_questions': ['question_id', 'survey_id', 'dimension'],
    'hr_survey_answers': ['employee_id', 'question_id', 'value'],
    'hr_survey_responses': ['survey_id', 'employee_id', 'status'],
}
_bad = {s: [c for c in cols if c not in x[s]] for s, cols in OPT.items() if s in x}
_bad = {s: c for s, c in _bad.items() if c}
if _bad: sys.exit('시트는 있는데 필요한 열이 없음:\n' + '\n'.join(f'  - {s}: {c}' for s, c in _bad.items()))
MISSING = [s for s in OPT if s not in x]
_d = str(pd.Timestamp(_e['as_of'].iloc[0]).date())
_dims = ['보상 인식', '추천의향', '성장', '몰입', '워라밸']
_blank = {
    'v_attendance_monthly': [('', _d[:7], np.nan, np.nan, np.nan)],
    'hr_performance_reviews': [('', 'B', np.nan, _d)],
    'hr_compensation_history': [('', _d, np.nan, np.nan, np.nan, np.nan, '')],
    'hr_promotion_reviews': [('', _d, '')],
    'hr_personnel_actions': [(_d,)],
    'hr_training_enrollments': [('', _d, 0.0)],
    'hr_surveys': [('없음', _d)],
    'hr_survey_questions': [(f'없음{k}', '없음', d) for k, d in enumerate(_dims)],
    'hr_survey_answers': [('', f'없음{k}', 0.0) for k in range(len(_dims))],
    'hr_survey_responses': [('없음', '', '')],
}
_fill = set(MISSING)
_sv = {'hr_surveys', 'hr_survey_questions', 'hr_survey_answers'}  # 셋이 다 있어야 설문 점수를 계산할 수 있다
if _fill & _sv: _fill |= _sv
for s in _fill: x[s] = pd.DataFrame(_blank[s], columns=OPT[s])
exec(seg("x = {u.normalize", "lab = x["))
for s in _fill: del x[s]
# 기록이 없으면 0으로 세는 지표: 시트가 없을 때는 0이 아니라 '값 없음'이다 (교육 0시간 = 위험으로 잘못 잡히지 않도록)
if 'hr_training_enrollments' in MISSING: F['train_h'] = np.nan
if 'hr_promotion_reviews' in MISSING: F['promo_hold'] = np.nan
if MISSING: chk = [(a_, b_) for a_, b_ in chk if not any(s in a_ for s in MISSING)]
if _fill & _sv: chk = [(a_, b_) for a_, b_ in chk if '미응답' not in a_]
exec(seg("def auc(", "MIN_AUC")); exec(seg("GRID =", "spec = decide")); exec(seg("def wilson(", "val_in ="))

# ---------- 입력 확인
need = ['employee_id', 'as_of', 'employment_status', 'division_name', 'org_unit_name', 'grade_level', 'tenure_years']
if 'v_employees_current' not in x: sys.exit('필수 시트 없음: v_employees_current')
miss_cols = [c for c in need if c not in x['v_employees_current']]
if miss_cols: sys.exit(f'필수 열 없음: {miss_cols}')
if len(asofs) != 1: sys.exit(f'기준일이 둘 이상: {list(asofs)}')
TAG = asof.strftime('%Y%m')

# ---------- 쓰기 전 확인: 덮어쓰기, 비밀 값 (문제가 있으면 아무것도 쓰지 않고 멈춘다)
OUT = resolve(os.path.join(A.out_dir, f'퇴직위험_결과_{TAG}.xlsx'))
MAP = resolve(os.path.join(A.private_dir, f'대조표_{TAG}.csv'))
_exist = [nfc(p) for p in (OUT, MAP) if os.path.exists(p)]
if _exist and not A.force:
    sys.exit('같은 달 결과 파일이 이미 있습니다 — 덮어쓰지 않고 멈춥니다:\n' + '\n'.join(f'  - {p}' for p in _exist)
             + '\n덮어쓰려면 --force를 붙여 다시 실행하세요.')
kf = resolve(os.path.join(A.private_dir, '익명코드_비밀값.txt'))
if A.init_secret:
    if os.path.exists(kf):
        sys.exit(f'비밀 값 파일이 이미 있습니다: {nfc(kf)}\n--init-secret은 처음 한 번만 씁니다. 옵션을 빼고 다시 실행하세요.\n' + SECRET_WARN)
    _old = [p for p in glob.glob(os.path.join(resolve(A.private_dir), '*')) if u.normalize('NFC', os.path.basename(p)).startswith('대조표_')]
    if _old:
        sys.exit(f'비밀 값 파일이 없는데 지난 대조표가 {len(_old)}개 있습니다 — 처음 실행이 아닙니다. 새로 만들지 않고 멈춥니다.\n' + SECRET_WARN)
elif not os.path.exists(kf):
    sys.exit(f'비밀 값 파일 없음: {nfc(kf)}\n' + SECRET_WARN)

# ---------- 점수 (기본 기준 v1: 가중치·분포·기준점 고정)
spec = [i for i in BL['indicators'] if i['weight'] > 0]
dist = {i['key']: i['quantiles'] for i in spec}
sc, cov = score(F, spec, dist)
HI, MID = BL['cutpoints']['상_이상'], BL['cutpoints']['중_이상']
if sc.notna().sum() == 0:
    sys.exit('점수를 계산할 수 있는 지표가 하나도 없습니다 — 결과를 만들지 않고 멈춥니다.\n  없는 시트: ' + (', '.join(MISSING) or '없음 (시트는 있으나 값이 비어 있음)'))
T = tiers(sc, HI, MID).where(sc.notna(), '')  # 쓸 수 있는 지표가 하나도 없는 직원은 등급을 지어내지 않고 빈칸(미분류)으로 둔다
pct = (sc.rank(pct=True) * 100).round(1)
R = pd.DataFrame({i['key']: risk(F[i['key']], dist[i['key']], i['direction'], i['zero_is_safe']) for i in spec})
W = pd.Series({i['key']: i['weight'] for i in spec})
NAME = {i['key']: i['name'] for i in BL['indicators']}
CAT = {'rating_drop': '성장', 'self_gap': '성장', 'train_h': '성장', 'promo_hold': '성장',
       'sv_comp': '몰입', 'sv_enps': '몰입', 'sv_growth': '몰입', 'sv_engage': '몰입', 'sv_wlb': '몰입', 'sv_nonresp': '몰입',
       'last_raise': '보상', 'band_pos': '보상', 'months_since_raise': '보상', 'overtime_3m': '업무량', 'overtime_inc': '업무량'}
ACT_EMP = {'성장': '성장 기회·경력 면담', '몰입': '1:1 면담', '보상': '처우 점검 대상에 올림', '업무량': '업무량·당직 배분 조정'}
ACT_ORG = {'성장': '교육 예산·승진 기준 공유', '몰입': '팀 단위 조직문화 진단', '보상': '밴드 위치 일괄 점검', '업무량': '팀 인력·업무 재배분 검토'}
ACT_TIER = {'상': '이번 달 안에 면담', '중': '분기 안에 점검', '하': '정기 관리'}
REASON_MIN = 0.75  # 전사(기준 분포) 상위 25% 안에 드는 지표만 사유로 표기
def band_txt(k, r):
    top = (1 - r) * 100; b = 10 if top <= 10 else 20 if top <= 20 else 25
    d = next(i['direction'] for i in spec if i['key'] == k)
    return f"{NAME[k]} {'하위' if d == -1 else '상위'} {b}% 이내"
reasons, cats = {}, {}
for i in F.index:
    c = (R.loc[i] * W).where(R.loc[i] >= REASON_MIN).dropna().sort_values(ascending=False).index[:3]
    reasons[i] = ' · '.join(band_txt(k, R.at[i, k]) for k in c)
    cats[i] = list(dict.fromkeys(CAT[k] for k in c))
e = x['v_employees_current'].set_index('employee_id')
cdays = (pd.to_datetime(e.contract_end_date, errors='coerce') - asof).dt.days if 'contract_end_date' in e else pd.Series(np.nan, index=e.index)
def act(i):
    a = [ACT_TIER.get(T[i], '데이터 확인')] + [ACT_EMP[c] for c in cats[i]]
    if 0 <= cdays.get(i, np.nan) <= 90: a.append('재계약 여부 사전 확인(계약 만료 90일 이내)')
    return ' · '.join(dict.fromkeys(a))

# ---------- 익명 코드 (사번 + 비밀 값, 매달 같은 코드)
priv = ensure_dir(A.private_dir)
if A.init_secret:  # 위에서 처음 실행인지 확인함
    kf = os.path.join(priv, '익명코드_비밀값.txt')
    open(kf, 'w').write(secrets.token_hex(32))
    print(f'비밀 값 파일을 새로 만들었습니다: {nfc(kf)} — 별도로 백업하세요. 바꾸면 모든 익명 코드가 바뀝니다.')
key = open(kf).read().strip().encode()
code_of = {i: 'E-' + base64.b32encode(hmac.new(key, i.encode(), hashlib.sha256).digest()).decode()[:4] for i in F.index}
assert len(set(code_of.values())) == len(code_of), '익명 코드 충돌'

# ---------- k=5 일반화 (본부·팀·직급)
g = pd.DataFrame({'본부': e.division_name, '팀': e.org_unit_name, '직급': e.grade_title}).reindex(F.index)
lvl = pd.to_numeric(e.grade_level).reindex(F.index)
grp = lambda d: d.groupby(['본부', '팀', '직급'])['본부'].transform('size')
gen = pd.Series(0, index=F.index)
m = grp(g) < 5; g.loc[m, '직급'] = lvl[m].map(lambda v: 'L1~2' if v <= 2 else 'L3~4' if v <= 4 else 'L5~6'); gen[m] = 1
m = grp(g) < 5; g.loc[m, '팀'] = '비공개'; gen[m] = 2
m = grp(g) < 5; g.loc[m, '직급'] = '비공개'; gen[m] = 3
tb = pd.cut(F.tenure, [0, 1, 3, 7, 100], right=False, labels=['1년 미만', '1~3년', '3~7년', '7년+']).astype(str)

emp = pd.DataFrame({'익명 코드': pd.Series(code_of), '등급': T, '데이터 부족': np.where(cov < LOW_COV, '데이터 부족', ''), '점수': sc, '전사 백분위': pct, '전월 등급': '',
    '본부': g['본부'], '팀': g['팀'], '직급': g['직급'], '근속 구간': tb, '주요 사유': pd.Series(reasons),
    '권고 행동': [act(i) for i in F.index], '데이터 충족률': cov.round(2), '기준 버전': BL['label']}).sort_values('점수', ascending=False)

# ---------- 근거 점수 (규격 1.3): 지표별 위험도 0~1을 0~5점으로. 값이 없는 지표는 빈칸 (0으로 채우지 않음)
evid = pd.DataFrame({'익명 코드': pd.Series(code_of)})
for i in spec:
    evid[NAME[i['key']]] = (R[i['key']] * 5).round(2)
evid = evid.reindex(emp.index)

# ---------- 조직별
rows = []
gap_all = R.mean()
for lvl_name, keys in (('본부', ['division_name']), ('팀', ['division_name', 'org_unit_name'])):
    for k, idx in e.reindex(F.index).groupby(keys).groups.items():
        k = k if isinstance(k, tuple) else (k,); n = len(idx); t = T[idx]
        hi = int((t == '상').sum()); ratio = hi / n
        if n < 5:
            tier, fac, a = '-', '', ''
        else:
            tier = '상' if ratio >= 0.25 else '중' if ratio >= 0.10 else '하'  # 조직 등급 규칙: 5명 이상, 상 비율 25%↑ 상, 10%↑ 중
            gap = ((R.loc[idx].mean() - gap_all) * W).sort_values(ascending=False)
            top = [c for c in gap.index[:2] if gap[c] > 0]
            fac = ', '.join(NAME[c] for c in top) or '두드러진 요인 없음'
            a = ' · '.join(dict.fromkeys(ACT_ORG[CAT[c]] for c in top)) or '정기 관리'
        rows.append({'조직 단위': lvl_name, '본부': k[0], '팀': k[1] if len(k) > 1 else '', '인원': n, '상': hi,
                     '중': int((t == '중').sum()), '하': int((t == '하').sum()), '상 비율': round(ratio, 3),
                     '조직 등급': tier, '두드러진 요인': fac, '권고 행동': a})
org = pd.DataFrame(rows)
org['_o'] = org['조직 단위'].map({'본부': 0, '팀': 1}); org['_t'] = org['조직 등급'].map({'상': 0, '중': 1, '하': 2, '-': 3})
org = org.sort_values(['_o', '_t', '상 비율'], ascending=[True, True, False]).drop(columns=['_o', '_t'])

# ---------- 데이터 점검
dc = []
dc.append(('시트·열 존재', 'v_employees_current', 0, '필수 열 7개 모두 있음'))
dc.append(('행 수', 'v_employees_current', len(e), f'기준일 {asof.date()} 재직자 (휴직 {int((e.employment_status=="휴직").sum())}명 포함)'))
for s_ in MISSING:
    dc.append(('시트·열 존재', s_, 1, '시트 없음 → 이 시트의 지표를 빼고 계산'))
for a_, b_ in chk:
    if a_.startswith('기준일 이후 제외'):
        s_ = a_.split(': ')[1]; dc.append(('기준일 이후 제외', s_, b_, f'기준일 이후 기록 {b_}건 제외'))
    elif '중복' in a_:
        dc.append(('키 중복', a_.split('(')[1].rstrip(')') if '(' in a_ else 'v_attendance_monthly', b_, a_))
    elif '미응답' in a_:
        dc.append(('빠진 값', 'hr_survey_responses', b_, a_ + ' → 설문 지표 없이 계산'))
for i in spec:
    n_ = int(F[i['key']].isna().sum())
    if n_: dc.append(('빠진 값', '지표', n_, f"{i['name']} 값 없음 {n_}명"))
dc.append(('빠진 값', '전체', int((cov < LOW_COV).sum()), "데이터 충족률 0.5 미만 직원 수 ('데이터 부족' 표시)"))
ids_all = set(e.index)
for s_ in ['hr_employees', 'hr_compensation_history', 'hr_performance_reviews', 'v_attendance_monthly', 'hr_survey_responses', 'hr_training_enrollments']:
    if s_ in x:
        extra = set(x[s_].employee_id.astype(str)) - ids_all; lack = ids_all - set(x[s_].employee_id.astype(str))
        dc.append(('사번 불일치', s_, len(extra) + len(lack), f'현황에 없는 사번 {len(extra)} · 기록 없는 재직자 {len(lack)}'))
dchk = pd.DataFrame(dc, columns=['점검 항목', '시트', '건수', '내용'])

# ---------- 산정 기준
sb = []
for i in BL['indicators']:
    w_ = i['weight']; d_ = '높을수록 위험' if i['direction'] == 1 else '낮을수록 위험'
    sb.append(('지표', i['name'], w_, d_ + (' · 사용' if w_ > 0 else f" · 가중치 0(관계 약함, AUC {i['auc_in_direction']})")))
for i in BL.get('excluded_from_score', []): sb.append(('지표', i['name'], 0, i['note'] + ' (나이와 상관 0.72)'))
sb += [('기준', '기준 버전', BL['label'], f"{BL['status']} · 기준일 {BL['as_of']}"),
       ('기준', '상 기준점', HI, '점수 이상이면 상 (기준 시점 상위 15%)'), ('기준', '중 기준점', MID, '점수 이상이면 중 (기준 시점 상위 40%)'),
       ('기준', '가중치 방식', '사람 승인 (2026-12-11)', 'AUC 0.55 미만 0, 이상은 (AUC−0.5)에 비례, 합 100'),
       ('기준', '조직 등급', '5명 이상 조직만', '상 비율 25% 이상 = 상, 10% 이상 = 중, 나머지 = 하 (5명 미만은 "-")'),
       ('기준', '데이터 부족 표시', LOW_COV, '데이터 충족률 0.5 미만이면 등급 옆에 "데이터 부족" 표시'),
       ('기준', '주요 사유 표기', REASON_MIN, '기준 분포 상위 25% 안에 드는 지표만, 영향 큰 순 최대 3개, 구간으로 표기'),
       ('제외 정보', '점수에 쓰지 않는 정보', '', '성별, 나이·생년, 혼인, 국적, 거주지, 학력, 병가, 휴직, 나이를 대신하는 지표(근속 연수)'),
       ('한계', '위험 순위', '', '점수는 퇴사 확률이 아니라 위험 순위입니다.'),
       ('한계', '기준 v1 구분력', 0.562, BL['limitation']),
       ('한계', '검증 시점', '', '퇴사 결과가 있는 과거 기준일이 하나뿐이고 합성 데이터로 정한 기준이라 검증은 잠정'),
       ('한계', '사용 제한', '', '개인 판단·평가·불이익 근거로 쓰면 안 됨')]
sbd = pd.DataFrame(sb, columns=['구분', '항목', '값', '설명'])

# ---------- 검증 (퇴사라벨이 있을 때만)
val = None
if '퇴사라벨' in x:
    lab = x['퇴사라벨'].set_index('employee_id').reindex(F.index)
    y90 = lab['left'].astype(int); y180v = ((lab.left_type == '자발적') & (lab.left_any_180d == 1)).astype(int); y180 = lab.left_any_180d.astype(int)
    tv = table(T, y90, y180v, y180); vr = []
    for _, r in tv.iterrows():
        vr.append({'구분': '전체' if r['등급'] == '전체' else '등급별', '등급': '' if r['등급'] == '전체' else r['등급'], '인원': r['인원'],
                   '90일 자발 퇴사 인원': r['자발90_인원'], '90일 자발 퇴사율': round(r['자발90'], 3), '신뢰구간 하한': round(r['CI하한'], 3),
                   '신뢰구간 상한': round(r['CI상한'], 3), '180일 자발 퇴사율': round(r['자발180'], 3), '180일 전체 퇴사율': round(r['전체180'], 3),
                   '메모': '잠정 · 기준을 만든 데이터와 같은 데이터라 실제보다 좋게 나옴' if r['등급'] == '전체' else ''})
    a_in = auc(sc, y90)
    vr.append({'구분': 'AUC', '메모': f"같은 데이터 AUC {a_in:.2f} · 5겹 교차검증 AUC {BL['validation']['auc_cross_validated']:.2f} (잠정)"})
    cv = {r['등급']: r['자발90'] for r in BL['validation']['cross_validated_5fold']}
    vr.append({'구분': '교차검증', '메모': f"5겹 교차검증 90일 자발 퇴사율 상 {cv['상']:.0%} / 중 {cv['중']:.0%} / 하 {cv['하']:.0%} — 중과 하가 갈리지 않음 (잠정)"})
    fp = int(((T == '상') & (y90 == 0)).sum()); fn = int(((T == '하') & (y90 == 1)).sum())
    vr.append({'구분': '반례', '메모': f'상인데 90일 안에 남은 사람 {fp}명 · 하인데 90일 안에 자발 퇴사 {fn}명'})
    val = pd.DataFrame(vr)

# ---------- 요약
n = len(T); cnt = T.value_counts()
hot = org[(org['조직 단위'] == '팀') & (org['조직 등급'] == '상')]
hot_txt = ', '.join(f"{r.본부} {r.팀}(상 {r.상}/{r.인원}명)" for r in hot.itertuples()) or '조직 등급 상인 팀 없음'
hc = pd.Series([c for i in T[T == '상'].index for c in cats[i]]).value_counts()
hc_txt = ', '.join(f'{k} {v}명' for k, v in hc.items()) or '없음'
noreason = int(sum(1 for i in T[T == '상'].index if not cats[i]))
ce = int(((cdays >= 0) & (cdays <= 90)).sum())
uncl_txt = f" · 미분류 {cnt.get('', 0)}명" if cnt.get('', 0) else ''
low_hi = int(((T == '상') & (cov < LOW_COV)).sum()); low_all = int((cov < LOW_COV).sum())
s1 = f"{n}명 중 상 {cnt.get('상',0)}명({cnt.get('상',0)/n:.0%}) · 중 {cnt.get('중',0)}명 · 하 {cnt.get('하',0)}명{uncl_txt}입니다 ({BL['label']}). 상 {cnt.get('상',0)}명 중 {low_hi}명은 '데이터 부족'(충족률 0.5 미만)입니다. 점수는 퇴사 확률이 아니라 위험 순위입니다."
s2 = f"주의 조직은 {hot_txt}이고, 상 등급의 주된 사유는 {hc_txt}입니다."
s3 = f"기준 v1은 구분력이 약해(교차검증 AUC 0.56) 상 등급은 면담 우선순위 참고로만 쓰고, 계약 만료 90일 이내 {ce}명은 점수와 별개로 재계약 여부를 확인하세요."
summ = pd.DataFrame([('요약 1', s1), ('요약 2', s2), ('요약 3', s3),
    ('예측 질문', '기준일에 재직 중인 직원이 기준일 다음 날부터 90일 안에 자발적으로 퇴사하는가?'),
    ('기준일', str(asof.date())), ('기준 버전', BL['label']),
    ('상 인원', int(cnt.get('상', 0))), ('중 인원', int(cnt.get('중', 0))), ('하 인원', int(cnt.get('하', 0))),
    ('전월 대비', '전월 결과 없음'), ('주의 조직', hot_txt), ('주요 사유 분포', f'상 등급 {cnt.get("상",0)}명 기준: {hc_txt}' + (f' · 사유 표기 기준을 넘는 지표가 없는 사람 {noreason}명' if noreason else '')),
    ('권고 행동', f"상 {cnt.get('상',0)}명 이번 달 안에 면담 · 중 {cnt.get('중',0)}명 분기 안에 점검 · 하 {cnt.get('하',0)}명 정기 관리 · 계약 만료 90일 이내 {ce}명 재계약 여부 확인"),
    ('안내', '점수는 퇴사 확률이 아니라 위험 순위입니다. ' + BL['limitation'])], columns=['항목', '내용'])

# ---------- 엑셀 (1행 = 열 이름, 제목·병합 없음)
ensure_dir(A.out_dir)  # OUT은 위 '쓰기 전 확인'에서 정함 (기존 파일이 있으면 --force일 때만 여기까지 옴)
wb = Workbook(); wb.remove(wb.active)
FILL = {'상': 'F8D7DA', '중': 'FFF3CD', '하': 'E2F0E6'}
for name, df, wid in [('요약', summ, {'항목': 14, '내용': 110}), ('직원별 위험', emp, {'주요 사유': 60, '권고 행동': 45, '본부': 13, '팀': 12, '기준 버전': 18}),
                      ('조직별 위험', org, {'두드러진 요인': 45, '권고 행동': 40, '본부': 13, '팀': 12}), ('데이터 점검', dchk, {'시트': 28, '내용': 60, '점검 항목': 16}),
                      ('산정 기준', sbd, {'항목': 30, '값': 22, '설명': 90})] + ([('검증', val, {'메모': 80})] if val is not None else []) + [('근거 점수', evid, {'익명 코드': 11})]:
    ws = wb.create_sheet(name); ws.append(list(df.columns))
    for r in df.itertuples(index=False): ws.append([None if (isinstance(v, float) and np.isnan(v)) else v for v in r])
    for j, c in enumerate(df.columns, 1):
        ws.cell(1, j).font = Font(bold=True); ws.column_dimensions[get_column_letter(j)].width = wid.get(c, 11)
        if c in ('등급', '조직 등급'):
            for rr in range(2, ws.max_row + 1):
                v = ws.cell(rr, j).value
                if v in FILL: ws.cell(rr, j).fill = PatternFill('solid', fgColor=FILL[v])
    ws.freeze_panes = 'A2'
    if name == '요약':
        for rr in range(2, ws.max_row + 1): ws.cell(rr, 2).alignment = Alignment(wrap_text=True, vertical='top')
wb.save(OUT)

# ---------- 대조표 (별도 보관)
pd.DataFrame({'익명 코드': pd.Series(code_of), '사번': list(code_of.keys())}).to_csv(MAP, index=False, encoding='utf-8-sig')

warn = dchk[(dchk['건수'] > 0) & (~dchk['점검 항목'].isin(['행 수']))]
print('== 결과 안내')
print('[3줄 요약]'); [print(f'{k}. {t}') for k, t in enumerate([s1, s2, s3], 1)]
print(f"[등급별 인원] 상 {cnt.get('상',0)} / 중 {cnt.get('중',0)} / 하 {cnt.get('하',0)}{uncl_txt} · 데이터 부족 {low_all}명 (그중 상 {low_hi}명)")
print(f'[결과 파일] {nfc(OUT)}  ·  대조표: {nfc(MAP)} (별도 보관)' + (' — 기존 파일을 덮어씀(--force)' if _exist else ''))
if MISSING: print(f"[없는 시트] {', '.join(MISSING)} — 이 시트의 지표를 빼고 계산했습니다. 지표가 모두 있는 달의 결과와 그대로 비교할 수 없습니다.")
print(f'[데이터 점검 경고] {len(warn)}건 (전체는 결과 엑셀 \'데이터 점검\' 시트)'); [print(f'- {r.시트}: {r.내용}') for r in warn.head(5).itertuples()]
print(f"[기준] {BL['label']} (상 {HI}점 이상, 중 {MID}점 이상) · 점수는 퇴사 확률이 아니라 위험 순위입니다.")
print(f"[기준 한계] {BL.get('limitation', '')}")

# ---------- 식별 정보 검사 (결과를 넘기기 전 — 같은 실행 안에서 한다)
import subprocess
_r = subprocess.run([sys.executable, os.path.join(SK, 'scripts', 'check_pii.py'), SRC, OUT], capture_output=True, text=True)
_last = (_r.stdout.strip().splitlines() or [''])[-1]
if _r.returncode == 0:
    print(f'[식별 정보 검사] 통과 — {_last}')
else:
    print(f'[식별 정보 검사] 실패(종료 코드 {_r.returncode}) — 결과를 넘기지 마세요.\n{_r.stdout}{_r.stderr}')
    sys.exit(_r.returncode)
