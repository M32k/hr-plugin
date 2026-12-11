"""[기준 만들기] — 퇴사 결과가 있는 과거 기준일 데이터로 가중치·기준분포·기준점을 정해 기준 파일을 만든다.

사용법:
  python3 <스킬 폴더>/scripts/build_baseline.py <원본.xlsx> --out <스킬 폴더>/references/baseline_v0.json --version v0

- 가중치 방식(사람 승인, 2026-12-11): 가설 지표별 90일 자발 퇴사 AUC(가설 방향)가 0.55 미만이면 0,
  이상이면 (AUC-0.5)에 비례, 합 100.
- 기준점: 기준 시점 점수 상위 15% = 상, 상위 40%까지 = 중 (임시 기준 v0).
- 나이(hr_employees.birth_date)는 공정성 점검에만 쓰고 점수에는 쓰지 않는다.
- 출력 파일에는 사번·이름을 넣지 않는다.
- 이미 있는 기준 파일은 덮어쓰지 않는다 (--force일 때만).
- 한글 폴더·파일 이름은 NFC/NFD 차이를 무시하고 찾는다 (nfc_path.py).
"""
import argparse, json, os, sys, unicodedata as u
sys.dont_write_bytecode = True  # 스킬 폴더에 __pycache__를 만들지 않음 (플러그인 설치 폴더는 읽기 전용일 수 있음)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nfc_path import resolve, ensure_dir, nfc
from datetime import date
import numpy as np, pandas as pd
ap = argparse.ArgumentParser()
ap.add_argument("src"); ap.add_argument("--out", required=True); ap.add_argument("--version", default="v0")
ap.add_argument("--force", action="store_true", help="이미 있는 기준 파일을 덮어쓴다")
ap.add_argument("--exclude", default="", help="점수에서 뺄 지표 키, 쉼표로 구분 (예: tenure)")
ap.add_argument("--status", default="임시", help="기준 상태 (예: 임시, 검토용, 확정)")
ap.add_argument("--label", default=None, help="결과에 표시할 기준 이름 (기본: 임시 기준(버전))")
A = ap.parse_args()
OUT = resolve(A.out)
if os.path.exists(OUT) and not A.force:
    raise SystemExit(f"{nfc(OUT)} 이(가) 이미 있습니다. 기준을 바꾸려면 --version과 --out을 새 버전으로 주세요.")
SRC = resolve(A.src)
if not os.path.exists(SRC):
    raise SystemExit(f"파일 없음: {A.src}")
x = pd.read_excel(SRC, sheet_name=None, dtype={'employee_id': str})
x = {u.normalize('NFC', k): v for k, v in x.items()}
e = x['v_employees_current'].set_index('employee_id')

# ---------- 2단계 데이터 점검
chk = []
asofs = e['as_of'].dropna().unique()
chk.append(('기준일 개수', len(asofs)))
asof = pd.Timestamp(asofs[0])
chk.append(('사번 중복(v_employees_current)', int(e.index.duplicated().sum())))
def cut(name, col):
    d = x[name].copy(); d[col] = pd.to_datetime(d[col]); n = (d[col] > asof).sum()
    chk.append((f'기준일 이후 제외: {name}', int(n))); return d[d[col] <= asof]
pa = cut('hr_personnel_actions', 'effective_date')
pr = cut('hr_performance_reviews', 'finalized_at')
ch = cut('hr_compensation_history', 'effective_from')
pm = cut('hr_promotion_reviews', 'decided_at')
tr = cut('hr_training_enrollments', 'completed_at')
sv = cut('hr_surveys', 'closed_at')
at = x['v_attendance_monthly'].copy(); at['m'] = pd.PeriodIndex(at.pay_month.astype(str), freq='M')
am = asof.to_period('M'); chk.append(('기준일 이후 제외: v_attendance_monthly', int((at.m > am).sum()))); at = at[at.m <= am]
chk.append(('근태 사번+월 중복', int(at.duplicated(['employee_id', 'pay_month']).sum())))
chk.append(('설문 미응답 수(최신 설문)', None))

ids = e.index
F = pd.DataFrame(index=ids)
r3 = at[at.m > am - 3]; p6 = at[(at.m <= am - 3) & (at.m > am - 9)]
F['overtime_3m'] = r3.groupby('employee_id').overtime_hours.mean()
F['overtime_inc'] = F.overtime_3m - p6.groupby('employee_id').overtime_hours.mean()
F['late_3m'] = r3.groupby('employee_id').late_count.mean()
F['absent_3m'] = r3.groupby('employee_id').absent_days.mean()
RM = {'S': 5, 'A': 4, 'B': 3, 'C': 2, 'D': 1}
pr = pr.assign(r=pr.final_rating.map(RM)).sort_values('finalized_at')
last = pr.groupby('employee_id').r.last()
prev = pr.groupby('employee_id').r.apply(lambda s: s.iloc[-2] if len(s) > 1 else np.nan)
F['rating_drop'] = (prev - last).clip(lower=0)
F['self_gap'] = pr.groupby('employee_id').apply(lambda d: d.self_score.iloc[-1] - d.r.iloc[-1], include_groups=False)
F['tenure'] = e.tenure_years
ch = ch.sort_values('effective_from'); cur = ch.groupby('employee_id').last()
F['band_pos'] = ((cur.base_annual_krw10k - cur.band_min_krw10k) / (cur.band_max_krw10k - cur.band_min_krw10k)).clip(0, 1)
rs = ch[ch.change_reason != '입사']
F['last_raise'] = rs.groupby('employee_id').change_pct.last()
F['months_since_raise'] = (asof - rs.groupby('employee_id').effective_from.last()).dt.days / 30.44
F['promo_hold'] = pm[pm.result == '보류'].groupby('employee_id').size().reindex(ids).fillna(0)
F['train_h'] = tr[tr.completed_at > asof - pd.Timedelta(days=365)].groupby('employee_id').hours.sum().reindex(ids).fillna(0)
sid = sv.sort_values('closed_at').survey_id.iloc[-1]
q = x['hr_survey_questions']; a = x['hr_survey_answers'].merge(q[['question_id', 'survey_id', 'dimension']], on='question_id')
pv = a[a.survey_id == sid].pivot_table(index='employee_id', columns='dimension', values='value')
for k, d in [('sv_comp', '보상 인식'), ('sv_enps', '추천의향'), ('sv_growth', '성장'), ('sv_engage', '몰입'), ('sv_wlb', '워라밸')]:
    F[k] = pv[d]
resp = x['hr_survey_responses']; resp = resp[resp.survey_id == sid].set_index('employee_id').status
F['sv_nonresp'] = resp.reindex(ids).map({'미응답': 1, '응답': 0})
chk[-1] = ('설문 미응답 수(최신 설문 ' + sid + ')', int(F.sv_nonresp.sum()))
miss = F.isna().mean()

lab = x['퇴사라벨'].set_index('employee_id').reindex(ids)
y90 = lab['left'].astype(int)
y180v = ((lab.left_type == '자발적') & (lab.left_any_180d == 1)).astype(int)
y180 = lab.left_any_180d.astype(int)

# ---------- 3단계 가설: (키, 이름, 가설, 방향 +1=클수록 위험, 0이면 안전)
IND = [
 ('overtime_3m', '최근 3개월 월평균 초과근무', '초과근무 증가', +1, True),
 ('overtime_inc', '초과근무 증가분(최근3개월-이전6개월)', '초과근무 증가', +1, False),
 ('rating_drop', '직전 대비 평가 하락 단계', '평가 하락', +1, True),
 ('self_gap', '자기평가-최종평가 차이', '평가 하락', +1, False),
 ('tenure', '근속 연수', '근속 기간', None, False),
 ('last_raise', '최근 인상률', '보상 불만', -1, False),
 ('band_pos', '밴드 내 위치', '보상 불만', -1, False),
 ('months_since_raise', '마지막 인상 후 경과(개월)', '보상 불만', +1, False),
 ('promo_hold', '승진 보류 횟수', '성장 정체', +1, True),
 ('train_h', '최근 1년 교육 시간', '성장 정체', -1, False),
 ('sv_comp', '설문 보상 인식', '몰입 저하', -1, False),
 ('sv_enps', '설문 추천의향', '몰입 저하', -1, False),
 ('sv_growth', '설문 성장', '몰입 저하', -1, False),
 ('sv_engage', '설문 몰입', '몰입 저하', -1, False),
 ('sv_wlb', '설문 워라밸', '몰입 저하', -1, False),
 ('sv_nonresp', '설문 미응답', '몰입 저하', +1, True),
 ('late_3m', '최근 3개월 월평균 지각', '근태 변화', +1, True),
 ('absent_3m', '최근 3개월 월평균 결근', '근태 변화', +1, True),
]
EXCLUDED = [k for k in A.exclude.split(',') if k]
IND_ALL = list(IND)
IND = [i for i in IND if i[0] not in EXCLUDED]
def auc(s, y):
    m = s.notna(); s, y = s[m], y[m]; n1 = y.sum(); n0 = len(y) - n1
    return float((s.rank()[y == 1].sum() - n1 * (n1 + 1) / 2) / (n1 * n0))
MIN_AUC = 0.55
def decide(Fd, yd):
    out = []
    for k, nm, hyp, d, z in IND:
        raw = auc(Fd[k], yd)
        if d is None:  # 근속: 방향을 데이터로 결정
            d = +1 if raw >= 0.5 else -1
        a_dir = raw if d == +1 else 1 - raw
        w = max(a_dir - 0.5, 0) if a_dir >= MIN_AUC else 0.0
        out.append(dict(key=k, name=nm, hypothesis=hyp, direction=d, zero_is_safe=z, auc_in_direction=round(a_dir, 3), raw_w=w))
    tot = sum(o['raw_w'] for o in out)
    for o in out:
        o['weight'] = round(100 * o['raw_w'] / tot, 1) if tot else 0
    return out
GRID = np.linspace(0, 100, 101)
def quant(s): return [float(v) for v in np.nanpercentile(s.dropna(), GRID)]
def risk(vals, qs, d, z):
    qs = np.asarray(qs); v = vals.astype(float)
    pos = (np.searchsorted(qs, v, 'left') + np.searchsorted(qs, v, 'right')) / 2 / len(qs)
    r = pos if d == +1 else 1 - pos
    r = pd.Series(r, index=vals.index).where(vals.notna())
    if z: r[vals == 0] = 0.0
    return r
def score(Fd, spec, dist):
    num = 0; den = 0
    for o in spec:
        if o['weight'] == 0: continue
        r = risk(Fd[o['key']], dist[o['key']], o['direction'], o['zero_is_safe'])
        num = num + r.fillna(0) * o['weight']; den = den + r.notna() * o['weight']
    return (num / den * 100).round(1), (den / sum(o['weight'] for o in spec))
def tiers(sc, hi, mid): return pd.Series(np.where(sc >= hi, '상', np.where(sc >= mid, '중', '하')), index=sc.index)

spec = decide(F, y90)
dist = {o['key']: quant(F[o['key']]) for o in spec}
sc, cov = score(F, spec, dist)
hi, mid = float(np.percentile(sc, 85)), float(np.percentile(sc, 60))
T = tiers(sc, hi, mid)

def wilson(k, n, z=1.96):
    if n == 0: return (np.nan, np.nan)
    p = k / n; d = 1 + z*z/n; c = (p + z*z/(2*n)) / d; h = z*np.sqrt(p*(1-p)/n + z*z/(4*n*n)) / d
    return (c - h, c + h)
def table(T, y90, y180v, y180):
    rows = []
    for g in ['상', '중', '하', '전체']:
        m = (T == g) if g != '전체' else T.notna()
        n, k = int(m.sum()), int(y90[m].sum()); lo, up = wilson(k, n)
        rows.append(dict(등급=g, 인원=n, 자발90_인원=k, 자발90=k/n if n else np.nan, CI하한=lo, CI상한=up,
                         자발180=y180v[m].mean(), 전체180=y180[m].mean()))
    return pd.DataFrame(rows)
val_in = table(T, y90, y180v, y180)
auc_in = auc(sc, y90)

# 교차검증(5겹): 가중치·분포·기준점을 학습 부분으로 정하고, 남은 부분에 적용
rng = np.random.default_rng(42)
pos_idx = list(y90[y90 == 1].index); neg_idx = list(y90[y90 == 0].index)
rng.shuffle(pos_idx); rng.shuffle(neg_idx)
fold = pd.Series(0, index=ids)
for i, idx in enumerate(pos_idx): fold[idx] = i % 5
for i, idx in enumerate(neg_idx): fold[idx] = i % 5
oof_T = pd.Series(index=ids, dtype=object); oof_sc = pd.Series(index=ids, dtype=float)
for f in range(5):
    tr_i, te_i = fold.index[fold != f], fold.index[fold == f]
    sp = decide(F.loc[tr_i], y90[tr_i]); ds = {o['key']: quant(F.loc[tr_i, o['key']]) for o in sp}
    s_tr, _ = score(F.loc[tr_i], sp, ds); h, m_ = np.percentile(s_tr, 85), np.percentile(s_tr, 60)
    s_te, _ = score(F.loc[te_i], sp, ds); oof_sc[te_i] = s_te; oof_T[te_i] = tiers(s_te, h, m_)
val_cv = table(oof_T, y90, y180v, y180); auc_cv = auc(oof_sc, y90)

# 반례
fp = (T == '상') & (y90 == 0); fn = (T == '하') & (y90 == 1)
cx = dict(상인데_90일_잔류=int(fp.sum()), 하인데_90일_자발퇴사=int(fn.sum()),
          하인데_퇴사_본부별={k: int(v) for k, v in e.loc[fn[fn].index, 'division_name'].value_counts().items()},
          하인데_퇴사_근속중앙값=float(e.loc[fn[fn].index, 'tenure_years'].median()) if fn.any() else None)

# 근속 구간 퇴사율
tb = pd.cut(F.tenure, [0, 1, 3, 7, 100], right=False, labels=['1년 미만', '1~3년', '3~7년', '7년+'])
ten = y90.groupby(tb, observed=False).agg(['size', 'mean'])

# 공정성 점검 (나이는 점수에 쓰지 않고 여기서만 사용)
he = x.get('hr_employees')
fairness = None
if he is not None and 'birth_date' in he:
    bd = pd.to_datetime(he.set_index('employee_id').birth_date.reindex(ids), errors='coerce')
    age = np.floor((asof - bd).dt.days / 365.25)
    band = pd.cut(age, [0, 30, 35, 40, 200], right=False, labels=['30세 미만', '30~34세', '35~39세', '40세 이상'])
    dist_tbl = pd.crosstab(T, band).reindex(['상', '중', '하'])
    share = (dist_tbl.T / dist_tbl.sum(axis=1)).T
    allshare = band.value_counts(normalize=True).reindex(dist_tbl.columns)
    fairness = dict(
        age_source='hr_employees.birth_date (기준일 기준 만 나이, 점수에는 쓰지 않음)',
        corr_tenure_age_pearson=round(float(F.tenure.corr(age)), 3),
        corr_tenure_age_spearman=round(float(F.tenure.rank().corr(age.rank())), 3),
        indicator_age_corr={i[0]: {'name': i[1], 'pearson': round(float(F[i[0]].corr(age)), 3), 'rank': round(float(F[i[0]].rank().corr(age.rank())), 3)} for i in IND_ALL},
        age40_high_share=round(float(((T == '상') & (age >= 40)).sum() / max((age >= 40).sum(), 1)), 3),
        mean_age_by_tier={g: round(float(age[T == g].mean()), 1) for g in ['상', '중', '하']},
        mean_age_all=round(float(age.mean()), 1),
        age_band_counts={g: {str(k): int(v) for k, v in dist_tbl.loc[g].items()} for g in dist_tbl.index},
        age_band_share={g: {str(k): round(float(v), 3) for k, v in share.loc[g].items()} for g in share.index},
        age_band_share_all={str(k): round(float(v), 3) for k, v in allshare.items()},
    )
cvr = val_cv.set_index('등급').자발90
cv_note = (f"5겹 교차검증 90일 자발 퇴사율 상 {cvr['상']:.0%} / 중 {cvr['중']:.0%} / 하 {cvr['하']:.0%}. "
           + ("중과 하가 갈리지 않음(상>중>하 미충족). " if not (cvr['상'] > cvr['중'] > cvr['하']) else "")
           + "잠정. 기준점은 조정하지 않음.")

base = dict(
  version=A.version, status=A.status, label=A.label or f'{A.status} 기준({A.version})',
  excluded_from_score=[{'key': i[0], 'name': i[1], 'note': '점수에서 제외. 결과 표에는 참고 열로만 표시' if i[0]=='tenure' else '점수에서 제외'} for i in IND_ALL if i[0] in EXCLUDED],
  created=str(date.today()), as_of=str(asof.date()), source=u.normalize('NFC', os.path.basename(SRC)),
  target='기준일 다음 날부터 90일 안의 자발적 퇴사 (퇴사라벨.left)',
  weight_rule_status='사람 승인 (2026-12-11)',
  weight_rule=f'3단계 가설 지표별로 90일 자발 퇴사와의 AUC를 가설 방향으로 계산. {MIN_AUC} 미만이면 가중치 0(제외), 이상이면 (AUC-0.5)에 비례해 합계 100으로 맞춤. 근속은 방향을 데이터로 정함.',
  scoring='지표 값을 아래 분위수(0~100 백분위, 101점)에 대어 0~1 위험도로 바꾼 뒤 가중 평균 x100. 값이 없는 지표는 빼고 나머지 가중치로 계산. zero_is_safe 지표는 0이면 위험 0.',
  indicators=[{k: v for k, v in o.items() if k != 'raw_w'} | {'quantiles': dist[o['key']], 'missing_rate': round(float(miss[o['key']]), 3)} for o in spec],
  cutpoints={'상_이상': round(hi, 2), '중_이상': round(mid, 2), 'rule': '첫 기준 시점(2026-04-30) 점수 상위 15% = 상, 상위 40%까지 = 중'},
  validation={'in_sample': val_in.round(3).to_dict('records'), 'auc_in_sample': round(auc_in, 3),
              'cross_validated_5fold': val_cv.round(3).to_dict('records'), 'auc_cross_validated': round(auc_cv, 3),
              'counterexamples': cx, 'pass_in_sample': bool(val_in.자발90[0] > val_in.자발90[2]),
              'note': '퇴사 결과가 있는 과거 기준일이 하나뿐이고 합성 데이터라 검증은 잠정.', 'cross_validation_note': cv_note,
              'fairness': fairness},
  data_check=[{'항목': a_, '건수': b_} for a_, b_ in chk],
)
OUT = os.path.join(ensure_dir(os.path.dirname(OUT) or '.'), os.path.basename(OUT))
json.dump(base, open(OUT, 'w'), ensure_ascii=False, indent=1)

pd.set_option('display.width', 200)
print('== 데이터 점검'); [print(' ', a_, b_) for a_, b_ in chk]
print('== 근속 구간별 90일 자발 퇴사율'); print(ten)
print('== 가중치'); print(pd.DataFrame(spec)[['hypothesis', 'name', 'direction', 'auc_in_direction', 'weight']].to_string())
print('== 기준점', round(hi, 2), round(mid, 2), ' 등급 인원', T.value_counts().to_dict())
print('== 검증(같은 데이터)'); print(val_in.round(3).to_string()); print('AUC', round(auc_in, 3))
print('== 검증(5겹 교차)'); print(val_cv.round(3).to_string()); print('AUC', round(auc_cv, 3))
print('== 반례', cx)
print('== 데이터 충족률 <0.7:', int((cov < 0.7).sum()))
print('== 교차검증 메모:', cv_note)
if fairness:
    print('== 공정성 점검: 근속-나이 상관 Pearson', fairness['corr_tenure_age_pearson'], 'Spearman', fairness['corr_tenure_age_spearman'])
    print('   등급별 평균 나이', fairness['mean_age_by_tier'], '전체', fairness['mean_age_all'])
    print(dist_tbl.assign(합계=dist_tbl.sum(axis=1)).to_string())
    print('   비율'); print(share.round(2).to_string()); print('   전체 비율', {k: round(v,2) for k,v in fairness['age_band_share_all'].items()})
print('저장:', nfc(OUT))
