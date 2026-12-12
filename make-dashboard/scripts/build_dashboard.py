"""make-dashboard — hr-risk 결과 엑셀로 단일 HTML 대시보드 두 개를 만든다 (DASHBOARD_PLAN.md).

    python3 <스킬 폴더>/scripts/build_dashboard.py --result <퇴직위험_결과_YYYYMM.xlsx> [--raw <같은 달 원본 인사 데이터.xlsx>] [--out-dir <폴더>]

- 결과: 작업 폴더(실행한 폴더)의 출력/대시보드/YYYYMM/dashboard.html (내부용), dashboard_share.html (공유용, 부서 요약만)
- 스킬 폴더(템플릿 위치)는 이 파일 위치로 찾는다. 플러그인으로 설치해도 그대로 동작한다. 스킬 폴더에는 아무것도 쓰지 않는다.
- 점수·등급·조직 등급·주요 사유는 결과 엑셀 값을 그대로 쓴다. 다시 계산하지 않는다.
- 원본은 기준일 대조와 조직 단위 집계(히트맵 원본 지표·연장근로 추이)에만 쓴다. 없어도 대시보드는 만든다.
- 원본 집계는 5명 미만 조직이면 가린다. employee_id·이름은 HTML에 넣지 않는다.
- '비공개/' 폴더는 읽지 않는다.
- 만든 HTML은 파일로 쓰기 전에 check_output.py 검사를 거친다. 걸리면 아무 파일도 쓰지 않고 멈춘다.

종료 코드: 0 성공 · 2 입력 점검에서 멈춤 · 3 생성 후 검사에서 멈춤
"""
import argparse
import datetime as dt
import json
import math
import os
import sys

sys.dont_write_bytecode = True  # 스킬 폴더에 __pycache__를 만들지 않음

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import check_inputs as ci  # noqa: E402
from nfc_path import ensure_dir, nfc, resolve  # noqa: E402  한글 경로 NFC/NFD 정규화
import check_output as co  # noqa: E402

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # 이 파일 위치로 스킬 폴더를 찾음
TEMPLATE = resolve(os.path.join(SKILL_DIR, 'assets', 'template.html'))
K_MIN = 5            # 5명 미만 조직은 가림
TREND_MONTHS = 12    # 기준월까지 최근 12개월
OT_MONTHS = 3        # 히트맵 초과근무: 기준월까지 최근 3개월 1인 월평균
RATING_RANK = {'S': 5, 'A': 4, 'B': 3, 'C': 2, 'D': 1}  # hr-risk build_baseline.py와 같은 순서
FALLBACK_NOTICE = ('점수는 퇴사 확률이 아니라 위험 순위입니다. 기준 v1은 구분력이 약합니다(교차검증 AUC {auc}). '
                   '상과 하는 약하게 갈리지만 중과 하는 갈리지 않습니다. 개인 판단·평가·불이익의 근거로 쓰지 말고 '
                   '면담 우선순위 참고로만 쓰세요.')


def clean(v):
    """JSON에 넣을 값으로 바꾼다 (날짜는 문자열, NaN은 None)."""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime('%Y-%m-%d')
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    return v


def rows_clean(rows):
    return [{k: clean(v) for k, v in r.items()} for r in rows]


# ---------------------------------------------------------------- 원본 조직 집계
def raw_aggregates(raw_path, asof):
    """원본을 본부·팀별로 합친다. 직원 단위 값은 밖으로 내보내지 않는다."""
    import pandas as pd
    want = ci.RAW_COLUMNS
    x = pd.read_excel(raw_path, sheet_name=list(want), dtype={'employee_id': str})
    x = {ci.nfc(k): v[[c for c in want[ci.nfc(k)]]] for k, v in x.items()}
    asof_ts = pd.Timestamp(asof)
    am = asof_ts.to_period('M')

    e = x['v_employees_current'].copy()
    e['div'] = e['division_name'].map(lambda s: ci.nfc(s) if isinstance(s, str) else s)
    e['team'] = e['org_unit_name'].map(lambda s: ci.nfc(s) if isinstance(s, str) else s)
    e = e.drop_duplicates('employee_id').set_index('employee_id')[['div', 'team']]

    # 근태: 기준월까지만
    at = x['v_attendance_monthly'].copy()
    at['m'] = pd.PeriodIndex(at['pay_month'].astype(str), freq='M')
    after = sorted({str(m) for m in at.loc[at['m'] > am, 'm']})
    at = at[(at['m'] <= am) & at['employee_id'].isin(e.index)]
    at = at.join(e, on='employee_id')

    # 평가: 확정일이 기준일 이하
    pr = x['hr_performance_reviews'].copy()
    pr['finalized_at'] = pd.to_datetime(pr['finalized_at'], errors='coerce')
    pr = pr[(pr['finalized_at'] <= asof_ts) & pr['employee_id'].isin(e.index)]
    pr = pr.assign(r=pr['final_rating'].map(RATING_RANK)).dropna(subset=['r']).sort_values('finalized_at')
    g = pr.groupby('employee_id')['r']
    cnt = g.size()
    last = g.last()
    prev = g.apply(lambda s: s.iloc[-2] if len(s) > 1 else float('nan'))
    eligible = cnt[cnt >= 2].index
    drop = (prev.loc[eligible] > last.loc[eligible])

    # 보상: 적용일이 기준일 이하, 입사 행 제외, 마지막 인상률
    ch = x['hr_compensation_history'].copy()
    ch['effective_from'] = pd.to_datetime(ch['effective_from'], errors='coerce')
    ch = ch[(ch['effective_from'] <= asof_ts) & (ch['change_reason'] != '입사') & ch['employee_id'].isin(e.index)]
    ch = ch.dropna(subset=['change_pct']).sort_values('effective_from')
    last_raise = ch.groupby('employee_id')['change_pct'].last()

    # 초과근무: 기준월까지 최근 3개월 1인 월평균
    r3 = at[at['m'] > am - OT_MONTHS]
    ot = r3.groupby('employee_id')['overtime_hours'].mean()

    def heat_row(ids):
        ids = list(ids)
        o = ot.reindex(ids).dropna()
        d = drop.reindex([i for i in ids if i in drop.index])
        rr = last_raise.reindex(ids).dropna()
        return {
            'n': len(ids),
            'ot': round(float(o.mean()), 1) if len(o) else None, 'ot_n': int(len(o)),
            'drop': round(float(d.mean()), 3) if len(d) else None, 'drop_k': int(d.sum()), 'drop_n': int(len(d)),
            'raise': round(float(rr.mean()), 2) if len(rr) else None, 'raise_n': int(len(rr)),
        }

    months = [str(am - i) for i in range(TREND_MONTHS - 1, -1, -1)]

    def trend_row(ids):
        sub = at[at['employee_id'].isin(list(ids))]
        pts = []
        for m in months:
            s = sub.loc[sub['m'].astype(str) == m, 'overtime_hours'].dropna()
            if len(s) == 0:
                pts.append({'m': m, 'v': None, 'cnt': 0, 'reason': '이 달 근태 기록 없음'})
            elif len(s) < K_MIN:
                pts.append({'m': m, 'v': None, 'cnt': int(len(s)), 'reason': '이 달 기록 인원 5명 미만이라 가림'})
            else:
                pts.append({'m': m, 'v': round(float(s.mean()), 1), 'cnt': int(len(s)), 'reason': None})
        return pts

    groups = [('전사', None, None, e.index)]
    for dv, sub in e.groupby('div'):
        groups.append(('본부', dv, None, sub.index))
    for (dv, tm), sub in e.groupby(['div', 'team']):
        groups.append(('팀', dv, tm, sub.index))

    heat, trend = [], []
    for unit, dv, tm, ids in groups:
        key = {'unit': unit, 'div': dv, 'team': tm, 'n': int(len(ids))}
        if len(ids) < K_MIN:
            heat.append({**key, 'masked': True})
            trend.append({**key, 'masked': True})
            continue
        heat.append({**key, 'masked': False, **heat_row(ids)})
        trend.append({**key, 'masked': False, 'points': trend_row(ids)})
    return {
        'available': True,
        'months': months,
        'excluded_after': after,
        'heat': heat,
        'trend': trend,
    }


# ---------------------------------------------------------------- 데이터 묶기
def auc_from_criteria(criteria):
    for r in criteria:
        if r.get('구분') == '한계' and '구분력' in str(r.get('항목', '')):
            return r.get('값')
    return None


def build_data(res, raw, raw_reason, generated):
    s = res['sheets']
    summary = {k: clean(v) for k, v in res['summary'].items()}
    criteria = rows_clean(s['산정 기준'])
    auc = auc_from_criteria(criteria)
    notice = summary.get('안내') or FALLBACK_NOTICE.format(auc=f'{auc:.2f}' if isinstance(auc, (int, float)) else '값 없음')
    meta = {
        'asof': res['asof'].isoformat(), 'yyyymm': res['yyyymm'], 'version': summary.get('기준 버전'),
        'generated': generated, 'spec': ci.SPEC_VERSION, 'notice': notice, 'auc': auc,
        'raw_provided': raw is not None, 'raw_reason': raw_reason,
        'result_file': nfc(os.path.basename(res['path'])),
    }
    orgs = rows_clean(s['조직별 위험'])
    # 빈 등급도 전체 인원에 포함하고 미분류로 표시한다 (9단계 A/B 테스트 채택)
    summary['미분류 인원'] = sum(1 for r in s['직원별 위험'] if str(r.get('등급') or '').strip() == '')
    return meta, summary, orgs, criteria


def evidence_of(s, criteria):
    """'근거 점수' 시트(규격 1.3)를 지표 목록 + 코드별 점수로 묶는다. 없으면 None (화면은 근거 상세만 뺀다)."""
    rows = s.get(ci.EVIDENCE)
    if not rows:
        return None
    names = [k for k in rows[0] if k != '익명 코드']
    crit = {r['항목']: r for r in criteria if r.get('구분') == '지표'}
    inds = [{'name': n, 'w': crit.get(n, {}).get('값'), 'desc': crit.get(n, {}).get('설명')} for n in names]
    return {'ind': inds, 'rows': {r['익명 코드']: [clean(r[n]) for n in names] for r in rows}}


SECTION_ORDER = ['p0', 'p1', 'p-val', 'p3', 'p2', 'p4', 'p5']  # 1 결론 · 2 등급 인원 · 3 검증 · 4 조직 · 5 직원 · 6 추이 · 7 상세


def screen_checks(tpl, internal, share, html_internal, html_share, rows):
    """화면 검수 1~5를 브라우저 없이 확인한다. 실패 문구 목록을 돌려준다 (빈 목록 = 통과)."""
    import re
    bad = []
    pos = [tpl.find(f'id="{i}"') for i in SECTION_ORDER]
    if min(pos) < 0 or pos != sorted(pos):
        bad.append('1 결론 먼저·번호 순서: 템플릿의 장 순서가 1~7과 다름')
    src = {r['익명 코드']: (r['점수'], r['등급']) for r in rows}
    emb = {e['익명 코드']: (e['점수'], e['등급'] if e['등급'] != '미분류' else None) for e in internal['employees']}
    if any(src[c][0] != emb[c][0] for c in src) or len(src) != len(emb):
        bad.append('2 점수 그대로: 화면 데이터의 점수가 결과 엑셀과 다름')
    ev = internal.get('evidence')
    if ev and set(ev['rows']) != set(src):
        bad.append('3 근거 상세: 근거 점수가 없는 직원이 있음')
    if 'evidence' in share or 'employees' in share or '근거 점수' in json.dumps(share, ensure_ascii=False):
        bad.append('4 공유본: 직원 행·근거 점수가 들어 있음')
    for label, h in (('내부본', html_internal), ('공유본', html_share)):
        if re.search(r'(src|href)\s*=\s*["\']https?://|fetch\(|XMLHttpRequest', h):
            bad.append(f'5 외부 요청: {label}에 외부 주소·요청 코드가 있음')
    return bad


def embed(template, data):
    js = json.dumps(data, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
    out = template.replace('/*__DASHBOARD_DATA__*/null', js)
    assert out != template, 'template.html에 데이터 자리(/*__DASHBOARD_DATA__*/null)가 없음'
    return out


def main():
    ap = argparse.ArgumentParser(description='hr-risk 결과 엑셀 → dashboard.html, dashboard_share.html')
    ap.add_argument('--result', required=True, help='퇴직위험_결과_YYYYMM.xlsx (hr-risk 결과, 규격 1.2·1.3)')
    ap.add_argument('--raw', help='같은 달 원본 인사 데이터 엑셀 (없어도 됨)')
    ap.add_argument('--out-dir', help='결과 폴더 (기본: 작업 폴더의 출력/대시보드/YYYYMM)')
    a = ap.parse_args()

    try:
        res = ci.load_result(a.result)
        raw_path = ci.check_raw(a.raw, res['asof']) if a.raw else None
    except ci.Stop as e:
        print(f'멈춤: {e}', file=sys.stderr)
        print('대시보드를 만들지 않았습니다.', file=sys.stderr)
        sys.exit(2)

    raw, raw_reason = None, '원본 인사 데이터를 넣지 않아 원본 조직 집계를 표시하지 않음'
    if raw_path:
        raw = raw_aggregates(raw_path, res['asof'])
        raw_reason = None

    generated = dt.datetime.now().strftime('%Y-%m-%d %H:%M')
    meta, summary, orgs, criteria = build_data(res, raw, raw_reason, generated)
    s = res['sheets']

    internal = {
        'mode': 'internal', 'meta': meta, 'summary': summary,
        'employees': [dict(e, **{'등급': e.get('등급') if str(e.get('등급') or '').strip() else '미분류'})
                      for e in rows_clean(s['직원별 위험'])],
        'orgs': orgs,
        'checks': rows_clean(s['데이터 점검']),
        'criteria': criteria,
        'validation': rows_clean(s['검증']) if '검증' in s else None,
        'raw': raw,
        'evidence': evidence_of(s, criteria),
        'small_orgs': [{k: o.get(k) for k in ('조직 단위', '본부', '팀', '인원')} for o in orgs
                       if isinstance(o.get('인원'), (int, float)) and o['인원'] < K_MIN],
    }
    meta['spec'] = '1.3' if internal['evidence'] else '1.2'
    shown = [o for o in orgs if isinstance(o.get('인원'), (int, float)) and o['인원'] >= K_MIN]
    share = {
        'mode': 'share',
        'meta': {k: meta[k] for k in ('asof', 'yyyymm', 'version', 'generated', 'spec', 'notice', 'auc')},
        'summary': {k: summary.get(k) for k in ('기준일', '기준 버전', '상 인원', '중 인원', '하 인원', '미분류 인원')},
        'orgs': [{k: o.get(k) for k in ('조직 단위', '본부', '팀', '인원', '상', '중', '하', '상 비율',
                                         '조직 등급', '두드러진 요인', '권고 행동')} for o in shown],
        'hidden_orgs': len(orgs) - len(shown),
    }

    with open(TEMPLATE, encoding='utf-8') as f:
        tpl = f.read()
    html_internal = embed(tpl, internal)
    html_share = embed(tpl, share)

    # 생성 후 검사 — 걸리면 아무 파일도 쓰지 않는다 (식별 정보 + 화면 검수 1~5)
    problems = co.check_html(html_internal, html_share, raw_path)
    problems += screen_checks(tpl, internal, share, html_internal, html_share, s['직원별 위험'])
    if problems:
        for p in problems:
            print(f'멈춤: {p}', file=sys.stderr)
        print('생성 후 검사에 걸려 대시보드 파일을 쓰지 않았습니다.', file=sys.stderr)
        sys.exit(3)

    out = a.out_dir or os.path.join(os.getcwd(), '출력', '대시보드', res['yyyymm'])
    out = ensure_dir(out)
    for name, html in (('dashboard.html', html_internal), ('dashboard_share.html', html_share)):
        with open(os.path.join(out, name), 'w', encoding='utf-8') as f:
            f.write(html)
    print(f"완료: 기준일 {meta['asof']} · {meta['version']} · 직원 {len(internal['employees'])}명")
    print('  화면 검수 1~5 통과 (결론 먼저·번호 순서 / 점수 그대로 / 근거 상세 ' + ('전원' if internal['evidence'] else '없음(규격 1.2) — 안내 문구로 대체')
          + ' / 공유본에 직원 정보 없음 / 외부 요청 0) · 식별 정보 검사 통과')
    print(f"  내부용: {nfc(os.path.join(out, 'dashboard.html'))}")
    print(f"  공유용: {nfc(os.path.join(out, 'dashboard_share.html'))} (부서 요약만, 5명 미만 조직 {share['hidden_orgs']}개 가림)")
    if raw is None:
        print('  원본 미제공 — 기준일 대조를 하지 못함. 히트맵 원본 지표와 연장근로 추이는 사유 문구로 대신함')
    elif raw['excluded_after']:
        print(f"  기준일 이후 근태 {len(raw['excluded_after'])}개월({raw['excluded_after'][0]}~{raw['excluded_after'][-1]}) 제외")



if __name__ == '__main__':
    main()
