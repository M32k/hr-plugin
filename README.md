# m32k-hr-risk

매월 인사 데이터 엑셀로 90일 안의 자발적 퇴사 위험을 상/중/하로 나누고, 그 결과를 브라우저 대시보드로 보여 주는 Claude 플러그인이다. 이름·사번 같은 식별 정보는 결과에 넣지 않는다.

> **학습용 예제다.** 프롬프트 엔지니어링 스터디 실습으로 만들었다. 기본 기준(가중치·등급 기준점, `hr-risk/references/baseline_v1.json`)은 **합성 데이터**로 만들었고 교차검증 AUC가 0.56으로 구분력이 약하다. 실제 회사 데이터에 그대로 쓰지 말고, 자기 회사의 퇴사 결과가 있는 과거 데이터로 [기준 만들기]를 다시 한 뒤 쓴다. 점수는 퇴사 확률이 아니라 위험 순위이며, 개인 평가·징계·불이익 판단에 쓰면 안 된다.

## 스킬

| 스킬 | 언제 쓰나 |
|---|---|
| `/m32k-hr-risk:hr-risk` | 매월 초 인사 데이터 엑셀을 넣고 직원·조직별 퇴직 위험 결과 엑셀과 3줄 요약을 만들 때 |
| `/m32k-hr-risk:make-dashboard` | hr-risk 결과 엑셀로 HR 내부용·공유용 HTML 대시보드를 만들 때 |

## 설치

```
/plugin marketplace add M32k/hr-plugin
/plugin install m32k-hr-risk@hr-team
```

## 필요한 것

python3와 아래 패키지가 있어야 한다.

```
pip install pandas numpy openpyxl
```

## 대시보드 화면 (0.2.0)

결론 먼저, 근거는 나중 순서로 번호를 붙였다: 1 결론(이번 달 먼저 할 일) · 2 등급별 인원 · 3 검증(등급별 실제 퇴사율 단계, 순서 판정·배수·교차검증 AUC) · 4 조직(5명 미만 조직은 따로 표기) · 5 직원(행을 누르면 지표별 근거 점수·팀/전사 평균 비교) · 6 추이 · 7 상세 분석. 결과 엑셀 하나만 있어도 모든 화면이 나오고, 원본은 선택이다.

## 하는 일과 데이터 처리

- **실행하는 것:** 스킬 폴더 안의 파이썬 스크립트(`hr-risk/scripts/`, `make-dashboard/scripts/`)만 실행한다. 다른 패키지를 내려받거나 설치하지 않는다.
- **읽는 것:** 사용자가 작업 폴더의 `입력/`에 넣은 인사 데이터 엑셀(사번·이름 등 개인정보 포함)과 hr-risk 결과 엑셀.
- **쓰는 것:** 작업 폴더 안에만 쓴다. 결과 엑셀은 `출력/`, 대시보드 HTML은 `출력/대시보드/YYYYMM/`, 익명 코드 비밀 값과 익명 코드↔사번 대조표는 `비공개/`.
- **보내는 것:** 없다. 네트워크에 접속하지 않고, 데이터를 외부로 보내지 않는다. 대시보드 HTML도 외부 CDN·라이브러리 없이 열린다. HR 메모는 브라우저 로컬 저장소에만 저장된다.
- **개인정보 보호:** 결과 엑셀과 대시보드에는 익명 코드만 쓰고 이름·사번·생년·직책·입사일을 넣지 않는다. 결과를 넘기기 전에 원본의 실제 사번·이름과 대조하는 검사를 통과해야 한다. 5명 미만 조직은 가린다. 성별·나이·혼인·국적·거주지·학력·병가·휴직은 점수에 쓰지 않는다.
- 새 작업 폴더에서 처음 돌리면 비밀 값이 없어서 멈춘다. 그때만 `--init-secret`으로 만들고 따로 백업한다.
- 저장소에는 데이터(`입력/`, `출력/`, `비공개/`)가 없다.

## English summary

Example plugin built for a prompt-engineering study. It scores 90-day voluntary attrition risk (high/medium/low) from a monthly HR Excel file and renders offline HTML dashboards. It runs only the bundled Python scripts, reads and writes files only inside the user's working folder, makes no network requests, and keeps names and employee IDs out of every output. The default baseline was fitted on synthetic data (cross-validated AUC 0.56), so it must be rebuilt on real historical data before any real use. Scores are risk rankings, not probabilities, and must not be used for individual performance or disciplinary decisions.

## 라이선스

MIT
