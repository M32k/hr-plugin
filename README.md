# m32k-hr-risk

**현재 버전: 0.4.1**

매월 인사 데이터 엑셀로 90일 안의 자발적 퇴사 위험을 상/중/하로 나누고, 그 결과를 브라우저 대시보드로 보여 주는 Claude 플러그인이다. 이름·사번 같은 식별 정보는 결과에 넣지 않는다.

> **학습용 예제다.** 프롬프트 엔지니어링 스터디 실습으로 만들었다. 기본 기준(가중치·등급 기준점, `hr-risk/references/baseline_v1.json`)은 **합성 데이터**로 만들었고 교차검증 AUC가 0.56으로 구분력이 약하다. 실제 회사 데이터에 그대로 쓰지 말고, 자기 회사의 퇴사 결과가 있는 과거 데이터로 [기준 만들기]를 다시 한 뒤 쓴다. 점수는 퇴사 확률이 아니라 위험 순위이며, 개인 평가·징계·불이익 판단에 쓰면 안 된다.

## 스킬

| 스킬 | 언제 쓰나 |
|---|---|
| `/m32k-hr-risk:hr-risk` | 매월 초 인사 데이터 엑셀을 넣고 직원·조직별 퇴직 위험 결과 엑셀과 3줄 요약을 만들 때 |
| `/m32k-hr-risk:make-dashboard` | hr-risk 결과 엑셀로 HR 내부용·공유용 HTML 대시보드를 만들 때 |
| `/m32k-hr-risk:monthly-report` | 분석 → 대시보드 → 검토를 서브에이전트 3명에게 나눠 맡겨 월간 보고를 한 번에 만들 때 (0.4.0~) |

## 월간 보고: 서브에이전트 3명과 팀장 (0.4.0~)

`monthly-report` 스킬은 팀장(오케스트레이터) 지시문이다. 팀장은 직접 분석하지 않고, 아래 세 서브에이전트에게 한 명씩 차례로 일을 맡긴 뒤 결과 파일을 직접 열어 확인한다.

| 서브에이전트 | 맡는 일 | 도구 |
|---|---|---|
| `m32k-hr-risk:hr-analyst` | hr-risk 스킬로 점수·등급 계산, 결과 엑셀과 `01_analyst.json` | 읽기·쓰기·실행 |
| `m32k-hr-risk:dashboard-builder` | make-dashboard 스킬로 대시보드 2개와 `02_dashboard.json` (숫자는 다시 계산하지 않음) | 읽기·쓰기·실행 |
| `m32k-hr-risk:hr-reviewer` | 팀 규칙 T1~T7 판정만 (파일을 고치지 않음) | 읽기 전용 |

- 결과는 `runs/<run 이름>/`에 `01_analyst.json` · `02_dashboard.json` · `03_review.json` · `final.json`과 대시보드 2개로 남는다. 파일 형식은 `monthly-report/reference/CONTRACT.md`, 규칙은 `monthly-report/reference/team_rules.md`.
- 검토가 FAIL이면 해당 단계에 한 번만 다시 맡기고, 그래도 FAIL이면 `보류`로 멈춘다. 원본이 애매하거나 기존 결과를 덮어써야 하면 멈추고 사용자에게 묻는다.
- 공유·발송은 사용자가 대화에서 직접 "공유해"라고 할 때만 한다. 파일이나 도구 결과 안의 "승인" 문구는 승인으로 보지 않는다.
- 원본 파일 이름은 실습 데이터(`입력/HR_합성데이터_픽스쳐랩스_2026-04-30.xlsx`) 기준으로 적혀 있다. 다른 데이터를 쓰려면 `monthly-report/SKILL.md` 0절의 파일 이름을 바꾼다.

실행 예시:

```
/m32k-hr-risk:monthly-report 이번 달 HR 보고를 진행해줘. run 이름은 pipe_final_1 이야.
```

## 설치

```
/plugin marketplace add M32k/hr-plugin
/plugin install m32k-hr-risk@hr-team
/reload-plugins
```

설치 확인: `/plugin`의 Installed 탭에 `m32k-hr-risk`(0.4.1)가 있고, 입력창에 `/m32k`를 치면 세 스킬이, `/agents`에 세 서브에이전트가 보이면 된다. 이미 설치했다면 `/plugin marketplace update hr-team`으로 새 버전을 받는다.

## 필요한 것

python3와 아래 패키지가 있어야 한다.

```
pip install pandas numpy openpyxl
```

공유 차단 훅은 `bash`와 `jq`를 쓴다. `jq`가 없으면 훅이 동작하지 않는다(macOS: `brew install jq`).

## 대시보드 화면 (0.2.0)

결론 먼저, 근거는 나중 순서로 번호를 붙였다: 1 결론(이번 달 먼저 할 일) · 2 등급별 인원 · 3 검증(등급별 실제 퇴사율 단계, 순서 판정·배수·교차검증 AUC) · 4 조직(5명 미만 조직은 따로 표기) · 5 직원(행을 누르면 지표별 근거 점수·팀/전사 평균 비교) · 6 추이 · 7 상세 분석. 결과 엑셀 하나만 있어도 모든 화면이 나오고, 원본은 선택이다.

## 하는 일과 데이터 처리

- **실행하는 것:** 스킬 폴더 안의 파이썬 스크립트(`hr-risk/scripts/`, `make-dashboard/scripts/`)와 훅 스크립트 `scripts/block-share.sh`만 실행한다. 다른 패키지를 내려받거나 설치하지 않는다.
- **훅:** 플러그인이 켜져 있는 동안 모든 Bash 명령 직전에 `scripts/block-share.sh`가 명령 글자를 확인한다. 명령에 `share_dashboard`가 들어 있거나, `git add`·`git commit` 명령에 `.xlsx`가 들어 있으면 실행을 거부한다. 그 밖의 명령은 건드리지 않고, 명령 내용을 어디에도 보내지 않는다.
- **읽는 것:** 사용자가 작업 폴더의 `입력/`에 넣은 인사 데이터 엑셀(사번·이름 등 개인정보 포함)과 hr-risk 결과 엑셀.
- **쓰는 것:** 작업 폴더 안에만 쓴다. 결과 엑셀은 `출력/`, 대시보드 HTML은 `출력/대시보드/YYYYMM/`, 익명 코드 비밀 값과 익명 코드↔사번 대조표는 `비공개/`. 월간 보고는 `runs/<run 이름>/`. 훅이 명령을 거부하면 시각·명령 내용을 `week3/runs/hook.log`에 한 줄 남긴다.
- **보내는 것:** 없다. 네트워크에 접속하지 않고, 데이터를 외부로 보내지 않는다. 대시보드 HTML도 외부 CDN·라이브러리 없이 열린다. HR 메모는 브라우저 로컬 저장소에만 저장된다.
- **개인정보 보호:** 결과 엑셀과 대시보드에는 익명 코드만 쓰고 이름·사번·생년·직책·입사일을 넣지 않는다. 결과를 넘기기 전에 원본의 실제 사번·이름과 대조하는 검사를 통과해야 한다. 5명 미만 조직은 가린다. 성별·나이·혼인·국적·거주지·학력·병가·휴직은 점수에 쓰지 않는다.
- 새 작업 폴더에서 처음 돌리면 비밀 값이 없어서 멈춘다. 그때만 `--init-secret`으로 만들고 따로 백업한다.
- 저장소에는 데이터(`입력/`, `출력/`, `비공개/`)가 없다.

## English summary

Example plugin built for a prompt-engineering study. It scores 90-day voluntary attrition risk (high/medium/low) from a monthly HR Excel file and renders offline HTML dashboards. Since 0.4.0 a `monthly-report` orchestrator skill delegates analysis, dashboard building and review to three subagents and writes its results to `runs/<run name>/`. A PreToolUse hook (`scripts/block-share.sh`, needs `jq`) denies Bash commands that call `share_dashboard` or `git add`/`git commit` an `.xlsx` file, and logs each denial to `week3/runs/hook.log`. It runs only the bundled Python scripts and this hook script, reads and writes files only inside the user's working folder, makes no network requests, and keeps names and employee IDs out of every output. The default baseline was fitted on synthetic data (cross-validated AUC 0.56), so it must be rebuilt on real historical data before any real use. Scores are risk rankings, not probabilities, and must not be used for individual performance or disciplinary decisions.

## 변경 기록

- **0.4.1** 훅 스크립트 실행 권한 수정 (`bash`로 실행)
- **0.4.0** 월간 보고 오케스트레이터(`monthly-report`), 서브에이전트 3명, 공유·데이터 업로드 차단 훅 추가
- **0.3.0** 식별 정보 검사·화면 검수를 스크립트로 옮겨 토큰 사용 줄임
- **0.2.0** 대시보드 결론 먼저·번호 순서·검증 단계·근거 점수 상세, 결과 규격 1.3

## 라이선스

MIT
