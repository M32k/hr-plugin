# m32k-hr-risk

**이번 달에 누구를, 어느 팀을 먼저 면담할지 알려 주는 Claude 플러그인**

인사 데이터 엑셀을 넣으면 앞으로 90일 안에 스스로 퇴사할 위험을 **상 · 중 · 하**로 나누고, 브라우저에서 바로 열리는 대시보드로 보여 줍니다. 결과에는 이름과 사번 대신 익명 코드만 나옵니다.

![대시보드 첫 화면. 상 등급 22명을 이번 달 안에 면담하라는 결론과 등급별 인원이 보인다](docs/images/01-conclusion.png)

<sub>이 문서의 화면은 모두 가상 직원 120명으로 만든 예시입니다. 실제 인물이나 회사와 관계없습니다.</sub>

> [!WARNING]
> **학습용 예제입니다. 실제 회사 데이터에 그대로 쓰지 마세요.**
> - 점수는 **퇴사 확률이 아니라 먼저 살펴볼 순서**입니다. 80점은 "퇴사 확률 80%"가 아닙니다.
> - 기본 기준은 합성 데이터로 만들었고 **예측력이 약합니다**. ([얼마나 믿을 수 있나](#얼마나-믿을-수-있나))
> - 개인 평가, 징계, 불이익의 근거로 쓰면 안 됩니다.

**바로 가기:** [작동 방식](#작동-방식) · [시작하기](#시작하기) · [화면 읽는 법](#화면-읽는-법) · [월간 보고](#월간-보고-한-번에-만들기) · [점수 기준](#점수는-어떻게-매기나) · [개인정보](#개인정보와-데이터-처리) · [문제 해결](#문제-해결)

## 작동 방식

```mermaid
flowchart LR
    A["인사 데이터 엑셀<br/>입력/"] --> B["hr-risk<br/>점수와 등급 계산"]
    B --> C["결과 엑셀<br/>출력/"]
    C --> D["make-dashboard<br/>화면 만들기"]
    D --> E["HR 내부용<br/>직원별 근거까지"]
    D --> F["공유용<br/>부서 요약만"]
```

스킬은 세 개입니다. 처음이라면 위에서부터 차례로 써 보세요.

| 하고 싶은 일 | 스킬 | 받는 것 |
|---|---|---|
| 위험 등급을 매기고 싶다 | `/m32k-hr-risk:hr-risk` | 결과 엑셀, 3줄 요약 |
| 결과를 화면으로 보고 싶다 | `/m32k-hr-risk:make-dashboard` | 내부용·공유용 대시보드 |
| 분석부터 검토까지 한 번에 하고 싶다 | `/m32k-hr-risk:monthly-report` | 위 결과 전부와 검토 판정 |

## 시작하기

### 1. 준비물 설치

Python 3가 필요합니다. 터미널에서 실행하세요.

```bash
pip install pandas numpy openpyxl
brew install jq      # macOS 기준. 실수로 공유하는 것을 막는 기능에 필요
```

### 2. 플러그인 설치

Claude Code 입력창에 한 줄씩 넣습니다.

```
/plugin marketplace add M32k/hr-plugin
/plugin install m32k-hr-risk@hr-team
/reload-plugins
```

입력창에 `/m32k`를 쳤을 때 스킬 세 개가 보이면 끝입니다.

### 3. 엑셀 넣기

작업할 폴더에 `입력` 폴더를 만들고 인사 데이터 엑셀을 넣습니다. 나머지 폴더는 자동으로 생깁니다.

```
내 작업 폴더/
├── 입력/      ← 인사 데이터 엑셀을 여기에
├── 출력/      ← 결과 엑셀과 대시보드
└── 비공개/    ← 익명 코드와 사번을 잇는 표 (공유 금지)
```

이 저장소에는 예시 데이터가 들어 있지 않습니다. 엑셀에 필요한 시트는 아래를 펼쳐 확인하세요.

<details>
<summary><b>엑셀에 필요한 시트와 열</b></summary>

<br/>

꼭 필요한 시트는 `v_employees_current` 하나입니다. 나머지는 없으면 그 시트의 지표만 빼고 계산합니다. 다만 점수에 쓰는 **평가, 교육, 설문** 시트가 모두 없으면 점수를 낼 수 없어 멈춥니다. 시트가 많을수록 결과가 정확하니 되도록 모두 넣으세요.

| 시트 | 내용 | 필요한 열 |
|---|---|---|
| `v_employees_current` | 재직자 현황 | `employee_id`, `as_of`, `employment_status`, `division_name`, `org_unit_name`, `grade_level`, `tenure_years` (`grade_title`은 선택) |
| `v_attendance_monthly` | 월별 근태 | `employee_id`, `pay_month`, `overtime_hours`, `late_count`, `absent_days` |
| `hr_performance_reviews` | 평가 | `employee_id`, `final_rating`, `self_score`, `finalized_at`, `status` |
| `hr_compensation_history` | 보상 | `employee_id`, `effective_from`, `base_annual_krw10k`, `band_min_krw10k`, `band_max_krw10k`, `change_pct`, `change_reason` |
| `hr_promotion_reviews` | 승진 심사 | `employee_id`, `decided_at`, `result` |
| `hr_personnel_actions` | 인사 발령 | `effective_date` |
| `hr_training_enrollments` | 교육 | `employee_id`, `completed_at`, `hours` |
| `hr_surveys` | 설문 목록 | `survey_id`, `closed_at` |
| `hr_survey_questions` | 설문 문항 | `question_id`, `survey_id`, `dimension` |
| `hr_survey_answers` | 설문 응답 | `employee_id`, `question_id`, `value` |
| `hr_survey_responses` | 응답 여부 | `survey_id`, `employee_id`, `status` |

- 기준일(`as_of`)은 한 파일에 하나만 있어야 합니다.
- `v_employees_current`에 `contract_end_date`가 있으면 계약 만료 90일 이내인 사람도 알려 줍니다.
- 퇴사 결과를 담은 `퇴사라벨` 시트가 있으면 등급이 실제 퇴사와 맞았는지 보여 줍니다. 점수 계산에는 쓰지 않습니다.

</details>

### 4. 실행하기

```
/m32k-hr-risk:hr-risk 입력/인사데이터.xlsx 로 이번 달 퇴직 위험을 분석해줘. 이 폴더에서는 처음 실행이야.
```

```
/m32k-hr-risk:make-dashboard 방금 만든 결과 엑셀로 대시보드를 만들어줘. 원본은 입력/인사데이터.xlsx 야.
```

원본 엑셀은 없어도 되지만, 함께 알려 주면 부서별 초과근무·평가·인상률과 연장근로 추이까지 볼 수 있습니다.

> [!IMPORTANT]
> 첫 실행 때 `비공개/익명코드_비밀값.txt`가 생깁니다. **꼭 따로 백업하세요.** 이 파일을 잃어버리면 익명 코드가 전부 바뀌어 지난달 결과와 이어 볼 수 없습니다.

끝나면 `출력/대시보드/YYYYMM/`에 파일 두 개가 생깁니다. 더블클릭하면 열립니다.

- `dashboard.html`: HR 담당자만 보는 화면
- `dashboard_share.html`: 다른 부서와 나눌 수 있는 부서 요약

## 화면 읽는 법

내부용 화면은 **결론을 먼저, 근거를 나중에** 보여 줍니다.

| 순서 | 답해 주는 질문 |
|---|---|
| 1. 결론 | 이번 달에 무엇부터 해야 하나? |
| 2. 등급별 인원 | 상·중·하가 몇 명인가? |
| 3. 검증 | 등급이 실제 퇴사와 맞았나? (퇴사 결과가 있을 때만) |
| 4. 조직 | 어느 팀을 먼저 봐야 하나? |
| 5. 직원 | 누구를 먼저, 왜 봐야 하나? |
| 6. 추이 | 연장근로가 늘고 있나? (원본을 함께 넣었을 때만) |
| 7. 상세 분석 | 어떤 기준으로 계산했나? |

### 등급별로 할 일

| 등급 | 할 일 |
|---|---|
| 🔴 상 | 이번 달 안에 면담 |
| 🟡 중 | 분기 안에 점검 |
| ⚪ 하 | 평소대로 관리 |

### 어느 팀을 먼저 볼까

막대에서 빨간 부분이 길수록 상 등급이 많은 조직입니다. 아래 표에서 주황색은 전사 평균보다 높은 값, 파란색은 낮은 값입니다.

![본부별 위험 등급 막대와 부서별 지표를 색으로 나타낸 표](docs/images/02-organization.png)

### 왜 이 사람이 상 등급일까

직원 표에서 한 줄을 누르면 지표별 근거가 열립니다. 팀 평균, 전사 평균과 비교해 볼 수 있습니다.

<p align="center">
  <img src="docs/images/03-evidence.png" width="560" alt="직원 한 명의 지표별 근거 점수를 팀, 전사 평균과 비교한 상세 화면">
</p>

### 다른 부서와 나눌 때

공유용 화면에는 부서 요약만 있습니다. 직원별 정보, 익명 코드, HR 메모는 넣지 않고 5명 미만 조직은 뺍니다.

![부서별 인원과 등급만 담은 공유용 화면](docs/images/04-share.png)

## 월간 보고 한 번에 만들기

`monthly-report`는 Claude가 팀장이 되어 서브에이전트 세 명에게 일을 나눠 맡기는 스킬입니다. 팀장은 단계마다 결과 파일을 직접 열어 확인합니다.

```mermaid
flowchart LR
    L["팀장"] --> A["1. 분석<br/>hr-analyst"]
    A --> B["2. 화면<br/>dashboard-builder"]
    B --> C["3. 검토<br/>hr-reviewer"]
    C -->|통과| D["완료"]
    C -->|실패| R["해당 단계만<br/>한 번 더"]
    R --> C2["다시 검토"]
    C2 -->|통과| D
    C2 -->|또 실패| H["보류<br/>사람에게 보고"]
```

```
/m32k-hr-risk:monthly-report 이번 달 HR 보고를 진행해줘. run 이름은 2026-04 야.
```

- 결과와 검토 기록은 `runs/<run 이름>/`에 남습니다.
- 원본이 애매하거나 기존 결과를 덮어써야 하면 멈추고 사용자에게 묻습니다.
- 공유와 발송은 사용자가 대화에서 직접 "공유해"라고 말했을 때만 합니다.

> [!NOTE]
> 지금은 실습용 파일 이름(`입력/HR_합성데이터_픽스쳐랩스_2026-04-30.xlsx`)이 정해져 있습니다. 내 파일로 쓰려면 [`monthly-report/SKILL.md`](monthly-report/SKILL.md)의 0절에서 파일 이름을 바꾸세요. 기준일이 적힌 `개요` 시트도 필요합니다.

## 점수는 어떻게 매기나

각 지표가 기준 데이터에서 얼마나 위험한 쪽에 있는지 보고, 아래 비중으로 합쳐 0~100점을 만듭니다.

| 분야 | 보는 것 | 비중 |
|---|---|---:|
| 설문 | 추천 의향, 보상 인식, 워라밸, 성장, 몰입 | 약 64% |
| 평가 | 자기평가와 최종평가의 차이, 직전보다 떨어진 평가 | 약 24% |
| 교육 | 최근 1년 교육 시간 | 약 12% |

- **62.25점 이상은 상, 52.6점 이상은 중**, 나머지는 하입니다.
- 초과근무, 인상률, 지각 등도 살펴봤지만 기본 기준에서는 퇴사와의 관계가 약해 점수에 넣지 않았습니다.
- 성별, 나이, 혼인, 국적, 거주지, 학력, 병가, 휴직, 근속 연수는 **점수에 쓰지 않습니다**.
- 값이 없는 지표는 빼고 계산합니다. 빠진 값이 많은 직원에게는 `데이터 부족`을 표시합니다.

### 얼마나 믿을 수 있나

**참고만 할 수 있는 수준입니다.** 예측력을 나타내는 AUC가 0.56입니다. 0.5는 동전 던지기, 1.0은 완벽한 예측입니다.

합성 데이터 186명으로 교차검증한 결과, 90일 안에 스스로 퇴사한 비율은 이렇습니다.

| 등급 | 실제 퇴사 비율 |
|---|---:|
| 상 | 17% |
| 중 | 10% |
| 하 | 11% |

상 등급은 조금 높지만 **중과 하는 구분되지 않습니다**. 실제로 쓰려면 퇴사 결과가 있는 자기 회사의 과거 데이터로 기준을 다시 만들어야 합니다. 방법은 [기준 만들기 안내](hr-risk/references/baseline_guide.md)에 있습니다.

## 개인정보와 데이터 처리

- **스크립트는 데이터를 외부로 보내지 않습니다.** 네트워크에 접속하지 않고, 대시보드도 인터넷 없이 열립니다. 스킬을 실행하는 Claude와의 대화 내용은 사용 중인 Claude 서비스의 정책을 따릅니다.
- **결과에 이름과 사번을 넣지 않습니다.** 생년, 직책, 입사일도 뺍니다. 결과를 넘기기 전에 원본의 실제 이름·사번과 대조해 검사합니다.
- **5명 미만 조직에는 등급을 매기지 않습니다.** 내부용 화면에는 인원만 적고, 공유용 화면에서는 아예 뺍니다.
- **실수로 공유하는 것을 막습니다.** Claude가 공유 명령(`share_dashboard`)을 실행하거나 `.xlsx`가 적힌 `git add`·`git commit` 명령을 실행하려 하면 거부합니다.

> [!CAUTION]
> `입력/`과 `비공개/` 폴더에는 개인정보가 있습니다. 다른 사람에게 보내거나 GitHub에 올리지 마세요.

<details>
<summary><b>읽고 쓰는 파일과 훅 자세히 보기</b></summary>

<br/>

| 위치 | 내용 |
|---|---|
| `입력/` | 읽기만 함. 사용자가 넣은 원본 엑셀 |
| `출력/` | 결과 엑셀 |
| `출력/대시보드/YYYYMM/` | 대시보드 HTML 두 개 |
| `비공개/` | 익명 코드 비밀 값, 익명 코드와 사번을 잇는 대조표 |
| `runs/<run 이름>/` | 월간 보고 결과와 검토 기록 |
| `week3/runs/hook.log` | 훅이 거부한 명령과 시각 |

- 실행하는 것은 `hr-risk/scripts/`와 `make-dashboard/scripts/`의 파이썬 스크립트, 훅 스크립트 `scripts/block-share.sh`입니다.
- 훅은 플러그인이 켜져 있는 동안 Claude의 모든 Bash 명령 직전에 명령 글자를 확인합니다. 명령 내용을 외부로 보내지 않습니다.
- 훅은 명령에 적힌 글자만 봅니다. `git add .`처럼 파일 이름이 없는 명령은 막지 못하니 `.gitignore`도 함께 설정하세요.
- `jq`가 없으면 훅이 명령을 막지 못합니다.
- 대시보드에 적은 HR 메모는 그 브라우저에만 저장됩니다. JSON으로 내보내 백업할 수 있습니다.

</details>

## 문제 해결

| 이런 메시지가 나오면 | 이렇게 하세요 |
|---|---|
| `비밀 값 파일 없음` | 이 폴더에서 처음 실행이라면 Claude에게 "처음 실행이야"라고 알려 주세요. 처음이 아니라면 백업한 파일을 `비공개/`에 되돌려 놓으세요. |
| `같은 달 결과 파일이 이미 있습니다` | 덮어써도 된다면 "덮어써도 돼"라고 답하세요. |
| `기준일이 둘 이상` | 한 달 치 데이터만 남긴 엑셀을 넣으세요. |
| `시트는 있는데 필요한 열이 없음` | 메시지에 나온 열을 엑셀에 추가하세요. [필요한 열](#3-엑셀-넣기)을 확인하세요. |
| `점수를 계산할 수 있는 지표가 하나도 없습니다` | 평가, 교육, 설문 시트 중 하나 이상을 넣으세요. |
| `ModuleNotFoundError` | `pip install pandas numpy openpyxl`을 실행하세요. |

새 버전은 아래 순서로 받습니다.

```
/plugin marketplace update hr-team
/plugin update m32k-hr-risk@hr-team
/reload-plugins
```

## 더 알아보기

| 문서 | 내용 |
|---|---|
| [결과 엑셀 규격](hr-risk/references/output_spec.md) | 시트와 열 설명 |
| [기준 만들기 안내](hr-risk/references/baseline_guide.md) | 우리 회사 데이터로 기준을 만드는 방법 |
| [팀 규칙 T1~T7](monthly-report/reference/team_rules.md) | 검토 때 확인하는 규칙 |
| [파일 형식 계약](monthly-report/reference/CONTRACT.md) | 월간 보고가 남기는 JSON 형식 |

<details>
<summary><b>변경 기록</b> (현재 0.4.2)</summary>

<br/>

- **0.4.2** 필수가 아닌 시트가 없을 때 오류로 멈추던 문제 수정, 내부용 화면에서 5명 미만 조직의 상 비율 가림, README 새로 씀
- **0.4.1** 훅 스크립트 실행 권한 수정 (`bash`로 실행)
- **0.4.0** 월간 보고(`monthly-report`), 서브에이전트 3명, 공유·데이터 업로드 차단 훅 추가
- **0.3.0** 식별 정보 검사와 화면 검수를 스크립트로 옮겨 토큰 사용 줄임
- **0.2.0** 대시보드를 결론 먼저 보여 주는 순서로 바꾸고 검증 단계, 근거 점수 상세 추가 (결과 규격 1.3)

</details>

<details>
<summary><b>English summary</b></summary>

<br/>

A Claude plugin built as a prompt-engineering study project. It ranks 90-day voluntary attrition risk (high / medium / low) from a monthly HR Excel file and renders offline HTML dashboards. The `monthly-report` skill delegates analysis, dashboard building and review to three subagents.

- **Not for real use as is.** The default baseline was fitted on synthetic data (cross-validated AUC 0.56). Rebuild it on your own historical data first.
- **Scores are risk rankings, not probabilities.** Do not use them for performance or disciplinary decisions.
- **Privacy.** The bundled scripts make no network requests and keep names and employee IDs out of the results and dashboards. The ID mapping table stays in the local `비공개/` folder. A Bash hook (needs `jq`) blocks `share_dashboard` commands and `git add` / `git commit` commands that name an `.xlsx` file.

</details>

## 라이선스

[MIT](LICENSE)
