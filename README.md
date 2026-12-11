# hr-plugin

매월 인사 데이터 엑셀로 90일 안의 자발적 퇴사 위험을 상/중/하로 나누고, 그 결과를 브라우저 대시보드로 보여 주는 Claude 플러그인이다. 이름·사번 같은 식별 정보는 결과에 넣지 않는다.

## 스킬

| 스킬 | 언제 쓰나 |
|---|---|
| `/hr-plugin:hr-risk` | 매월 초 인사 데이터 엑셀을 넣고 직원·조직별 퇴직 위험 결과 엑셀과 3줄 요약을 만들 때 |
| `/hr-plugin:make-dashboard` | hr-risk 결과 엑셀로 HR 내부용·공유용 HTML 대시보드를 만들 때 |

## 설치

```
/plugin marketplace add M32k/hr-plugin
/plugin install hr-plugin@hr-team
```

## 필요한 것

python3와 아래 패키지가 있어야 한다.

```
pip install pandas numpy openpyxl
```

## 알아 둘 것

- 데이터(입력/ 출력/ 비공개/)는 저장소에 없다. 자기 데이터는 작업 폴더의 입력/에 넣는다.
- 새 폴더에서 처음 돌리면 비밀값이 없어서 멈춘다. 그때만 --init-secret 으로 만든다.
