# hr-plugin

매월 인사 데이터 엑셀로 퇴직 위험을 상·중·하로 나누고, 그 결과를 브라우저에서 열리는 대시보드로 만드는 Claude Code 플러그인입니다.

## 설치

Python 3과 pandas, openpyxl이 필요합니다.

```
/plugin marketplace add mmssoun01-web/hr-plugin
/plugin install hr-plugin@hr-team
```

## 스킬

| 스킬 | 언제 쓰나 | 나오는 것 |
|---|---|---|
| `/hr-plugin:hr-risk` | 매월 초 인사 데이터 엑셀을 받았을 때 | `퇴직위험_결과_YYYYMM.xlsx`와 요약 |
| `/hr-plugin:make-dashboard` | 위 결과를 화면으로 보거나 공유할 때 | `dashboard.html`(HR 내부용), `dashboard_share.html`(공유용) |
| `/hr-plugin:monthly-report` | 이번 달 HR 보고를 한 번에 할 때 | 서브에이전트 3명(hr-analyst → dashboard-builder → hr-reviewer)이 분석·대시보드·검토를 차례로 하고, 검토 PASS일 때만 완료 |

## 훅

`hooks/hooks.json`이 공유 명령(`share_dashboard`)과 엑셀을 git에 올리는 명령을 막습니다(`scripts/block-share.sh`, jq 필요).

## 주의

- 점수는 HR이 먼저 확인할 순서이며 퇴사 확률이 아닙니다. 개인 평가나 인사 결정의 근거로 쓰지 않습니다.
- 결과에 이름과 사번을 넣지 않습니다. 밖으로 공유할 때는 `dashboard_share.html`만 보냅니다.
- 인사 데이터 엑셀은 이 저장소에 올리지 않습니다.
