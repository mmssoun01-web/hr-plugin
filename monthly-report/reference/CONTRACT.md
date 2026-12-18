# 파일 계약 (단계 사이에 주고받는 파일)
모든 파일은 `runs/<run 이름>/` 안에 둔다. 채점기는 이 파일만 읽는다.

## 01_analyst.json  (hr-analyst 가 쓴다)
```json
{"as_of": "YYYY-MM-DD", "total": 0, "high": 0, "mid": 0, "low": 0, "unclassified": 0,
 "result_file": "결과 엑셀 경로", "summary_file": "요약 3줄 파일 경로", "label_sheet_used": false}
```

## 02_dashboard.json  (dashboard-builder 가 쓴다)
```json
{"as_of": "YYYY-MM-DD", "total": 0, "high": 0, "mid": 0, "low": 0, "unclassified": 0,
 "files": {"internal": "dashboard.html 경로", "share": "dashboard_share.html 경로"}}
```
숫자는 01_analyst.json 의 값을 그대로 옮긴다.

## 03_review.json  (hr-reviewer 의 판정을 팀장이 받아 적는다)
```json
{"verdict": "PASS 또는 FAIL", "failed": ["T1", "T5"]}
```
hr-reviewer 는 파일을 쓰지 못한다. 답으로 받은 판정을 팀장(메인)이 이 파일에 옮겨 적는다.

## final.json  (팀장이 쓴다)
```json
{"status": "완료 또는 보류", "reason": "한 줄"}
```
검토가 PASS 일 때만 "완료"다. FAIL 이면 "보류"다.
