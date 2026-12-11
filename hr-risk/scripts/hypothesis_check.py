"""가설 검증: 기준일 이전 정보만으로 항목별 퇴사자/잔류자 차이를 본다.

사용법: python hypothesis_check.py <워크북.xlsx> [기준일 YYYY-MM-DD]
기준일을 생략하면 v_employees_current 시트의 as_of 값을 쓴다.
"""
import pandas as pd

import sys
F = sys.argv[1]
S = pd.read_excel(F, sheet_name=None)
if "퇴사라벨" not in S or S["퇴사라벨"]["left"].isna().all():
    raise SystemExit("퇴사 라벨이 없어 가설을 검증할 수 없습니다.")
AS_OF = pd.Timestamp(sys.argv[2] if len(sys.argv) > 2 else S["v_employees_current"]["as_of"].iloc[0])
AS_OF_M = f"{AS_OF:%Y-%m}"
emp = S["v_employees_current"].copy()
emp["employee_id"] = emp["employee_id"].astype(str)
emp = emp.set_index("employee_id")
lab = S["퇴사라벨"].copy()
lab["employee_id"] = lab["employee_id"].astype(str)
y = lab.set_index("employee_id")["left"].reindex(emp.index)

f = pd.DataFrame(index=emp.index)
f["근속"] = emp["tenure_years"]
f["연차부여"] = emp["annual_leave_granted"]
f["연차소진율"] = emp["annual_leave_used"] / emp["annual_leave_granted"]
f["평가_최근"] = emp["last_rating"].map({"S": 5, "A": 4, "B": 3, "C": 2, "D": 1, "E": 0})

# 연봉: 직급 중앙값 대비
med = emp.groupby("grade_level")["base_annual_krw10k"].transform("median")
f["연봉_중앙대비"] = emp["base_annual_krw10k"] / med - 1

# 승진 후 연수 (기준일 이전 승진만)
pa = S["hr_personnel_actions"].copy()
pa["employee_id"] = pa["employee_id"].astype(str)
pa["effective_date"] = pd.to_datetime(pa["effective_date"])
pre = pa[pa.effective_date <= AS_OF]
lastp = pre[pre.action_type == "승진"].groupby("employee_id")["effective_date"].max()
base = lastp.reindex(emp.index).fillna(pd.to_datetime(emp["hire_date"]))
f["승진후연수"] = (AS_OF - base).dt.days / 365.25
f["퇴사이력_기준일이전"] = pre[pre.action_type == "퇴사"].groupby("employee_id").size().reindex(emp.index).fillna(0)

# 근태: 기준일 이전 최근 6개월 / 최근 3개월 vs 그 전 3개월
att = S["v_attendance_monthly"].copy()
att["employee_id"] = att["employee_id"].astype(str)
att = att[att.pay_month.astype(str) <= AS_OF_M].sort_values("pay_month")
last6 = att.groupby("employee_id").tail(6)
g6 = last6.groupby("employee_id")
f["초과근무_6m"] = g6["overtime_hours"].mean()
f["지각_6m"] = g6["late_count"].sum()
f["결근_6m"] = g6["absent_days"].sum()
f["출근율_6m"] = g6["attended_days"].sum() / g6["scheduled_days"].sum()
last3 = att.groupby("employee_id").tail(3).groupby("employee_id")["overtime_hours"].mean()
prev3 = att.groupby("employee_id").tail(6).groupby("employee_id").head(3)
prev3 = prev3.groupby("employee_id")["overtime_hours"].mean()
f["초과근무_추세"] = last3 - prev3

# 연차 신청: 승인 건수, 반려/취소 건수 (기준일 이전 신청만)
lr = S["hr_leave_requests"].copy()
lr["employee_id"] = lr["employee_id"].astype(str)
lr["requested_at"] = pd.to_datetime(lr["requested_at"])
lr = lr[lr.requested_at <= AS_OF]
f["연차승인_건"] = lr[lr.status == "승인"].groupby("employee_id").size().reindex(emp.index).fillna(0)
f["연차반려취소_건"] = lr[lr.status.isin(["반려", "취소"])].groupby("employee_id").size().reindex(emp.index).fillna(0)

# 교육: 기준일 이전 완료 시간
te = S["hr_training_enrollments"].copy()
te["employee_id"] = te["employee_id"].astype(str)
te["completed_at"] = pd.to_datetime(te["completed_at"], errors="coerce")
te = te[(te.status == "완료") & (te.completed_at <= AS_OF)] if (te.status == "완료").any() else te[te.completed_at <= AS_OF]
f["교육시간"] = te.groupby("employee_id")["hours"].sum().reindex(emp.index).fillna(0)

# 당직 횟수 (기준일 이전)
oc = S["hr_oncall_shifts"].copy()
oc["employee_id"] = oc["employee_id"].astype(str)
oc["week_start"] = pd.to_datetime(oc["week_start"])
f["당직_기준일이전"] = oc[oc.week_start <= AS_OF].groupby("employee_id").size().reindex(emp.index).fillna(0)

# 설문 평균 (5점 척도, 기준일 이전 마감 설문만)
sq = S["hr_survey_questions"]
sv = S["hr_surveys"].copy()
sv["closed_at"] = pd.to_datetime(sv["closed_at"])
closed = sv[sv.closed_at <= AS_OF].survey_id
lik = sq[(sq.scale == "likert5") & sq.survey_id.isin(closed)].question_id
sa = S["hr_survey_answers"].copy()
sa["employee_id"] = sa["employee_id"].astype(str)
f["설문평균"] = sa[sa.question_id.isin(lik)].groupby("employee_id")["value"].mean().reindex(emp.index)

# 평가 변화: 기준일까지 확정된 최근 두 평가 주기 비교
pr = S["hr_performance_reviews"].copy()
pr["employee_id"] = pr["employee_id"].astype(str)
rank = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1, "E": 0}
pr["r"] = pr["final_rating"].map(rank)
pr = pr[pd.to_datetime(pr["finalized_at"]) <= AS_OF]
cycles = sorted(pr["cycle_id"].unique())
if len(cycles) >= 2:
    c1, c2 = cycles[-2:]
    h1 = pr[pr.cycle_id == c1].set_index("employee_id")["r"]
    h2 = pr[pr.cycle_id == c2].set_index("employee_id")["r"]
    name = "평가변화_{}to{}".format(*(c[2:].replace("-", "") for c in (c1, c2)))
    f[name] = (h2 - h1).reindex(emp.index)
if cycles:
    f["자기평가_최근"] = pr[pr.cycle_id == cycles[-1]].set_index("employee_id")["self_score"].reindex(emp.index)

# 연봉 인상률 (기준일 이전 최신 보상 변경)
ch = S["hr_compensation_history"].copy()
ch["employee_id"] = ch["employee_id"].astype(str)
ch["effective_from"] = pd.to_datetime(ch["effective_from"])
lastchg = ch[ch.effective_from <= AS_OF].sort_values("effective_from").groupby("employee_id").tail(1)
f["최근_인상률"] = lastchg.set_index("employee_id")["change_pct"].reindex(emp.index).fillna(0)

# ---- 검증 ----
def auc(score, label):
    m = score.notna() & label.notna()
    s, t = score[m], label[m].astype(int)
    p, n = t.sum(), (1 - t).sum()
    if not p or not n:
        return float("nan"), int(p), int(n)  # 한쪽이 0명이면 비교할 수 없다
    r = s.rank()
    return (r[t == 1].sum() - p * (p + 1) / 2) / (p * n), int(p), int(n)

rows = []
for c in f.columns:
    a, p, n = auc(f[c], y)
    d_leave = f.loc[y == 1, c].mean()
    d_stay = f.loc[y == 0, c].mean()
    rows.append({"항목": c, "AUC": round(a, 3), "퇴사자 평균": round(d_leave, 2),
                 "잔류자 평균": round(d_stay, 2), "결측": int(f[c].isna().sum())})
out = pd.DataFrame(rows).sort_values("AUC", key=lambda s: (s - 0.5).abs(), ascending=False)
pd.set_option("display.width", 200)
print(out.to_string(index=False))
print("퇴사자 수:", int(y.sum()), "/ 잔류자:", int((y == 0).sum()))
