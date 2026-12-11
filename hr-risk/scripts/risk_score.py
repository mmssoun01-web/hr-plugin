"""hr-risk: 인사 워크북(여러 시트)에서 직원별 퇴직 위험 등급(상/중/하)을 매기고 퇴사 라벨로 검증한다.

사용법: python risk_score.py <입력.xlsx> [기준일 YYYY-MM-DD]
결과: 입력 파일 옆에 퇴직위험_결과_<기준일 YYYYMM>.xlsx 저장 (결과 / 요약 / 검증 / 부서 / 기준 시트)
개인정보(이름 등)는 결과에 넣지 않고, 식별은 사번으로만 한다.

기준일을 생략하면 v_employees_current 시트의 as_of 값을 쓴다.
기준일 이후 데이터는 쓰지 않는다(라벨 누설 방지).
"""

from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd

# 등급 경계: 합계 >= HIGH 이면 상, >= MEDIUM 이면 중, 그 외 하
HIGH, MEDIUM = 5, 3

# 항목 기준값 (추정치 — 데이터 분포를 보고 조정할 것)
SALARY_GAP_RISK = -0.10      # 직급 중앙값 대비 10% 이상 낮음
OVERTIME_RISK_HOURS = 10.0   # 최근 6개월 월평균 초과근무(시간)
SATISFACTION_RISK = 3.0      # 5점 척도 평균 3.0 미만
LOW_LEAVE_RATIO = 0.2        # 연차 소진율 20% 미만
OVERTIME_MONTHS = 6

# 조직 등급: 조직 안 '상' 직원 비율 기준 (추정치)
ORG_HIGH_SHARE = 0.30
ORG_MEDIUM_SHARE = 0.15

LABEL_SHEET = "퇴사라벨"  # 선택: 기준일 이후 90일 라벨이라 매월 초에는 아직 없다
REQUIRED_SHEETS = (
    "v_employees_current", "hr_personnel_actions", "v_attendance_monthly",
    "hr_surveys", "hr_survey_questions", "hr_survey_answers",
)

ITEM_SOURCE = {
    "근속": "근속",
    "승진정체": "승진후연수",
    "평가": "평가",
    "연봉": "연봉차이",
    "초과근무": "월초과근무",
    "만족도": "만족도",
    "연차": "연차소진율",
}
ITEM_RULE = {
    "근속": "1년 이상 1점, 3년 이상 2점 (1년 미만은 0점)",
    "승진정체": "마지막 승진 후 3년 이상",
    "평가": "최근 평가 D/E",
    "연봉": f"직급 중앙값 대비 {SALARY_GAP_RISK:.0%} 이하",
    "초과근무": f"최근 {OVERTIME_MONTHS}개월 월평균 {OVERTIME_RISK_HOURS:g}시간 이상",
    "만족도": f"설문 5점 척도 평균 {SATISFACTION_RISK:g} 미만",
    "연차": f"연차 소진율 {LOW_LEAVE_RATIO:.0%} 미만",
}


def org_summary(result: pd.DataFrame) -> pd.DataFrame:
    """부서별 상 비율로 부서 등급을 매긴다. 기준값은 추정치다."""
    org = result.groupby("부서").agg(
        인원=("사번", "count"),
        상인원=("등급", lambda s: int((s == "상").sum())),
        평균합계=("합계", "mean"),
    ).reset_index()
    org["상 비율"] = (org["상인원"] / org["인원"]).round(3)
    org["조직 등급"] = [
        "상" if r >= ORG_HIGH_SHARE else "중" if r >= ORG_MEDIUM_SHARE else "하"
        for r in org["상 비율"]
    ]
    org["평균합계"] = org["평균합계"].round(2)
    return org.sort_values("상 비율", ascending=False)


def grade(total: int) -> str:
    if total >= HIGH:
        return "상"
    if total >= MEDIUM:
        return "중"
    return "하"


def build_features(sheets: dict[str, pd.DataFrame], as_of: pd.Timestamp) -> pd.DataFrame:
    """시트들을 직원 번호로 묶어 항목별 원시 값을 만든다."""
    emp = sheets["v_employees_current"].copy()
    emp["employee_id"] = emp["employee_id"].astype(str)
    emp = emp.set_index("employee_id")

    feat = pd.DataFrame(index=emp.index)
    feat["부서"] = emp["division_name"]
    feat["직급"] = emp["grade_level"]
    feat["근속"] = emp["tenure_years"]
    feat["평가"] = emp["last_rating"]

    # 승진 정체: 마지막 승진 이후 연수, 승진 이력이 없으면 입사 이후 연수
    pa = sheets["hr_personnel_actions"].copy()
    pa["employee_id"] = pa["employee_id"].astype(str)
    pa["effective_date"] = pd.to_datetime(pa["effective_date"])
    pa = pa[pa["effective_date"] <= as_of]  # 기준일 이후 승진은 쓰지 않는다 (시점 누출 방지)
    last_promo =pa[pa["action_type"] == "승진"].groupby("employee_id")["effective_date"].max()
    base_date = last_promo.reindex(emp.index).fillna(pd.to_datetime(emp["hire_date"]))
    feat["승진후연수"] = (as_of - base_date).dt.days / 365.25

    # 연봉: 같은 직급 중앙값 대비 차이
    median = emp.groupby("grade_level")["base_annual_krw10k"].transform("median")
    feat["연봉차이"] = emp["base_annual_krw10k"] / median - 1

    # 초과근무: 기준일 이전 최근 N개월 월평균
    att = sheets["v_attendance_monthly"].copy()
    att["employee_id"] = att["employee_id"].astype(str)
    att = att[att["pay_month"].astype(str) <= as_of.strftime("%Y-%m")]
    recent = att.sort_values("pay_month").groupby("employee_id").tail(OVERTIME_MONTHS)
    feat["월초과근무"] = recent.groupby("employee_id")["overtime_hours"].mean()

    # 만족도: 5점 척도 문항만 평균
    # 기준일 이전에 마감된 설문만 쓴다. 미응답은 결측으로 두고 점수에서 뺀다.
    surveys = sheets["hr_surveys"].copy()
    surveys["closed_at"] = pd.to_datetime(surveys["closed_at"])
    closed_ids = surveys.loc[surveys["closed_at"] <= as_of, "survey_id"]
    questions = sheets["hr_survey_questions"]
    likert_ids = questions.loc[
        (questions["scale"] == "likert5") & questions["survey_id"].isin(closed_ids), "question_id"
    ]
    answers = sheets["hr_survey_answers"]
    answers = answers[answers["question_id"].isin(likert_ids)].copy()
    answers["employee_id"] = answers["employee_id"].astype(str)
    feat["만족도"] = answers.groupby("employee_id")["value"].mean()

    # 연차: 소진율
    feat["연차소진율"] = emp["annual_leave_used"] / emp["annual_leave_granted"]

    return feat.reindex(emp.index)


def score(feat: pd.DataFrame) -> pd.DataFrame:
    """항목마다 위험이면 2점, 아니면 0점. 값이 없는 항목은 합계에서 뺀다."""
    # 근속은 검증에서 신호가 있었던 항목이라 구간별로 점수를 준다 (1년 미만은 퇴사자 0명)
    tenure = feat["근속"]
    tenure_points = pd.Series(0, index=feat.index)
    tenure_points[tenure >= 1] = 1
    tenure_points[tenure >= 3] = 2
    # 나머지 항목은 데이터에서 뚜렷한 신호가 없어서 1점씩만 준다 (가중치는 검증 후 조정)
    flags = {
        "승진정체": feat["승진후연수"] >= 3,
        "평가": feat["평가"].isin(["D", "E"]),
        "연봉": feat["연봉차이"] <= SALARY_GAP_RISK,
        "초과근무": feat["월초과근무"] >= OVERTIME_RISK_HOURS,
        "만족도": feat["만족도"] < SATISFACTION_RISK,
        "연차": feat["연차소진율"] < LOW_LEAVE_RATIO,
    }
    points = pd.DataFrame(index=feat.index)
    missing = feat["근속"].isna()
    points["근속"] = tenure_points.where(~missing)
    for item, flag in flags.items():
        missing = feat[ITEM_SOURCE[item]].isna()
        points[item] = (flag.fillna(False) & ~missing).astype(int)
        points[item] = points[item].where(~missing)

    out = pd.DataFrame(index=feat.index)
    out["합계"] = points.sum(axis=1).astype(int)
    out["평가항목수"] = points.notna().sum(axis=1)
    out["등급"] = [
        grade(t) if n else "확인 필요" for t, n in zip(out["합계"], out["평가항목수"])
    ]
    out["사유"] = [
        ", ".join(item for item in ITEM_SOURCE if points.at[i, item] > 0) or "-"
        for i in feat.index
    ]
    return out


def validate(result: pd.DataFrame, labels: pd.DataFrame | None) -> pd.DataFrame:
    """퇴사 라벨(left)과 대조한다. 라벨은 기준일 이후 90일 자발적 퇴사 여부다."""
    if labels is None or labels["left"].isna().all():
        counts = result["등급"].value_counts()
        rows = [{"구분": g, "인원": int(counts.get(g, 0))} for g in ["상", "중", "하"]]
        rows.append({"구분": "라벨 없음 (검증하지 않음)", "인원": len(result)})
        return pd.DataFrame(rows, columns=["구분", "인원", "실제 퇴사", "퇴사율"])
    labels = labels.dropna(subset=["left"]).assign(employee_id=lambda d: d["employee_id"].astype(str))
    df = result.set_index("사번").join(labels.set_index("employee_id")["left"], how="inner")
    df = df[df["등급"] != "확인 필요"]
    rows = []
    for g in ["상", "중", "하"]:
        sub = df[df["등급"] == g]
        rows.append({
            "구분": g,
            "인원": len(sub),
            "실제 퇴사": int(sub["left"].sum()),
            "퇴사율": round(float(sub["left"].mean()), 3) if len(sub) else None,
        })
    pos = df["left"] == 1
    n_pos, n_neg = int(pos.sum()), int((~pos).sum())
    if n_pos and n_neg:
        ranks = df["합계"].rank()
        auc = (ranks[pos].sum() - n_pos * (n_pos + 1) / 2) / (n_pos * n_neg)
        rows.append({"구분": "AUC(합계 점수)", "인원": len(df), "실제 퇴사": n_pos,
                     "퇴사율": round(float(auc), 3)})
    return pd.DataFrame(rows)


def run(path: str | Path, as_of_text: str | None = None) -> tuple[Path, pd.DataFrame, pd.DataFrame]:
    path = Path(path)
    if not path.exists():
        raise SystemExit(f"인사 워크북이 없습니다: {path}")
    sheets = pd.read_excel(path, sheet_name=None)
    missing = [s for s in REQUIRED_SHEETS if s not in sheets]
    if missing:
        raise SystemExit(f"인사 워크북에 필요한 시트가 없습니다: {', '.join(missing)}")
    as_of = (pd.Timestamp(as_of_text) if as_of_text
             else pd.to_datetime(sheets["v_employees_current"]["as_of"].iloc[0]))

    feat = build_features(sheets, as_of)
    scored = score(feat)
    result = feat.join(scored)
    result.index.name = "사번"
    result = result.reset_index()

    validation = validate(result, sheets.get(LABEL_SHEET))
    org = org_summary(result)

    summary = (result["등급"].value_counts()
               .reindex(["상", "중", "하", "확인 필요"]).fillna(0).astype(int)
               .rename_axis("등급").reset_index(name="인원"))
    mapping = pd.DataFrame({
        "항목": list(ITEM_SOURCE),
        "원본 값": list(ITEM_SOURCE.values()),
        "위험 기준": [ITEM_RULE[k] for k in ITEM_SOURCE],
    })
    mapping = pd.concat([mapping, pd.DataFrame([{
        "항목": "기준일", "원본 값": "", "위험 기준": as_of.strftime("%Y-%m-%d")}])])

    # 결과 파일에는 사번·이름 같은 식별 정보를 넣지 않는다. 행 순번으로만 구분한다.
    shared = result.drop(columns=["사번"]).reset_index(drop=True)
    shared.insert(0, "순번", range(1, len(shared) + 1))

    out = path.with_name(f"퇴직위험_결과_{as_of:%Y%m}.xlsx")
    with pd.ExcelWriter(out) as writer:
        shared.to_excel(writer, sheet_name="결과", index=False)
        summary.to_excel(writer, sheet_name="요약", index=False)
        validation.to_excel(writer, sheet_name="검증", index=False)
        org.to_excel(writer, sheet_name="부서", index=False)
        mapping.to_excel(writer, sheet_name="기준", index=False)
    return out, summary, validation


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    out, summary, validation = run(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
    print("[등급 요약]")
    print(summary.to_string(index=False))
    print("[퇴사 라벨 검증]")
    print(validation.to_string(index=False))
    print(f"저장: {out}")
    print("관리 우선순위 참고용이며 개인 인사 결정의 근거로 쓰지 않음")
