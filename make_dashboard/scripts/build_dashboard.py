"""make_dashboard: hr-risk 결과 엑셀(필수)과 원본 인사 워크북(선택)으로 단일 HTML 대시보드 두 개를 만든다.

사용법:
    python build_dashboard.py <결과.xlsx> [원본.xlsx] [--out 폴더] [--hr-risk-dir 폴더]

출력:
    <out>/<기준일 YYYYMM>/dashboard.html        HR 내부용 (직원별 목록, 로컬 메모)
    <out>/<기준일 YYYYMM>/dashboard_share.html  공유용 (부서별 요약만)

두 HTML 모두 이름과 사번을 넣지 않는다. 직원은 결과 엑셀의 순번으로만 구분한다.
원본 워크북은 인상률, 월별 연장근로 추이, 가설 검증 표에만 쓴다. 쓸 수 없으면 화면에 사유를 적는다.
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import math
import os
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

SKILL_ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = Path(__file__).resolve().parent / "template.html"
RESULT_SHEETS = ("결과", "요약", "검증", "부서", "기준")
GRADES = ("상", "중", "하", "확인 필요")
UNGRADED = "미분류"  # 등급 칸이 비었거나 모르는 값인 사람. 빠뜨리면 전체 인원이 줄어든다
RATING_POINTS = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1, "E": 0}
TREND_MONTHS = 12
SCORE_MONTHS = 6  # hr-risk가 초과근무 점수에 쓰는 최근 개월 수
SHARE_MIN_GROUP = 5  # 공유본에서 부서 평균을 보여 주는 최소 인원

# key, 화면 이름, 결과 엑셀 열, 단위, 위험 방향(+1: 높을수록 위험, -1: 낮을수록 위험), 표시 배율, 묶음
METRICS = [
    ("ot", "월평균 초과근무", "월초과근무", "h", 1, 1, "근무 부담"),
    ("leave", "연차 소진율", "연차소진율", "%", -1, 100, "근무 부담"),
    ("sat", "설문 만족도", "만족도", "점", -1, 1, "만족도·성과"),
    ("rating", "최근 평가", "평가", "점", -1, 1, "만족도·성과"),
    ("tenure", "근속", "근속", "년", 1, 1, "경력"),
    ("promo", "승진 후 경과", "승진후연수", "년", 1, 1, "경력"),
    ("salary", "연봉차이(직급 중앙값 대비)", "연봉차이", "%", -1, 100, "보상"),
    ("raise", "최근 인상률", None, "%", -1, 1, "보상"),
]


@dataclass
class RawInfo:
    """원본 워크북에서 얻은 값. ok가 False면 reason을 화면에 적는다."""

    ok: bool
    reason: str = ""
    raise_by_no: dict[int, float | None] = field(default_factory=dict)
    ot12_by_no: dict[int, list[float | None]] = field(default_factory=dict)
    hypothesis: dict = field(default_factory=dict)


def clean(v):
    """JSON에 넣을 값: NaN은 None, 실수는 소수 셋째 자리까지."""
    if v is None:
        return None
    if isinstance(v, float) and math.isnan(v):
        return None
    if hasattr(v, "item"):
        v = v.item()
    if isinstance(v, float):
        return round(v, 3)
    return v


def load_results(path: Path) -> dict[str, pd.DataFrame]:
    if not path.exists():
        raise SystemExit(f"결과 엑셀이 없습니다: {path}")
    sheets = pd.read_excel(path, sheet_name=None)
    missing = [s for s in RESULT_SHEETS if s not in sheets]
    if missing:
        raise SystemExit(f"hr-risk 결과 엑셀이 아닙니다. 없는 시트: {', '.join(missing)}")
    return sheets


def as_of_from(results: dict[str, pd.DataFrame]) -> pd.Timestamp:
    crit = results["기준"]
    row = crit[crit["항목"] == "기준일"]
    if row.empty:
        raise SystemExit("결과 엑셀 '기준' 시트에 기준일이 없습니다.")
    return pd.Timestamp(str(row["위험 기준"].iloc[0]))


def find_hr_risk_dir(explicit: str | None) -> Path | None:
    candidates = [Path(explicit)] if explicit else []
    candidates.append(SKILL_ROOT.parent / "hr-risk" / "scripts")
    for c in candidates:
        if (c / "risk_score.py").exists():
            return c
    return None


def load_module(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    previous = sys.dont_write_bytecode
    sys.dont_write_bytecode = True  # hr-risk 폴더에 __pycache__를 만들지 않는다
    try:
        spec.loader.exec_module(module)
    finally:
        sys.dont_write_bytecode = previous
    return module


def map_order(sheets: dict, as_of: pd.Timestamp, result: pd.DataFrame, hr_dir: Path) -> list[str] | str:
    """순번 → 사번 대응을 hr-risk와 같은 계산으로 다시 만든다. 맞지 않으면 사유 문자열을 돌려준다."""
    rs = load_module(hr_dir / "risk_score.py", "hr_risk_score")
    feat = rs.build_features(sheets, as_of)
    scored = rs.score(feat)
    if len(feat) != len(result):
        return f"결과({len(result)}명)와 원본({len(feat)}명)의 인원이 다름"
    if result["순번"].tolist() != list(range(1, len(result) + 1)):
        return "결과 엑셀의 순번이 1부터 차례대로가 아님 (행을 다시 정렬했을 수 있음)"
    same = (
        (feat["부서"].to_numpy() == result["부서"].to_numpy())
        & (feat["직급"].to_numpy() == result["직급"].to_numpy())
        & (scored["합계"].to_numpy() == result["합계"].to_numpy())
    )
    if not same.all():
        return f"결과와 원본의 직원 순서가 맞지 않음 ({int((~same).sum())}명 불일치)"
    return list(feat.index)


def run_hypothesis(hr_dir: Path, raw_path: Path, as_of: pd.Timestamp) -> dict:
    script = hr_dir / "hypothesis_check.py"
    if not script.exists():
        return {"ok": False, "reason": "hypothesis_check.py를 찾지 못함"}
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    try:
        proc = subprocess.run([sys.executable, str(script), str(raw_path), f"{as_of:%Y-%m-%d}"], capture_output=True,
                              text=True, encoding="utf-8", timeout=180, env=env)
    except subprocess.TimeoutExpired:
        return {"ok": False, "reason": "가설 검증 스크립트가 시간 안에 끝나지 않음"}
    if proc.returncode != 0:
        # 오류 문구에 사번이나 경로가 섞일 수 있어 화면에는 고정 문구만 넣고, 자세한 내용은 콘솔에만 낸다
        print("가설 검증 스크립트 오류:\n" + proc.stderr.strip(), file=sys.stderr)
        return {"ok": False, "reason": "가설 검증 스크립트 실행 실패 (자세한 내용은 실행 콘솔 참고)"}
    rows, note = [], ""
    for line in proc.stdout.splitlines():
        parts = line.split()
        if line.startswith("퇴사자 수"):
            note = line.strip()
        elif len(parts) == 5 and parts[0] != "항목":
            rows.append({"항목": parts[0], "AUC": clean(float(parts[1])), "퇴사자 평균": clean(float(parts[2])),
                         "잔류자 평균": clean(float(parts[3])), "결측": int(parts[4])})
    if not rows:
        return {"ok": False, "reason": "가설 검증 결과를 읽지 못함"}
    if all(r["AUC"] is None for r in rows):
        return {"ok": False, "reason": "라벨에 퇴사자 또는 잔류자가 한 명도 없어 비교할 수 없음"}
    return {"ok": True, "rows": rows, "note": note}


def load_raw(raw_path: Path | None, as_of: pd.Timestamp, result: pd.DataFrame,
             months: list[str], hr_dir: Path | None) -> RawInfo:
    if raw_path is None:
        return RawInfo(False, "원본 워크북 없음: 결과 엑셀만으로 만든 대시보드입니다")
    if not raw_path.exists():
        return RawInfo(False, f"원본 워크북 파일이 없음: {raw_path.name}")
    if hr_dir is None:
        return RawInfo(False, "hr-risk 스크립트(risk_score.py)를 찾지 못해 결과와 원본을 이을 수 없음")
    sheets = pd.read_excel(raw_path, sheet_name=None)
    need = ("v_employees_current", "v_attendance_monthly", "hr_compensation_history")
    if any(s not in sheets for s in need):
        return RawInfo(False, "원본 워크북에 필요한 시트(직원, 근태, 보상)가 없음")
    raw_as_of = pd.to_datetime(sheets["v_employees_current"]["as_of"].iloc[0])
    if raw_as_of.normalize() != as_of.normalize():
        # 다른 달 데이터가 섞인 대시보드는 혼선을 주므로 아무 파일도 만들지 않고 멈춘다
        raise SystemExit(
            f"기준일 불일치: 결과 엑셀 기준일은 {as_of:%Y-%m-%d}, 원본 인사데이터 기준일은 {raw_as_of:%Y-%m-%d}입니다.\n"
            "대시보드를 만들지 않았습니다. 같은 달의 결과 엑셀과 원본을 함께 넣어 주세요."
        )
    order = map_order(sheets, as_of, result, hr_dir)
    if isinstance(order, str):
        return RawInfo(False, order)
    no_of = {emp_id: i + 1 for i, emp_id in enumerate(order)}

    comp = sheets["hr_compensation_history"].copy()
    comp["employee_id"] = comp["employee_id"].astype(str)
    comp["effective_from"] = pd.to_datetime(comp["effective_from"])
    last = comp[comp["effective_from"] <= as_of].sort_values("effective_from").groupby("employee_id").tail(1)
    raises = last.set_index("employee_id")["change_pct"]

    att = sheets["v_attendance_monthly"].copy()
    att["employee_id"] = att["employee_id"].astype(str)
    att["pay_month"] = att["pay_month"].astype(str).str[:7]
    att = att[att["pay_month"].isin(months)]  # 기준일 이후 달은 months에 없으므로 빠진다
    ot = att.pivot_table(index="employee_id", columns="pay_month", values="overtime_hours", aggfunc="mean")
    ot = ot.reindex(columns=months)

    info = RawInfo(True)
    for emp_id, no in no_of.items():
        info.raise_by_no[no] = clean(raises.get(emp_id))
        info.ot12_by_no[no] = [clean(v) for v in ot.loc[emp_id]] if emp_id in ot.index else [None] * len(months)
    labels = sheets.get("퇴사라벨")
    if labels is None or labels["left"].isna().all():
        info.hypothesis = {"ok": False, "reason": "퇴사 라벨 없음: 기준일 이후 90일이 지나 라벨이 생기면 검증할 수 있음"}
    else:
        info.hypothesis = run_hypothesis(hr_dir, raw_path, as_of)
    return info


def employee_rows(result: pd.DataFrame, raw: RawInfo) -> list[dict]:
    rows = []
    for rec in result.to_dict("records"):
        no = int(rec["순번"])
        m = {key: clean(rec[col]) for key, _, col, *_ in METRICS if col and col != "평가"}
        m["rating"] = RATING_POINTS.get(rec["평가"])
        m["raise"] = raw.raise_by_no.get(no) if raw.ok else None
        rows.append({
            "no": no, "dept": rec["부서"], "level": clean(rec["직급"]),
            "grade": rec["등급"] if rec["등급"] in GRADES else UNGRADED,
            "total": clean(rec["합계"]), "reason": rec["사유"], "rating_letter": clean(rec["평가"]),
            "m": m, "ot12": raw.ot12_by_no.get(no) if raw.ok else None,
        })
    return rows


def mean_std(values: list) -> dict:
    s = pd.Series([v for v in values if v is not None], dtype=float)
    if s.empty:
        return {"mean": None, "std": None}
    return {"mean": clean(s.mean()), "std": clean(s.std(ddof=0))}


def grades_shown(rows: list[dict]) -> list[str]:
    """미분류는 해당하는 사람이 있을 때만 보여 준다."""
    return [*GRADES, UNGRADED] if any(r["grade"] == UNGRADED for r in rows) else list(GRADES)


def share_aggregates(rows: list[dict], depts: list[str], n_months: int) -> dict:
    """공유본에 넣을 집계값. 직원별 값은 넣지 않는다."""
    groups = [{"dept": d, "grade": g, "n": sum(1 for r in rows if r["dept"] == d and r["grade"] == g)}
              for d in depts for g in grades_shown(rows)]
    dept_metrics, dept_ot12 = {}, {}
    for d in depts:
        sub = [r for r in rows if r["dept"] == d]
        if len(sub) < SHARE_MIN_GROUP:
            # 인원이 적은 부서는 평균이 곧 개인 값이 되므로 지표와 추이를 넣지 않는다
            dept_metrics[d] = {"_n": len(sub), "_suppressed": True}
            continue
        dept_metrics[d] = {k: mean_std([r["m"][k] for r in sub])["mean"] for k, *_ in METRICS}
        dept_metrics[d]["_n"] = len(sub)
        if sub[0]["ot12"] is not None:
            dept_ot12[d] = [mean_std([r["ot12"][i] for r in sub])["mean"] for i in range(n_months)]
    return {"groups": groups, "dept_metrics": dept_metrics, "dept_ot12": dept_ot12}


def build_payload(results: dict[str, pd.DataFrame], raw: RawInfo, as_of: pd.Timestamp,
                  months: list[str], mode: str) -> dict:
    result = results["결과"]
    rows = employee_rows(result, raw)
    depts = sorted(result["부서"].dropna().unique().tolist())
    dept_sheet = [{"dept": r["부서"], "n": clean(r["인원"]), "high": clean(r["상인원"]),
                   "share": clean(r["상 비율"]), "grade": r["조직 등급"]}
                  for r in results["부서"].to_dict("records")]
    validation = [{k: clean(v) for k, v in r.items()} for r in results["검증"].to_dict("records")]
    criteria = [{k: ("" if clean(v) is None else clean(v)) for k, v in r.items()}
                for r in results["기준"].to_dict("records")]
    payload = {
        "mode": mode,
        "as_of": f"{as_of:%Y-%m-%d}",
        "total": len(rows),
        "grades": grades_shown(rows),
        "depts": depts,
        "dept_sheet": dept_sheet,
        "metrics": [{"key": k, "label": lab, "unit": u, "dir": d, "scale": sc, "group": grp}
                    for k, lab, _, u, d, sc, grp in METRICS],
        "company": {k: mean_std([r["m"][k] for r in rows]) for k, *_ in METRICS},
        "months": months,
        "score_months": months[-SCORE_MONTHS:],
        "raw": {"ok": raw.ok, "reason": raw.reason},
        "validation": validation,
        "criteria": criteria,
        "hypothesis": raw.hypothesis if raw.ok else {"ok": False, "reason": raw.reason},
    }
    if mode == "internal":
        payload["rows"] = rows
    else:
        payload.update(share_aggregates(rows, depts, len(months)))
    return payload


def render(payload: dict) -> str:
    data = json.dumps(payload, ensure_ascii=False).replace("<", "\\u003c")
    template = TEMPLATE.read_text(encoding="utf-8")
    if "__DASHBOARD_DATA__" not in template:
        raise SystemExit("template.html에 데이터 자리(__DASHBOARD_DATA__)가 없습니다.")
    return template.replace("__DASHBOARD_DATA__", data)


def build(result_path: Path, raw_path: Path | None = None, out_dir: Path | None = None,
          hr_risk_dir: str | None = None) -> tuple[Path, Path, RawInfo]:
    results = load_results(result_path)
    as_of = as_of_from(results)
    months = [str(p) for p in pd.period_range(end=as_of.to_period("M"), periods=TREND_MONTHS, freq="M")]
    raw = load_raw(raw_path, as_of, results["결과"], months, find_hr_risk_dir(hr_risk_dir))
    target = (out_dir or SKILL_ROOT / "output") / f"{as_of:%Y%m}"
    target.mkdir(parents=True, exist_ok=True)
    internal = target / "dashboard.html"
    share = target / "dashboard_share.html"
    pages = {internal: render(build_payload(results, raw, as_of, months, "internal")),
             share: render(build_payload(results, raw, as_of, months, "share"))}
    check_no_identifiers(pages.values(), raw_path)
    for path, html in pages.items():
        path.write_text(html, encoding="utf-8")
    return internal, share, raw


def check_no_identifiers(pages, raw_path: Path | None) -> None:
    """원본이 있으면, 완성된 HTML에 원본의 이름·사번이 하나라도 있으면 저장하지 않고 멈춘다."""
    if raw_path is None or not raw_path.exists():
        return
    try:
        emp = pd.read_excel(raw_path, sheet_name="v_employees_current", usecols=["employee_id", "name"])
    except ValueError:
        return  # 이름·사번 열이 없는 원본이면 검사할 값이 없다
    idents = {str(v) for v in pd.concat([emp["employee_id"], emp["name"]]).dropna()}
    for html in pages:
        if any(i in html for i in idents):
            raise SystemExit("HTML에 이름 또는 사번이 들어가 저장하지 않았습니다. 결과 엑셀 내용을 확인하세요.")


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="hr-risk 결과로 퇴직 위험 대시보드 HTML을 만든다.")
    parser.add_argument("result", help="hr-risk 결과 엑셀 (퇴직위험_결과_YYYYMM.xlsx)")
    parser.add_argument("raw", nargs="?", help="같은 달 원본 인사 워크북 (선택)")
    parser.add_argument("--out", help="출력 폴더 (기본: make_dashboard/output)")
    parser.add_argument("--hr-risk-dir", help="hr-risk scripts 폴더 (기본: 자동 탐색)")
    args = parser.parse_args(argv)
    internal, share, raw = build(Path(args.result), Path(args.raw) if args.raw else None,
                                 Path(args.out) if args.out else None, args.hr_risk_dir)
    print(f"내부용: {internal}")
    print(f"공유용: {share}")
    print("원본 데이터: " + ("사용함" if raw.ok else f"쓰지 않음 ({raw.reason})"))
    print("점수는 확인 순서를 정하는 순위이며 퇴사 확률이 아닙니다.")


if __name__ == "__main__":
    main()
