"""테스트 데이터 전용: 결과 엑셀이 생성기의 정답 요약(정답_요약.json)과 같은지 대조한다.

실제 일지에는 정답이 없으므로 이 스크립트는 테스트 데이터에서만 의미가 있다.

    .venv\\Scripts\\python.exe check_answer.py
"""

import json
import sys
from pathlib import Path

import pandas as pd

from paths import ensure_outside_project, load_config
from update_reports import TOTAL_FILE, YEAR_DIR

FIELDS = {  # 정답 키 → 결과 요약 열
    "고장 이벤트": "고장 이벤트",
    "해결": "해결",
    "미해결": "미해결",
    "라인정지": "라인정지",
    "미정지": "미정지",
    "고장시간 합계(분)": "고장시간 합계(분)",
    "라인정지시간 합계(분)": "라인정지시간 합계(분)",
    "공동조치": "공동조치(2개 부서 이상)",
    "조업기록만": "조업기록만",
}


def compare(label, summary_row, type_counts, expected, errors):
    checks = [(col, int(summary_row[col]), int(expected[key])) for key, col in FIELDS.items()]
    checks += [(f"{d} 기록", int(summary_row[f"{d} 기록"]), int(n)) for d, n in expected["부서별 기록"].items()]
    for col, got, want in checks:
        ok = got == want
        if not ok:
            errors.append(f"{label} {col}: 결과 {got} / 정답 {want}")
        print(f"  [{'OK ' if ok else '틀림'}] {col}: 결과 {got} / 정답 {want}")
    want_types = {k: int(v) for k, v in expected["유형별 기록"].items()}
    if type_counts == want_types:
        print(f"  [OK ] 부서·이상유형별 기록 수 {len(want_types)}종 모두 일치")
    else:
        for t in sorted(set(type_counts) | set(want_types)):
            if type_counts.get(t, 0) != want_types.get(t, 0):
                errors.append(f"{label} {t}: 결과 {type_counts.get(t, 0)} / 정답 {want_types.get(t, 0)}")
                print(f"  [틀림] {t}: 결과 {type_counts.get(t, 0)} / 정답 {want_types.get(t, 0)}")


def main():
    cfg = load_config()
    out_dir = ensure_outside_project(cfg["output_dir"])
    answer_path = ensure_outside_project(cfg["input_dir"]).parent / "정답_요약.json"
    answer = json.loads(Path(answer_path).read_text(encoding="utf-8"))
    errors = []

    total = pd.read_excel(out_dir / TOTAL_FILE, sheet_name=None)
    summary = total["요약"].astype({"구분": str}).set_index("구분")
    rec = total["정비기록(전체)"]
    rec_year = rec["이벤트번호"].map(total["고장이벤트(전체)"].set_index("이벤트번호")["발생일시"]
                                    .pipe(pd.to_datetime).dt.year)
    for year, expected in sorted(answer.items()):
        print(f"[총취합] {year}년")
        r = rec[rec_year == int(year)]
        types = (r["정비구분"] + "|" + r["이상유형"]).value_counts().to_dict()
        compare(f"총취합 {year}", summary.loc[year], types, expected, errors)

        print(f"[연도별 파일] 고장일지_{year}.xlsx")
        ydata = pd.read_excel(out_dir / YEAR_DIR / f"고장일지_{year}.xlsx", sheet_name=None)
        t = ydata["부서·유형별빈도"]
        ytypes = dict(zip(t["정비구분"] + "|" + t["이상유형"], t["기록수"].astype(int)))
        ysum = ydata["요약"].astype({"구분": str}).set_index("구분").loc[year]
        compare(f"연도별 {year}", ysum, ytypes, expected, errors)

    total_count = sum(int(a["고장 이벤트"]) for a in answer.values())
    got_total = int(summary.loc["합계", "고장 이벤트"])
    print(f"[총취합 합계] 고장 이벤트 결과 {got_total} / 정답 {total_count}")
    if got_total != total_count:
        errors.append("총 합계 불일치")

    print()
    if errors:
        print(f"불일치 {len(errors)}건")
        sys.exit(1)
    print("모든 항목이 정답과 일치합니다(테스트 데이터 기준).")


if __name__ == "__main__":
    main()
