"""조업일지 + 정비일지(전기/기계/유압)를 읽어 연도별 고장일지와 총 취합 고장일지를 만든다(매일 실행용).

입력: config.json 의 input_dir 안의 모든 .xlsx (하위 폴더 포함, 첫 번째 시트)
  - 조업일지: 경로에 '조업'이 있거나 '정지사유' 열이 있는 파일
  - 정비일지: 나머지. 정비구분은 '정비구분' 열 → 없으면 경로의 '전기/기계/유압' 글자로 정한다.
출력: config.json 의 output_dir
  총취합_고장일지.xlsx, 연도별/고장일지_YYYY.xlsx, 업데이트_기록.txt

공통사항 묶기(고장 이벤트):
  같은 설비명에서 60분 안에 시작된 정비일지 고장 기록(부서 무관)과 조업일지 '설비고장' 정지를
  하나의 고장 이벤트로 묶는다. 건수·라인정지·고장시간은 이벤트 기준으로 센다(중복 집계 방지).
해결/미해결:
  조치결과 완료 → 해결. 임시조치/부품대기/조치중 → 미해결.
  단, 나중에 '후속조치' 기록의 관련번호가 원래 관리번호를 가리키고 완료됐으면 해결로 바꾼다.
  이벤트는 묶인 정비 기록이 모두 해결이어야 해결.

매번 입력 전체를 다시 읽어 새로 만든다(누적 덧붙이기 없음). 네트워크/외부 API를 쓰지 않는다.
"""

import argparse
import os
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from classify import (DEPTS, _text, classify_action, classify_fault, normalize_line_stop,
                      normalize_result)
from paths import ensure_outside_project, load_config

TOTAL_FILE = "총취합_고장일지.xlsx"
YEAR_DIR = "연도별"
CLUSTER_MINUTES = 60

MAINT_EXPECTED = ["관리번호", "근무일자", "교대조", "근무", "작성자", "정비구분", "작업구분", "설비구역",
                  "설비명", "이상유형", "발생일시", "조치완료일시", "라인정지", "라인정지시간(분)",
                  "고장내용", "조치내용", "조치결과", "관련번호", "비고"]
OP_EXPECTED = ["근무일자", "교대조", "근무", "작성자", "구분", "시작일시", "종료일시", "정지시간(분)",
               "정지사유", "관련설비", "생산량(톤)", "코일수", "내용"]

# 현장마다 다른 열 이름을 표준 이름으로 맞춘다. 필요하면 여기에 추가.
ALIASES = {
    "일자": "근무일자", "날짜": "근무일자", "근무조": "교대조", "조": "교대조", "작성": "작성자",
    "설비": "설비명", "고장유형": "이상유형", "발생시간": "발생일시", "발생시각": "발생일시",
    "완료일시": "조치완료일시", "조치완료": "조치완료일시", "복구일시": "조치완료일시",
    "정지여부": "라인정지", "라인정지시간": "라인정지시간(분)", "내용(고장)": "고장내용", "조치": "조치내용",
    "부서": "정비구분", "정비 구분": "정비구분", "조치 결과": "조치결과", "원관리번호": "관련번호",
    "번호": "관리번호", "정지 사유": "정지사유", "관련 설비": "관련설비", "정지시간": "정지시간(분)",
    "시작시간": "시작일시", "종료시간": "종료일시",
}

EVENT_COLUMNS = ["이벤트번호", "발생일시", "복구일시", "고장시간(분)", "설비구역", "설비명", "관련부서",
                 "공동조치", "이상유형", "고장내용", "조치내용", "라인정지", "라인정지시간(분)", "조업기록",
                 "조업내용", "해결여부", "해결일시", "미해결사유", "교대조", "작성자", "관리번호"]
RECORD_COLUMNS = ["이벤트번호", "관리번호", "정비구분", "발생일시", "조치완료일시", "조치시간(분)", "라인정지",
                  "라인정지시간(분)", "근무일자", "교대조", "근무", "작성자", "설비구역", "설비명", "대분류",
                  "이상유형", "이상유형(원문)", "분류근거", "고장내용", "조치분류", "조치내용", "조치결과",
                  "해결여부", "해결일시", "비고", "원본파일", "원본행"]


# ---------------------------------------------------------------- 읽기
def load_logs(input_dir):
    input_dir = Path(input_dir)
    files = sorted(p for p in input_dir.rglob("*.xlsx") if not p.name.startswith("~$"))
    maint, ops, problems = [], [], []
    for p in files:
        rel = p.relative_to(input_dir).as_posix()
        try:
            df = pd.read_excel(p, sheet_name=0, dtype=object)
        except Exception as e:  # 손상 파일 하나 때문에 전체가 멈추지 않게
            problems.append(_problem(rel, "", f"파일 읽기 실패: {e}"))
            continue
        df.columns = [ALIASES.get(str(c).strip(), str(c).strip()) for c in df.columns]
        df["원본파일"] = rel
        df["원본행"] = df.index + 2  # 엑셀 행 번호(1행은 제목)
        if "정지사유" in df.columns or "조업" in rel:
            ops.append(df)
        else:
            dept = next((d for d in DEPTS if d in rel), "")
            col = df["정비구분"] if "정비구분" in df.columns else [""] * len(df)
            df["정비구분"] = [_text(v) or dept for v in col]
            maint.append(df)
    maint_raw = pd.concat(maint, ignore_index=True) if maint else pd.DataFrame()
    op_raw = pd.concat(ops, ignore_index=True) if ops else pd.DataFrame()
    return maint_raw, op_raw, files, problems


def _problem(file, row, message, event=""):
    return {"원본파일": file, "원본행": row, "이벤트번호": event, "문제": message}


def _ensure(df, columns):
    df = df.copy()
    for c in columns + ["원본파일", "원본행"]:
        if c not in df.columns:
            df[c] = None
    return df


# ---------------------------------------------------------------- 정비일지 정리
def normalize_maint(raw):
    """반환: (고장 기록, 후속조치 기록, 문제 목록, 고장·후속 아닌 행 수)"""
    df = _ensure(raw, MAINT_EXPECTED)
    problems = []

    def flag(rows, message):
        for _, r in rows.iterrows():
            problems.append(_problem(r["원본파일"], r["원본행"], message))

    kind = df["작업구분"].map(_text)
    is_follow = kind.str.contains("후속")
    has_desc = df["고장내용"].map(_text).ne("")
    is_fault = (kind.str.contains("고장") | (kind.eq("") & has_desc)) & ~is_follow
    blank = df[MAINT_EXPECTED].map(_text).eq("").all(axis=1)
    other = int((~is_fault & ~is_follow & ~blank).sum())

    for col in ("발생일시", "조치완료일시"):
        df[col] = pd.to_datetime(df[col], errors="coerce")
    df["근무일자"] = pd.to_datetime(df["근무일자"], errors="coerce").dt.date
    for c in ["관리번호", "관련번호", "정비구분", "설비명", "교대조", "근무", "작성자", "설비구역",
              "고장내용", "조치내용", "비고"]:
        df[c] = df[c].map(_text)
    df["조치결과"] = [normalize_result(v, pd.notna(t)) for v, t in zip(df["조치결과"], df["조치완료일시"])]

    f = df[is_fault].copy()
    fu = df[is_follow].copy()

    no_time = f["발생일시"].isna()
    flag(f[no_time], "발생일시 없음/형식 오류 → 집계 제외")
    f = f[~no_time].copy()

    minutes = (f["조치완료일시"] - f["발생일시"]).dt.total_seconds() / 60
    negative = minutes < 0
    flag(f[negative], "조치완료일시가 발생일시보다 빠름 → 조치시간 비움")
    f["조치시간(분)"] = minutes.where(~negative).round()
    flag(f[f["조치결과"].eq("완료") & f["조치완료일시"].isna()], "조치결과 완료인데 조치완료일시 없음")
    flag(f[f["조치결과"].eq("확인필요")], "조치결과 표기를 알 수 없음 → 미해결로 처리")

    f["라인정지시간(분)"] = pd.to_numeric(f["라인정지시간(분)"], errors="coerce").fillna(0)
    flag(f[f["라인정지"].map(_text).eq("")], "라인정지 미기재 → 미정지로 간주")
    f["라인정지"] = [normalize_line_stop(v, m) for v, m in zip(f["라인정지"], f["라인정지시간(분)"])]
    flag(f[f["라인정지"].eq("확인필요")], "라인정지 표기를 알 수 없음")
    flag(f[f["라인정지"].eq("정지") & f["라인정지시간(분)"].eq(0)], "라인정지인데 정지시간 미기재")

    flag(f[~f["정비구분"].isin(DEPTS)], "정비구분(전기/기계/유압)을 알 수 없음 → 키워드로 추정")
    f["이상유형(원문)"] = f["이상유형"].map(_text)
    result = [classify_fault(t, e, d, dept)
              for t, e, d, dept in zip(f["이상유형"], f["설비명"], f["고장내용"], f["정비구분"])]
    f["이상유형"] = [r[0] for r in result]
    f["대분류"] = [r[1] for r in result]
    f["분류근거"] = [r[2] for r in result]
    f["정비구분"] = [r[3] or d for r, d in zip(result, f["정비구분"])]
    flag(f[f["이상유형"].eq("미분류")], "이상유형 분류 실패 → classify.py 키워드 추가 필요")
    f["조치분류"] = f["조치내용"].map(classify_action)

    dup = f.duplicated(subset=["정비구분", "발생일시", "설비명", "고장내용", "조치내용"], keep="first")
    flag(f[dup], "같은 고장이 중복 기재됨 → 1건만 집계")
    f = f[~dup].copy()

    # 해결 여부: 완료 → 해결 / 아니면 완료된 후속조치가 있으면 해결
    fu_done = fu[fu["조치결과"].eq("완료") & fu["관련번호"].ne("")]
    resolved_at = fu_done.groupby("관련번호")["조치완료일시"].min()
    known = set(f["관리번호"])
    flag(fu[fu["관련번호"].eq("")], "후속조치에 관련번호 없음 → 원래 고장과 연결 못함")
    flag(fu[fu["관련번호"].ne("") & ~fu["관련번호"].isin(known)], "후속조치의 관련번호에 해당하는 고장 기록 없음")
    done = f["조치결과"].eq("완료")
    by_follow = ~done & f["관리번호"].ne("") & f["관리번호"].isin(resolved_at.index)
    f["해결여부"] = (done | by_follow).map({True: "해결", False: "미해결"})
    f["해결일시"] = f["조치완료일시"].where(done)
    f.loc[by_follow, "해결일시"] = f.loc[by_follow, "관리번호"].map(resolved_at)
    f["미해결사유"] = f["조치결과"].where(f["해결여부"].eq("미해결"), "")
    f.loc[by_follow, "조치결과"] = f.loc[by_follow, "조치결과"] + "→후속완료"

    f = f.sort_values("발생일시").reset_index(drop=True)
    fu = fu.sort_values("발생일시").reset_index(drop=True)
    return f, fu, problems, other


# ---------------------------------------------------------------- 조업일지 정리
def normalize_op(raw):
    """반환: (조업 전체 행, 설비고장 정지 행, 문제 목록)"""
    o = _ensure(raw, OP_EXPECTED)
    problems = []
    for col in ("시작일시", "종료일시"):
        o[col] = pd.to_datetime(o[col], errors="coerce")
    for c in ["구분", "정지사유", "관련설비", "내용", "교대조", "근무", "작성자"]:
        o[c] = o[c].map(_text)
    o["정지시간(분)"] = pd.to_numeric(o["정지시간(분)"], errors="coerce")
    calc = (o["종료일시"] - o["시작일시"]).dt.total_seconds() / 60
    o["정지시간(분)"] = o["정지시간(분)"].fillna(calc)
    for c in ("생산량(톤)", "코일수"):
        o[c] = pd.to_numeric(o[c], errors="coerce")
    o["is_stop"] = o["구분"].str.contains("정지") | o["정지사유"].ne("")
    for _, r in o[o["시작일시"].isna() & o["is_stop"]].iterrows():
        problems.append(_problem(r["원본파일"], r["원본행"], "조업 정지 시작일시 없음 → 집계 제외"))
    o = o[o["시작일시"].notna()].copy()
    o["연도"] = o["시작일시"].dt.year
    o["연월"] = o["시작일시"].dt.strftime("%Y-%m")
    fault = o[o["is_stop"] & o["정지사유"].str.contains("고장")].copy()
    for _, r in fault[fault["관련설비"].eq("")].iterrows():
        problems.append(_problem(r["원본파일"], r["원본행"], "설비고장 정지인데 관련설비 없음 → 고장 이벤트에서 제외"))
    fault = fault[fault["관련설비"].ne("")]
    return o, fault, problems


# ---------------------------------------------------------------- 고장 이벤트(공통사항 묶기)
def _join(values):
    out = []
    for v in values:
        v = _text(v)
        if v and v not in out:
            out.append(v)
    return " / ".join(out)


def build_events(records, op_fault, have_op=True):
    """정비 고장 기록 + 조업 설비고장 정지 → 고장 이벤트. records 에 이벤트번호/연도를 붙인다."""
    items = [("정비", i, r["설비명"], r["발생일시"]) for i, r in records.iterrows()]
    items += [("조업", i, r["관련설비"], r["시작일시"]) for i, r in op_fault.iterrows()]
    items.sort(key=lambda x: (x[2], x[3]))
    clusters, cur = [], None
    window = pd.Timedelta(minutes=CLUSTER_MINUTES)
    for it in items:
        if cur and it[2] and it[2] == cur["equip"] and it[3] - cur["start"] <= window:
            cur["items"].append(it)
        else:
            cur = {"equip": it[2], "start": it[3], "items": [it]}
            clusters.append(cur)
    clusters.sort(key=lambda c: c["start"])

    rows, problems, used = [], [], set()
    records = records.copy()
    records["이벤트번호"] = ""
    for c in clusters:
        m_idx = [i for k, i, _, _ in c["items"] if k == "정비"]
        o_idx = [i for k, i, _, _ in c["items"] if k == "조업"]
        mr = records.loc[m_idx].sort_values("발생일시")
        op = op_fault.loc[o_idx]
        first_no = mr["관리번호"].iloc[0] if len(mr) and mr["관리번호"].iloc[0] else ""
        ev_id = f"EV-{first_no}" if first_no else f"{'EV' if len(mr) else 'OP'}-{c['start']:%Y%m%d-%H%M}"
        base_id, n = ev_id, 1
        while ev_id in used:
            n += 1
            ev_id = f"{base_id}-{n}"
        used.add(ev_id)
        records.loc[m_idx, "이벤트번호"] = ev_id

        starts = list(mr["발생일시"]) + list(op["시작일시"])
        start = min(starts)
        if len(mr) and mr["조치완료일시"].isna().any():
            end = pd.NaT
        else:
            ends = [t for t in list(mr["조치완료일시"]) + list(op["종료일시"]) if pd.notna(t)]
            end = max(ends) if ends else pd.NaT
        stopped = len(op) > 0 or mr["라인정지"].eq("정지").any()
        if len(op):
            stop_min = op["정지시간(분)"].fillna(0).sum()
        else:
            stop_min = mr.loc[mr["라인정지"].eq("정지"), "라인정지시간(분)"].max() if stopped else 0
        depts = [d for d in DEPTS if d in set(mr["정비구분"])] + \
                sorted(set(mr["정비구분"]) - set(DEPTS) - {""})
        if len(mr):
            types = _join(f"{d}:{t}" for d, t in zip(mr["정비구분"], mr["이상유형"]))
            resolved = mr["해결여부"].eq("해결").all()
            res_time = mr["해결일시"].max() if resolved else pd.NaT
            reason = _join(mr.loc[mr["해결여부"].eq("미해결"), "미해결사유"])
        else:
            t, _, _, d = classify_fault("", c["equip"], _join(op["내용"]))
            types = f"조업기록:{t}"
            resolved = end is not pd.NaT and pd.notna(end)
            res_time = end if resolved else pd.NaT
            reason = "" if resolved else "조업 정지 종료시각 없음"
        first = mr.iloc[0] if len(mr) else op.iloc[0]
        rows.append({
            "이벤트번호": ev_id, "발생일시": start, "복구일시": end,
            "고장시간(분)": round((end - start).total_seconds() / 60) if pd.notna(end) else None,
            "설비구역": first.get("설비구역", "") if len(mr) else "",
            "설비명": c["equip"], "관련부서": "+".join(depts) if depts else "조업만",
            "공동조치": "Y" if len(set(mr["정비구분"])) >= 2 else "N",
            "이상유형": types, "고장내용": _join(mr["고장내용"]),
            "조치내용": _join(f"[{d}] {a}" for d, a in zip(mr["정비구분"], mr["조치내용"])),
            "라인정지": "정지" if stopped else "미정지", "라인정지시간(분)": int(stop_min or 0),
            "조업기록": "있음" if len(op) else "없음", "조업내용": _join(op["내용"]),
            "해결여부": "해결" if resolved else "미해결", "해결일시": res_time, "미해결사유": reason,
            "교대조": first["교대조"], "작성자": _join(list(mr["작성자"]) + list(op["작성자"])),
            "관리번호": _join(mr["관리번호"]),
        })
        src = mr.iloc[0] if len(mr) else op.iloc[0]
        if have_op and len(mr) and stopped and not len(op):
            problems.append(_problem(src["원본파일"], src["원본행"], "정비일지는 라인정지인데 조업일지 정지 기록 없음", ev_id))
        if len(op) and len(mr) and not mr["라인정지"].eq("정지").any():
            problems.append(_problem(src["원본파일"], src["원본행"], "조업일지는 설비고장 정지인데 정비일지는 미정지 → 정지로 처리", ev_id))
        if not len(mr):
            problems.append(_problem(src["원본파일"], src["원본행"], "조업일지 설비고장 정지에 해당하는 정비일지 기록 없음", ev_id))

    events = pd.DataFrame(rows, columns=EVENT_COLUMNS)
    events["연도"] = pd.to_datetime(events["발생일시"]).dt.year
    events["연월"] = pd.to_datetime(events["발생일시"]).dt.strftime("%Y-%m")
    year_of = events.set_index("이벤트번호")["연도"]
    records["연도"] = records["이벤트번호"].map(year_of)
    records["연월"] = records["발생일시"].dt.strftime("%Y-%m")
    return events, records, problems


# ---------------------------------------------------------------- 집계표
def _summary_row(label, ev, rec):
    done = ev["고장시간(분)"].dropna()
    stop = ev["라인정지"].eq("정지")
    row = {
        "구분": label,
        "고장 이벤트": len(ev),
        "해결": int(ev["해결여부"].eq("해결").sum()),
        "미해결": int(ev["해결여부"].eq("미해결").sum()),
        "라인정지": int(stop.sum()),
        "미정지": int((~stop).sum()),
        "고장시간 합계(분)": int(done.sum()),
        "고장시간 합계(시간)": round(done.sum() / 60, 1),
        "└ 정지건 고장시간(분)": int(ev.loc[stop, "고장시간(분)"].sum()),
        "└ 미정지건 고장시간(분)": int(ev.loc[~stop, "고장시간(분)"].sum()),
        "평균 복구시간(분)": round(done.mean(), 1) if len(done) else None,
        "라인정지시간 합계(분)": int(ev["라인정지시간(분)"].sum()),
        "공동조치(2개 부서 이상)": int(ev["공동조치"].eq("Y").sum()),
        "조업기록만": int(ev["관련부서"].eq("조업만").sum()),
    }
    for d in DEPTS:
        row[f"{d} 기록"] = int(rec["정비구분"].eq(d).sum())
    return row


def summary_table(ev, rec):
    rows = [_summary_row(str(y), d, rec[rec["연도"] == y]) for y, d in ev.groupby("연도")]
    if len(rows) != 1:
        rows.append(_summary_row("합계", ev, rec))
    return pd.DataFrame(rows)


def unresolved_table(ev, now):
    u = ev[ev["해결여부"] == "미해결"].copy()
    u.insert(1, "경과일수", (pd.Timestamp(now) - pd.to_datetime(u["발생일시"])).dt.days.clip(lower=0))
    return u[["이벤트번호", "경과일수"] + [c for c in EVENT_COLUMNS if c != "이벤트번호"]]


def type_table(rec):
    rows = []
    for (dept, group, ftype), d in rec.groupby(["정비구분", "대분류", "이상유형"]):
        done = d["조치시간(분)"].dropna()
        rows.append({
            "정비구분": dept, "대분류": group, "이상유형": ftype, "기록수": len(d),
            "부서 내 비율(%)": round(len(d) / (rec["정비구분"] == dept).sum() * 100, 1),
            "라인정지 기록": int(d["라인정지"].eq("정지").sum()),
            "미해결": int(d["해결여부"].eq("미해결").sum()),
            "조치시간 합계(분)": int(done.sum()),
            "평균 조치시간(분)": round(done.mean(), 1) if len(done) else None,
        })
    if not rows:
        return pd.DataFrame(columns=["정비구분", "이상유형", "기록수"])
    order = {d: i for i, d in enumerate(DEPTS)}
    out = pd.DataFrame(rows)
    out["_o"] = out["정비구분"].map(order).fillna(99)
    return out.sort_values(["_o", "기록수"], ascending=[True, False]).drop(columns="_o")


def monthly_table(ev, rec):
    months = pd.period_range(ev["발생일시"].min(), ev["발생일시"].max(), freq="M").strftime("%Y-%m")
    g = ev.groupby("연월")
    out = pd.DataFrame(index=months)
    out["고장 이벤트"] = g.size()
    out["라인정지 이벤트"] = g["라인정지"].apply(lambda s: (s == "정지").sum())
    out["라인정지시간 합계(분)"] = g["라인정지시간(분)"].sum()
    out["고장시간 합계(분)"] = g["고장시간(분)"].sum()
    out["미해결 이벤트"] = g["해결여부"].apply(lambda s: (s == "미해결").sum())
    rm = rec.assign(연월=pd.to_datetime(rec["발생일시"]).dt.strftime("%Y-%m"))
    for d in DEPTS:
        out[f"{d} 기록"] = rm[rm["정비구분"] == d].groupby("연월").size()
    types = pd.crosstab(rm["연월"], rm["정비구분"] + ":" + rm["이상유형"])
    out = out.join(types).reindex(months).fillna(0).astype(int)
    out.index.name = "연월"
    return out.reset_index()


def cycle_table(rec):
    """설비별 발생 간격과 교체 주기(전기 센서·모터 포함 전 부서)."""
    rows = []
    for (dept, equip), d in rec.sort_values("발생일시").groupby(["정비구분", "설비명"]):
        times = d["발생일시"]
        gaps = times.diff().dt.total_seconds().dropna() / 86400
        repl = d.loc[d["조치분류"] == "교체", "발생일시"]
        repl_gaps = repl.diff().dt.total_seconds().dropna() / 86400
        mean_gap = gaps.mean() if len(gaps) else None
        rows.append({
            "정비구분": dept, "대분류": d["대분류"].iloc[-1],
            "이상유형": Counter(d["이상유형"]).most_common(1)[0][0], "설비명": equip,
            "고장건수": len(d), "라인정지 건수": int(d["라인정지"].eq("정지").sum()),
            "미해결": int(d["해결여부"].eq("미해결").sum()),
            "최초 발생": times.min(), "최근 발생": times.max(),
            "평균 발생간격(일)": round(mean_gap, 1) if mean_gap is not None else None,
            "최소 간격(일)": round(gaps.min(), 1) if len(gaps) else None,
            "최대 간격(일)": round(gaps.max(), 1) if len(gaps) else None,
            "교체 건수": len(repl),
            "평균 교체간격(일)": round(repl_gaps.mean(), 1) if len(repl_gaps) else None,
            "주요 조치": Counter(d["조치분류"]).most_common(1)[0][0],
            "최근 조치내용": d["조치내용"].iloc[-1],
            "다음 발생 예상(참고)": (times.max() + pd.Timedelta(days=mean_gap)).date() if mean_gap else None,
        })
    if not rows:
        return pd.DataFrame(columns=["정비구분", "설비명"])
    order = {d: i for i, d in enumerate(DEPTS)}
    out = pd.DataFrame(rows)
    out["_o"] = out["정비구분"].map(order).fillna(99)
    return out.sort_values(["_o", "고장건수"], ascending=[True, False]).drop(columns="_o")


def action_table(rec):
    if rec.empty:
        return pd.DataFrame()
    return pd.crosstab([rec["정비구분"], rec["이상유형"]], rec["조치분류"],
                       margins=True, margins_name="합계").reset_index()


def shift_table(rec, ev):
    if rec.empty:
        return pd.DataFrame()
    t = pd.crosstab([rec["교대조"], rec["근무"]], rec["정비구분"], margins=True, margins_name="합계")
    t.columns = [f"{c} 기록" for c in t.columns]
    return t.reset_index()


def op_reason_table(op):
    stops = op[op["is_stop"]]
    if stops.empty:
        return pd.DataFrame(columns=["연도", "정지사유", "정지 건수", "정지시간 합계(분)"])
    t = stops.groupby(["연도", "정지사유"]).agg(**{"정지 건수": ("정지시간(분)", "size"),
                                                 "정지시간 합계(분)": ("정지시간(분)", "sum")})
    return t.reset_index()


def op_monthly_table(op):
    if op.empty:
        return pd.DataFrame(columns=["연월"])
    g = op.groupby("연월")
    stops = op[op["is_stop"]]
    sg = stops.groupby("연월")
    out = pd.DataFrame({
        "생산량(톤)": g["생산량(톤)"].sum(),
        "코일수": g["코일수"].sum(),
        "정지 건수": sg.size(),
        "정지시간 합계(분)": sg["정지시간(분)"].sum(),
        "설비고장 정지시간(분)": stops[stops["정지사유"].str.contains("고장")].groupby("연월")["정지시간(분)"].sum(),
    }).fillna(0).astype(int)
    return out.reset_index()


def build_sheets(ev, rec, fu, op, info, problems=None, now=None):
    op_cols = [c for c in OP_EXPECTED + ["원본파일", "원본행"] if c in op.columns]
    sheets = {
        "요약": summary_table(ev, rec),
        "미해결 목록": unresolved_table(ev, now or datetime.now()),
        "부서·유형별빈도": type_table(rec),
        "월별현황": monthly_table(ev, rec),
        "설비별 조치주기": cycle_table(rec),
        "조치분류현황": action_table(rec),
        "교대조별": shift_table(rec, ev),
        "조업 정지사유별": op_reason_table(op),
        "조업 월별": op_monthly_table(op),
        "라인정지 이벤트": ev.loc[ev["라인정지"] == "정지", EVENT_COLUMNS],
        "미정지 이벤트": ev.loc[ev["라인정지"] != "정지", EVENT_COLUMNS],
        "고장이벤트(전체)": ev[EVENT_COLUMNS],
        "정비기록(전체)": rec[RECORD_COLUMNS],
        "후속조치 기록": fu[[c for c in MAINT_EXPECTED + ["원본파일", "원본행"] if c in fu.columns]],
        "조업 정지기록": op.loc[op["is_stop"], op_cols],
    }
    if problems is not None:
        sheets["데이터점검"] = pd.DataFrame(problems, columns=["원본파일", "원본행", "이벤트번호", "문제"])
    sheets["정보"] = pd.DataFrame(list(info.items()), columns=["항목", "값"])
    return sheets


# ---------------------------------------------------------------- 쓰기
def _format(ws, df):
    fill = PatternFill("solid", fgColor="DDEBF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "A2"
    for i, col in enumerate(df.columns, start=1):
        letter = get_column_letter(i)
        sample = [str(col)] + [str(v) for v in df[col].head(200).tolist()]
        ws.column_dimensions[letter].width = min(max(len(s) for s in sample) * 1.3 + 2, 50)
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            for row in range(2, len(df) + 2):
                ws.cell(row, i).number_format = "yyyy-mm-dd hh:mm"
    if len(df):
        ws.auto_filter.ref = ws.dimensions


def write_workbook(path, sheets):
    """임시 파일에 다 쓴 뒤 바꿔치기한다(중간에 실패해도 이전 결과가 깨지지 않음)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name("~작성중_" + path.name)
    with pd.ExcelWriter(tmp, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name, index=False)
            _format(writer.sheets[name], df)
    try:
        os.replace(tmp, path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"'{path.name}' 이(가) 엑셀에서 열려 있어 바꿀 수 없습니다. 닫고 다시 실행하세요.")


def process(maint_raw, op_raw):
    """메모리 안에서 전체 처리. 반환: (events, records, followups, op, problems, 고장 아닌 정비 행 수)"""
    records, followups, problems, other = normalize_maint(maint_raw)
    if op_raw.empty:
        op = _ensure(pd.DataFrame(), OP_EXPECTED).assign(is_stop=False, 연도=None, 연월=None)
        op_fault = op.copy()
    else:
        op, op_fault, p2 = normalize_op(op_raw)
        problems += p2
    events, records, p3 = build_events(records, op_fault, have_op=not op_raw.empty)
    return events, records, followups, op, problems + p3, other


def main():
    cfg = load_config()
    parser = argparse.ArgumentParser(description="조업·정비일지 → 연도별/총 취합 고장일지")
    parser.add_argument("--input", default=cfg["input_dir"])
    parser.add_argument("--output", default=cfg["output_dir"])
    args = parser.parse_args()

    input_dir = ensure_outside_project(args.input)
    output_dir = ensure_outside_project(args.output)
    if not input_dir.exists():
        sys.exit(f"[중단] 일지 폴더가 없습니다: {input_dir}")

    print(f"[1/4] 일지 읽는 중... ({input_dir})", flush=True)
    maint_raw, op_raw, files, problems = load_logs(input_dir)
    if maint_raw.empty:
        sys.exit(f"[중단] 읽을 정비일지(.xlsx)가 없습니다: {input_dir}")
    print(f"      파일 {len(files)}개 (정비일지 {len(maint_raw):,}행, 조업일지 {len(op_raw):,}행)", flush=True)
    if op_raw.empty:
        print("[주의] 조업일지가 없습니다. 정비일지만으로 집계합니다.", flush=True)
    print("[2/4] 정리·분류하고 같은 고장 묶는 중... (5~10초)", flush=True)
    events, records, followups, op, more, other = process(maint_raw, op_raw)
    problems += more
    if events.empty:
        sys.exit("[중단] 고장 기록이 한 건도 없습니다.")

    now_dt = datetime.now()
    now = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    info = {
        "생성시각": now,
        "일지 폴더": str(input_dir),
        "읽은 파일 수": len(files),
        "고장 이벤트 수": len(events),
        "정비 고장 기록 수(중복 제외)": len(records),
        "후속조치 기록 수": len(followups),
        "고장·후속 아닌 정비 행 수(집계 제외)": other,
        "데이터점검 항목 수": len(problems),
        "고장 이벤트 기준": f"같은 설비명, 최초 기록부터 {CLUSTER_MINUTES}분 안의 정비 고장 기록 + 조업 설비고장 정지를 1건으로 묶음",
        "연도 기준": "고장 이벤트의 최초 발생일시 연도 (조업 집계는 정지 시작일시 연도)",
        "고장시간 기준": "최초 발생 ~ 마지막 조치완료(조업 정지 종료 포함). 조치중 기록이 있으면 합계에서 제외",
        "해결 기준": "조치결과 완료, 또는 관련번호로 연결된 후속조치 완료",
        "주의": "자동 분류·자동 묶음 결과입니다. 데이터점검 시트를 먼저 확인하세요.",
    }
    errors = []
    print(f"      고장 이벤트 {len(events):,}건", flush=True)
    print(f"[3/4] 총취합 엑셀 쓰는 중... ({TOTAL_FILE})", flush=True)
    try:
        write_workbook(output_dir / TOTAL_FILE,
                       build_sheets(events, records, followups, op, info, problems, now_dt))
    except PermissionError as e:
        errors.append(str(e))
    for year, ev in events.groupby("연도"):
        print(f"[4/4] 연도별 엑셀 쓰는 중... 고장일지_{year}.xlsx", flush=True)
        rec = records[records["연도"] == year]
        fu = followups[followups["발생일시"].dt.year == year]
        op_y = op[op["연도"] == year]
        try:
            write_workbook(output_dir / YEAR_DIR / f"고장일지_{year}.xlsx",
                           build_sheets(ev, rec, fu, op_y, {**info, "대상 연도": year,
                                                           "고장 이벤트 수": len(ev)}, now=now_dt))
        except PermissionError as e:
            errors.append(str(e))

    by_year = ", ".join(f"{y}년 {len(d)}건(미해결 {int((d['해결여부'] == '미해결').sum())})"
                        for y, d in events.groupby("연도"))
    line = (f"[{now}] 파일 {len(files)}개, 고장 이벤트 {len(events)}건 [{by_year}], "
            f"점검필요 {len(problems)}건, 실패 {len(errors)}건")
    with open(output_dir / "업데이트_기록.txt", "a", encoding="utf-8") as log:
        log.write(line + "\n")
        for e in errors:
            log.write("    " + e + "\n")
    print(line)
    print(f"결과 폴더: {output_dir}")
    for e in errors:
        print("[실패]", e)
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
