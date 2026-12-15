"""결과 엑셀(총취합_고장일지.xlsx)을 읽어 그래프가 들어간 PPT 보고서를 만든다.

- 입력: output_dir/총취합_고장일지.xlsx  (update_reports.py 결과물)
- 출력: output_dir/고장분석_보고서.pptx
- 그래프는 PowerPoint 기본 차트로 넣는다(그림이 아니라서 PPT에서 숫자 확인·수정 가능).
- 네트워크/외부 API를 쓰지 않는다.

사용 예)
    .venv\\Scripts\\python.exe report_ppt.py
"""

import argparse
import numbers
import os
import sys
from datetime import datetime

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from classify import DEPTS
from paths import ensure_outside_project, load_config
from update_reports import TOTAL_FILE

REPORT_FILE = "고장분석_보고서.pptx"
FONT = "맑은 고딕"

# 색: 부서는 검증된 범주색 3개(고정 순서), 합계·정지 등 나머지는 무채색 계열
DEPT_COLOR = {"전기": "257DE0", "기계": "F47230", "유압": "00B894"}
INK = "1F2A36"        # 제목·본문
MUTED = "5F6B78"      # 보조 글자
DARK_BAR = "3A4A5C"   # 단일 계열 막대, 라인정지
LIGHT_BAR = "C3CBD5"  # 미정지
GRID = "E3E7EC"
CARD = "F2F4F7"
ALERT = "C8102E"      # 미해결 강조(글자와 함께만 사용)
BG_DARK = "1F2A36"

W, H = Inches(13.333), Inches(7.5)


# ---------------------------------------------------------------- 글꼴/도형 도우미
def _font(font, size=None, bold=None, color=None):
    font.name = FONT
    rpr = font._rPr
    latin = rpr.find(qn("a:latin"))
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        latin.addnext(ea)
    ea.set("typeface", FONT)
    if size:
        font.size = Pt(size)
    if bold is not None:
        font.bold = bold
    if color:
        font.color.rgb = RGBColor.from_string(color)


def text(slide, x, y, w, h, value, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, name=None):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    lines = value if isinstance(value, list) else [value]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        _font(run.font, size, bold, color)
        if i:
            p.space_before = Pt(6)
    return box


def rect(slide, x, y, w, h, fill, name=None, rounded=True):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
                                   Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    shape.line.fill.background()
    shape.shadow.inherit = False
    if rounded:
        shape.adjustments[0] = 0.08
    if name:
        shape.name = name
    return shape


def content_slide(prs, title, message, footer):
    """흰 배경 내용 슬라이드: 제목(같은 위치·크기), 핵심 메시지 한 줄, 바닥글."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    text(slide, 0.6, 0.45, 12.1, 0.7, title, size=30, bold=True, name="제목")
    text(slide, 0.6, 1.18, 12.1, 0.45, message, size=16, color=MUTED, name="핵심 메시지")
    text(slide, 0.6, 7.0, 10.5, 0.3, footer, size=10, color=MUTED, name="바닥글")
    text(slide, 11.7, 7.0, 1.0, 0.3, str(len(prs.slides)), size=10, color=MUTED,
         align=PP_ALIGN.RIGHT, name="쪽번호")
    return slide


# ---------------------------------------------------------------- 차트 도우미
def _style_chart(chart, legend=False):
    _font(chart.font, 12, False, MUTED)
    chart.has_title = False
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        _font(chart.legend.font, 12, False, INK)
    try:
        va = chart.value_axis
    except ValueError:
        return
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = RGBColor.from_string(GRID)
    va.major_gridlines.format.line.width = Pt(0.75)
    va.format.line.fill.background()
    va.tick_labels.font.size = Pt(11)
    ca = chart.category_axis
    ca.format.line.color.rgb = RGBColor.from_string(LIGHT_BAR)
    ca.has_major_gridlines = False
    ca.tick_labels.font.size = Pt(12)


def _labels(series_or_plot, color=INK, position=None, fmt='#,##0', size=12):
    dl = series_or_plot.data_labels
    dl.show_value = True
    dl.number_format = fmt
    dl.number_format_is_linked = False
    if position is not None:
        dl.position = position
    _font(dl.font, size, False, color)


def add_chart(slide, kind, categories, series, x, y, w, h, colors, legend=False,
              label_colors=None, label_pos=None, gap=60, overlap=None, name=None):
    data = CategoryChartData()
    data.categories = categories
    for s_name, values in series:
        data.add_series(s_name, [float(v) for v in values])
    gf = slide.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), data)
    if name:
        gf.name = name
    chart = gf.chart
    _style_chart(chart, legend)
    plot = chart.plots[0]
    if hasattr(plot, "gap_width"):
        plot.gap_width = gap
    if overlap is not None:
        plot.overlap = overlap
    for i, s in enumerate(plot.series):
        color = colors[i % len(colors)]
        if kind == XL_CHART_TYPE.LINE_MARKERS:
            s.format.line.color.rgb = RGBColor.from_string(color)
            s.format.line.width = Pt(2.25)
            s.smooth = False
            s.marker.style = XL_MARKER_STYLE.CIRCLE
            s.marker.size = 7
            s.marker.format.fill.solid()
            s.marker.format.fill.fore_color.rgb = RGBColor.from_string(color)
            s.marker.format.line.color.rgb = RGBColor.from_string("FFFFFF")
        else:
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = RGBColor.from_string(color)
            s.format.line.color.rgb = RGBColor.from_string("FFFFFF")   # 막대 사이 얇은 흰 간격
            s.format.line.width = Pt(1.5)
        if label_colors is not None:
            _labels(s, label_colors[i % len(label_colors)], label_pos)
    return chart


def add_table(slide, df, x, y, w, col_widths, font_size=12, name=None, row_h=0.4):
    rows, cols = len(df) + 1, len(df.columns)
    gf = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(row_h * rows))
    if name:
        gf.name = name
    table = gf.table
    for j, cw in enumerate(col_widths):
        table.columns[j].width = Inches(cw)
    for i in range(rows):
        table.rows[i].height = Inches(row_h)
        for j in range(cols):
            cell = table.cell(i, j)
            value = df.columns[j] if i == 0 else df.iat[i - 1, j]
            cell.text = "" if pd.isna(value) else (f"{value:,.0f}" if isinstance(value, numbers.Number) and
                                                  float(value).is_integer() else str(value))
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(DARK_BAR if i == 0 else ("FFFFFF" if i % 2 else CARD))
            for p in cell.text_frame.paragraphs:
                numeric = i > 0 and isinstance(df.iat[i - 1, j], numbers.Number)
                p.alignment = PP_ALIGN.RIGHT if numeric else PP_ALIGN.LEFT
                for r in p.runs:
                    _font(r.font, font_size, i == 0, "FFFFFF" if i == 0 else INK)
    return table


# ---------------------------------------------------------------- 데이터 준비
def load(path):
    x = pd.read_excel(path, sheet_name=None)
    ev = x["고장이벤트(전체)"].copy()
    ev["발생일시"] = pd.to_datetime(ev["발생일시"])
    ev["연도"] = ev["발생일시"].dt.year
    rec = x["정비기록(전체)"].copy()
    rec["연도"] = rec["이벤트번호"].map(ev.set_index("이벤트번호")["연도"])
    op = x["조업 정지기록"].copy()
    op["시작일시"] = pd.to_datetime(op["시작일시"])
    info = dict(zip(x["정보"]["항목"], x["정보"]["값"]))
    return x, ev, rec, op, info


def year_label(year, last):
    return f"{year}년" if last.year != year or (last.month, last.day) == (12, 31) else f"{year}년(~{last:%m/%d})"


def pct_change(now, before):
    if not before:
        return "전년 동기 자료 없음"
    diff = (now - before) / before * 100
    return f"전년 동기 {before:,.0f} → {'+' if diff >= 0 else ''}{diff:.0f}%"


# ---------------------------------------------------------------- 보고서
def build(path_xlsx, path_pptx):
    x, ev, rec, op, info = load(path_xlsx)
    last = ev["발생일시"].max()
    year = int(last.year)
    first = ev["발생일시"].min()
    cur = ev[ev["연도"] == year]
    prev_same = ev[(ev["연도"] == year - 1) &
                   (ev["발생일시"] <= last - pd.DateOffset(years=1))]
    footer = f"자동 생성 {info.get('생성시각', '')} · 출처: {TOTAL_FILE} · 데이터 {first:%Y-%m-%d} ~ {last:%Y-%m-%d}"

    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H

    # 1. 표지 (어두운 배경)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string(BG_DARK)
    text(s, 0.8, 2.3, 11.5, 1.0, "설비 고장 현황 보고", size=44, bold=True, color="FFFFFF", name="제목")
    text(s, 0.8, 3.45, 11.5, 0.6, "조업일지 · 정비일지(전기/기계/유압) 자동 취합", size=20, color="C3CBD5")
    text(s, 0.8, 5.4, 11.5, 0.9,
         [f"데이터 기간  {first:%Y-%m-%d} ~ {last:%Y-%m-%d}",
          f"생성 시각  {info.get('생성시각', '')}   ·   고장 이벤트 {len(ev):,}건"],
         size=14, color="C3CBD5")

    # 2. 핵심 지표
    stop_cur = cur["라인정지"].eq("정지")
    unresolved = ev[ev["해결여부"] == "미해결"]
    top_rec = rec[rec["연도"] == year].assign(k=lambda d: d["정비구분"] + " " + d["이상유형"])["k"].value_counts()
    msg = (f"{year_label(year, last)} 고장 이벤트 {len(cur):,}건 중 라인정지 {stop_cur.sum():,}건. "
           f"최다 유형은 {top_rec.index[0]}({top_rec.iloc[0]}건)") if len(top_rec) else ""
    s = content_slide(prs, f"{year_label(year, last)} 핵심 지표", msg, footer)
    cards = [
        ("고장 이벤트", f"{len(cur):,}", "건", pct_change(len(cur), len(prev_same)), INK),
        ("라인정지", f"{stop_cur.sum():,}", "건",
         f"정지시간 {cur['라인정지시간(분)'].sum():,.0f}분\n"
         f"{pct_change(int(stop_cur.sum()), int(prev_same['라인정지'].eq('정지').sum()))}", INK),
        ("미해결 (전체 기간)", f"{len(unresolved):,}", "건",
         f"가장 오래된 건 {unresolved['발생일시'].min():%Y-%m-%d}" if len(unresolved) else "미해결 없음", ALERT),
        ("평균 복구시간", f"{cur['고장시간(분)'].mean():,.0f}", "분",
         f"전년 동기 {prev_same['고장시간(분)'].mean():,.0f}분" if len(prev_same) else "전년 동기 자료 없음", INK),
    ]
    for i, (label, value, unit, sub, color) in enumerate(cards):
        cx = 0.6 + i * 3.075
        rect(s, cx, 2.1, 2.85, 3.0, CARD, name=f"지표 카드 {i + 1}")
        text(s, cx + 0.3, 2.4, 2.3, 0.4, label, size=16, bold=True, color=MUTED)
        text(s, cx + 0.3, 2.95, 2.3, 1.1, value, size=54, bold=True, color=color)
        text(s, cx + 0.3, 4.05, 2.3, 0.4, unit, size=16, color=MUTED)
        text(s, cx + 0.3, 4.45, 2.4, 0.6, sub, size=12, color=MUTED)
    by_dept = rec[rec["연도"] == year]["정비구분"].value_counts()
    text(s, 0.6, 5.5, 12.1, 1.2,
         [f"부서별 정비 고장 기록: " + " · ".join(f"{d} {by_dept.get(d, 0):,}건" for d in DEPTS),
          f"공동조치(2개 부서 이상) {cur['공동조치'].eq('Y').sum():,}건 · 조업일지에만 기록된 정지 "
          f"{cur['관련부서'].eq('조업만').sum():,}건"], size=14, color=INK)

    # 3. 연도별 고장 이벤트 (라인정지/미정지 누적)
    years = sorted(ev["연도"].unique())
    cats = [year_label(y, last) for y in years]
    stop_n = [int(((ev["연도"] == y) & ev["라인정지"].eq("정지")).sum()) for y in years]
    non_n = [int(((ev["연도"] == y) & ~ev["라인정지"].eq("정지")).sum()) for y in years]
    s = content_slide(prs, "연도별 고장 이벤트",
                      f"라인정지 비율: " + " · ".join(f"{c} {a / (a + b) * 100:.0f}%" for c, a, b in
                                                 zip(cats, stop_n, non_n)), footer)
    add_chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats, [("라인정지", stop_n), ("미정지", non_n)],
              0.6, 1.8, 12.1, 5.0, [DARK_BAR, LIGHT_BAR], legend=True,
              label_colors=["FFFFFF", INK], label_pos=XL_LABEL_POSITION.CENTER, gap=90, overlap=100,
              name="연도별 고장 차트")

    # 4. 최근 12개월 추이
    months = pd.period_range(end=last.to_period("M"), periods=12, freq="M")
    ev_m = ev["발생일시"].dt.to_period("M")
    m_all = [int((ev_m == m).sum()) for m in months]
    m_stop = [int(((ev_m == m) & ev["라인정지"].eq("정지")).sum()) for m in months]
    s = content_slide(prs, "최근 12개월 월별 추이",
                      f"월평균 고장 이벤트 {sum(m_all) / 12:.1f}건 · 라인정지 {sum(m_stop) / 12:.1f}건 "
                      f"(마지막 달은 {last:%m/%d}까지)", footer)
    ch = add_chart(s, XL_CHART_TYPE.LINE_MARKERS, [m.strftime("%y-%m") for m in months],
                   [("고장 이벤트", m_all), ("라인정지 이벤트", m_stop)], 0.6, 1.8, 12.1, 5.0,
                   [DARK_BAR, "8A96A3"], legend=True)
    _labels(ch.plots[0].series[0], INK, XL_LABEL_POSITION.ABOVE)
    _labels(ch.plots[0].series[1], MUTED, XL_LABEL_POSITION.BELOW)

    # 5. 부서별 정비 고장 기록
    dept_series = [(d, [int(((rec["연도"] == y) & rec["정비구분"].eq(d)).sum()) for y in years]) for d in DEPTS]
    s = content_slide(prs, "부서별 정비 고장 기록",
                      f"{year_label(year, last)}: " + " · ".join(f"{d} {v[-1]:,}건" for d, v in dept_series),
                      footer)
    add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, dept_series, 0.6, 1.8, 12.1, 5.0,
              [DEPT_COLOR[d] for d in DEPTS], legend=True, label_colors=[INK],
              label_pos=XL_LABEL_POSITION.OUTSIDE_END, gap=80, overlap=-10, name="부서별 차트")

    # 6. 이상유형 Top 10 (당해 연도)
    top = top_rec.head(10)[::-1]
    s = content_slide(prs, f"이상유형 Top 10 ({year_label(year, last)})",
                      f"상위 3개 유형이 정비 고장 기록의 {top_rec.head(3).sum() / top_rec.sum() * 100:.0f}% 차지",
                      footer)
    add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, list(top.index), [("기록 수", list(top.values))],
              0.6, 1.8, 12.1, 5.0, [DARK_BAR], label_colors=[INK],
              label_pos=XL_LABEL_POSITION.OUTSIDE_END, gap=50, name="유형 Top10 차트")

    # 7. 라인정지 시간 Top 10 설비 (당해 연도)
    stop_eq = cur[cur["라인정지"].eq("정지")].groupby("설비명")["라인정지시간(분)"].sum() \
        .sort_values(ascending=False)
    top_eq = stop_eq.head(10)[::-1]
    s = content_slide(prs, f"라인정지 시간 Top 10 설비 ({year_label(year, last)})",
                      f"총 정지시간 {stop_eq.sum():,.0f}분 중 상위 10개 설비가 "
                      f"{stop_eq.head(10).sum() / stop_eq.sum() * 100:.0f}%" if stop_eq.sum() else "라인정지 없음",
                      footer)
    if len(top_eq):
        add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, list(top_eq.index), [("정지시간(분)", list(top_eq.values))],
                  0.6, 1.8, 12.1, 5.0, [DARK_BAR], label_colors=[INK],
                  label_pos=XL_LABEL_POSITION.OUTSIDE_END, gap=50, name="정지시간 Top10 차트")

    # 8. 조업 정지사유별 (당해 연도)
    op_y = op[op["시작일시"].dt.year == year]
    reason = op_y.groupby("정지사유")["정지시간(분)"].sum().sort_values()
    s = content_slide(prs, f"조업 정지사유별 정지시간 ({year_label(year, last)})",
                      f"조업일지 정지 {len(op_y):,}건, 총 {reason.sum():,.0f}분 · 설비고장 정지는 "
                      f"{reason.get('설비고장', 0) / reason.sum() * 100:.0f}%" if reason.sum() else "조업 정지 기록 없음",
                      footer)
    if len(reason):
        add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, list(reason.index), [("정지시간(분)", list(reason.values))],
                  0.6, 1.8, 12.1, 5.0, [DARK_BAR], label_colors=[INK],
                  label_pos=XL_LABEL_POSITION.OUTSIDE_END, gap=60, name="정지사유 차트")

    # 9. 미해결 현황
    u = x["미해결 목록"].copy()
    s = content_slide(prs, "미해결 고장 현황",
                      f"미해결 {len(u):,}건 (전체 기간) · 경과일수 긴 순서로 상위 8건", footer)
    if len(u):
        why = u["미해결사유"].fillna("").str.split(" / ").explode().replace("", "기타").value_counts()[::-1]
        add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, list(why.index), [("건수", list(why.values))],
                  0.6, 1.8, 4.2, 3.0, [DARK_BAR], label_colors=[INK],
                  label_pos=XL_LABEL_POSITION.OUTSIDE_END, gap=50, name="미해결 사유 차트")
        text(s, 0.6, 5.0, 4.2, 1.7,
             ["임시조치: 후속조치 기록이 아직 없음", "미조치: 부품대기 등", "조치중: 조치완료일시 없음"],
             size=12, color=MUTED)
        oldest = u.sort_values("경과일수", ascending=False).head(8)
        t = pd.DataFrame({"발생일": pd.to_datetime(oldest["발생일시"]).dt.strftime("%Y-%m-%d"),
                          "설비명": oldest["설비명"], "부서": oldest["관련부서"],
                          "사유": oldest["미해결사유"], "경과일": oldest["경과일수"].astype(int)})
        add_table(s, t, 5.2, 1.8, 7.5, [1.35, 2.75, 1.2, 1.2, 1.0], name="미해결 표")

    # 10. 센서·모터 조치주기
    cyc = x["설비별 조치주기"]
    sm = cyc[cyc["대분류"].isin(["센서", "모터"])].sort_values("고장건수", ascending=False).head(10)
    s = content_slide(prs, "센서·모터 설비별 조치주기 (전체 기간)",
                      "고장건수 상위 10개 설비 · 다음 발생 예상은 평균 발생간격 기준 참고값", footer)
    t = pd.DataFrame({
        "설비명": sm["설비명"], "고장건수": sm["고장건수"].astype(int),
        "평균 발생간격(일)": sm["평균 발생간격(일)"].map(lambda v: f"{v:.1f}" if pd.notna(v) else "-"),
        "교체 건수": sm["교체 건수"].astype(int),
        "평균 교체간격(일)": sm["평균 교체간격(일)"].map(lambda v: f"{v:.1f}" if pd.notna(v) else "-"),
        "주요 조치": sm["주요 조치"],
        "다음 발생 예상": pd.to_datetime(sm["다음 발생 예상(참고)"]).dt.strftime("%Y-%m-%d"),
    })
    add_table(s, t, 0.6, 1.8, 12.1, [3.1, 1.2, 1.75, 1.2, 1.75, 1.45, 1.65], name="조치주기 표")

    # 11. 데이터 점검 및 집계 기준
    chk = x["데이터점검"]
    s = content_slide(prs, "데이터 점검 및 집계 기준",
                      f"사람 확인이 필요한 항목 {len(chk):,}건 (총취합 파일의 '데이터점검' 시트)", footer)
    if len(chk):
        cnt = chk["문제"].value_counts().reset_index()
        cnt.columns = ["점검 항목", "건수"]
        add_table(s, cnt.head(8), 0.6, 1.8, 7.0, [5.8, 1.2], name="점검 표")
    text(s, 8.0, 1.8, 4.7, 0.4, "집계 기준", size=16, bold=True, color=INK)
    text(s, 8.0, 2.35, 4.7, 4.3,
         ["· 고장 이벤트: 같은 설비, 60분 안의 정비 기록과 조업 설비고장 정지를 1건으로 묶음",
          "· 라인정지시간: 조업일지 값 우선",
          "· 해결: 조치 완료 또는 후속조치 완료",
          "· 연도: 이벤트 최초 발생일시 기준",
          "· 자동 분류 결과이므로 점검 항목을 먼저 확인"],
         size=14, color=INK)

    tmp = path_pptx.with_name("~작성중_" + path_pptx.name)
    prs.save(tmp)
    try:
        os.replace(tmp, path_pptx)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"'{path_pptx.name}' 이(가) PowerPoint에서 열려 있어 바꿀 수 없습니다. 닫고 다시 실행하세요.")
    return len(prs.slides)


def main():
    cfg = load_config()
    parser = argparse.ArgumentParser(description="결과 엑셀 → PPT 보고서")
    parser.add_argument("--output", default=cfg["output_dir"])
    args = parser.parse_args()
    out_dir = ensure_outside_project(args.output)
    src = out_dir / TOTAL_FILE
    if not src.exists():
        sys.exit(f"[중단] 결과 파일이 없습니다. 먼저 update_reports.py 를 실행하세요: {src}")
    print(f"[PPT] 그래프 보고서 만드는 중... ({REPORT_FILE})", flush=True)
    try:
        n = build(src, out_dir / REPORT_FILE)
    except PermissionError as e:
        sys.exit(f"[실패] {e}")
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] PPT 보고서 {n}장 생성: {out_dir / REPORT_FILE}"
    with open(out_dir / "업데이트_기록.txt", "a", encoding="utf-8") as log:
        log.write(line + "\n")
    print(line)


if __name__ == "__main__":
    main()
