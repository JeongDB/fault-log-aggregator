"""실제 일지를 작성할 빈 엑셀 양식을 만든다 (양식/ 폴더).

    양식/정비일지_양식.xlsx   (전기·기계·유압 공통)
    양식/조업일지_양식.xlsx

- 첫 번째 시트: 입력 칸(제목 행만 있음). 정해진 값이 있는 칸은 목록에서 고를 수 있다.
- 두 번째 시트 '작성 안내': 칸마다 설명·필수 여부·예시.
- 프로그램은 첫 번째 시트만 읽으므로 안내 시트가 있어도 괜찮다.

    .venv\\Scripts\\python.exe make_templates.py
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from make_test_data import MAINT_COLUMNS, OP_COLUMNS

OUT_DIR = Path(__file__).resolve().parent / "양식"
ROWS = 2000  # 목록 선택을 적용할 행 수

# (칸, 필수, 설명, 예시, 고를 수 있는 값)
MAINT_GUIDE = [
    ("관리번호", "권장", "기록마다 겹치지 않는 번호. 후속조치를 원래 고장에 연결할 때 씀", "E-20260115-01", None),
    ("근무일자", "필수", "근무 시작 날짜(야간은 시작한 날)", "2026-01-15", None),
    ("교대조", "필수", "A / B / C / D", "A", "A,B,C,D"),
    ("근무", "필수", "주간 / 야간", "주간", "주간,야간"),
    ("작성자", "필수", "작성자 이름", "홍길동", None),
    ("정비구분", "필수", "전기 / 기계 / 유압", "전기", "전기,기계,유압"),
    ("작업구분", "필수", "'고장'만 고장으로 집계. '후속조치'는 이전 고장의 해결 처리. 점검 등은 집계 제외",
     "고장", "고장,후속조치,정기점검,순회점검,기타"),
    ("설비구역", "선택", "FM, 라인, 유압실 등", "FM", None),
    ("설비명", "필수", "설비 이름. 조업일지 '관련설비'와 글자까지 같게 써야 같은 고장으로 묶임", "FM #3 메인모터", None),
    ("이상유형", "선택", "비워도 설비명·고장내용으로 자동 분류", "모터 이상", None),
    ("발생일시", "필수", "날짜와 시각", "2026-01-15 08:30", None),
    ("조치완료일시", "필수*", "조치가 끝난 시각. 아직 조치 중이면 비워 둠(미해결로 표시)", "2026-01-15 10:00", None),
    ("라인정지", "필수", "고장으로 라인이 멈췄으면 Y, 아니면 N", "Y", "Y,N"),
    ("라인정지시간(분)", "정지 시", "라인정지가 Y일 때 멈춘 시간(분)", "75", None),
    ("고장내용", "필수", "무엇이 고장났는지", "모터 과전류 트립 발생", None),
    ("조치내용", "필수", "무엇을 했는지(교체·조정·청소 등 단어가 있으면 조치분류가 자동으로 됨)", "인버터 리셋 후 재기동", None),
    ("조치결과", "필수", "완료 / 임시조치 / 부품대기. 임시조치·부품대기는 미해결로 집계", "완료", "완료,임시조치,부품대기"),
    ("관련번호", "후속조치 시", "작업구분이 '후속조치'일 때 원래 고장의 관리번호", "E-20260115-01", None),
    ("비고", "선택", "메모", "", None),
]
OP_GUIDE = [
    ("근무일자", "필수", "근무 시작 날짜", "2026-01-15", None),
    ("교대조", "필수", "A / B / C / D", "A", "A,B,C,D"),
    ("근무", "필수", "주간 / 야간", "주간", "주간,야간"),
    ("작성자", "필수", "작성자 이름", "홍길동", None),
    ("구분", "필수", "생산(근무별 생산 실적) / 정지(라인 정지 기록)", "정지", "생산,정지"),
    ("시작일시", "필수", "생산 시작 또는 정지 시작 시각", "2026-01-15 08:32", None),
    ("종료일시", "필수", "생산 종료 또는 정지 종료 시각", "2026-01-15 09:47", None),
    ("정지시간(분)", "정지 시", "비우면 종료-시작으로 계산", "75", None),
    ("정지사유", "정지 시", "'설비고장'이 들어간 정지만 정비일지 고장과 묶임", "설비고장",
     "설비고장,롤교체,조업대기,품질확인,기타"),
    ("관련설비", "설비고장 시", "정비일지 '설비명'과 글자까지 같게", "FM #3 메인모터", None),
    ("생산량(톤)", "생산 시", "근무별 생산량", "3100", None),
    ("코일수", "생산 시", "근무별 코일 수", "124", None),
    ("내용", "선택", "상황 설명", "모터 트립으로 라인 정지", None),
]

HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")


def make(path, sheet_name, columns, guide):
    names = [g[0] for g in guide]
    assert names == columns, f"{path.name}: 안내와 열 순서가 다릅니다"
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(columns)
    for i, (col, _req, _desc, _ex, choices) in enumerate(guide, start=1):
        cell = ws.cell(1, i)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        letter = cell.column_letter
        width = 34 if col in ("고장내용", "조치내용", "내용") else 24 if col in ("설비명", "관련설비") else 15
        ws.column_dimensions[letter].width = width
        rng = f"{letter}2:{letter}{ROWS}"
        if choices:
            dv = DataValidation(type="list", formula1=f'"{choices}"', allow_blank=True)
            dv.error = "목록에 있는 값을 고르세요"
            ws.add_data_validation(dv)
            dv.add(rng)
        fmt = "yyyy-mm-dd" if col == "근무일자" else "yyyy-mm-dd hh:mm" if col.endswith("일시") else None
        if fmt:
            for r in range(2, ROWS + 1):
                ws.cell(r, i).number_format = fmt
    ws.freeze_panes = "A2"

    g = wb.create_sheet("작성 안내")
    g.append(["칸", "필수 여부", "설명", "예시", "고를 수 있는 값"])
    for row in guide:
        g.append([row[0], row[1], row[2], row[3], (row[4] or "").replace(",", " / ")])
    for cell in g[1]:
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
    for letter, width in zip("ABCDE", (18, 12, 70, 22, 36)):
        g.column_dimensions[letter].width = width
    g.append([])
    g.append(["※ 첫 번째 시트에 한 줄에 한 건씩 입력하세요. 이 안내 시트는 지우지 않아도 됩니다."])
    g.append(["※ 날짜·시각은 2026-01-15 08:30 처럼 입력하면 됩니다."])
    wb.save(path)


def main():
    OUT_DIR.mkdir(exist_ok=True)
    make(OUT_DIR / "정비일지_양식.xlsx", "정비일지", MAINT_COLUMNS, MAINT_GUIDE)
    make(OUT_DIR / "조업일지_양식.xlsx", "조업일지", OP_COLUMNS, OP_GUIDE)
    print(f"일지 양식 2개 생성: {OUT_DIR}")


if __name__ == "__main__":
    main()
