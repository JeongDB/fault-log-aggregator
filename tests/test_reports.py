"""단위 테스트: .venv\\Scripts\\python.exe -m unittest discover -s tests -v

모든 데이터는 메모리에서만 만든다(파일로 저장하지 않음).
"""

import sys
import unittest
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from classify import (classify_action, classify_fault, normalize_line_stop,  # noqa: E402
                      normalize_result)
from make_test_data import CATALOGS, CREW, shift_team  # noqa: E402
from update_reports import build_sheets, cycle_table, process, summary_table  # noqa: E402

T = pd.Timestamp


def mrow(**kw):
    base = {"관리번호": "", "작업구분": "고장", "정비구분": "전기", "교대조": "A", "근무": "주간",
            "작성자": "가상", "설비명": "", "이상유형": "", "발생일시": None, "조치완료일시": None,
            "라인정지": "N", "라인정지시간(분)": 0, "고장내용": "내용", "조치내용": "", "조치결과": "완료",
            "관련번호": "", "비고": "", "원본파일": "정비_전기/t.xlsx", "원본행": 2}
    base.update(kw)
    return base


def orow(**kw):
    base = {"교대조": "A", "근무": "주간", "작성자": "운전", "구분": "정지", "시작일시": None,
            "종료일시": None, "정지시간(분)": None, "정지사유": "설비고장", "관련설비": "", "내용": "",
            "원본파일": "조업/o.xlsx", "원본행": 2}
    base.update(kw)
    return base


class ClassifyTest(unittest.TestCase):
    def test_generator_names_classify_to_own_type(self):
        # 이상유형을 비워도 설비명만으로, 또는 표기 변형만으로 생성기가 의도한 유형이 나와야 한다
        for dept, catalog in CATALOGS.items():
            for ftype, spec in catalog.items():
                for equip, _area in spec[3]:
                    self.assertEqual(classify_fault("", equip, "", dept)[0], ftype, equip)
                for variant in spec[5]:
                    self.assertEqual(classify_fault(variant, "", "", dept)[0], ftype, variant)

    def test_priority_and_unknown_dept(self):
        self.assertEqual(classify_fault("", "PLC 전원모듈", "", "전기")[0], "전원공급장치 이상")
        self.assertEqual(classify_fault("", "FM #2 모터 동력케이블", "", "전기")[0], "케이블 이상")
        self.assertEqual(classify_fault("", "핀치롤 커플링", "", "기계")[0], "커플링 이상")
        self.assertEqual(classify_fault("", "FM #2 유압호스", "", "")[3], "유압")  # 정비구분 추정
        self.assertEqual(classify_fault("", "알수없는설비", "알수없음", "전기")[0], "미분류")

    def test_action_result_stop(self):
        self.assertEqual(classify_action("위치센서 교체 후 원점 보정"), "교체")
        self.assertEqual(classify_action("질소 보충"), "급유·보충")
        self.assertEqual(classify_action("경과 관찰"), "기타")
        self.assertEqual(normalize_result("임시조치", True), "임시조치")
        self.assertEqual(normalize_result("부품대기", True), "미조치")
        self.assertEqual(normalize_result("", False), "조치중")
        self.assertEqual(normalize_result("", True), "완료")
        self.assertEqual(normalize_line_stop("Y"), "정지")
        self.assertEqual(normalize_line_stop("", 15), "정지")
        self.assertEqual(normalize_line_stop("모름"), "확인필요")


class GeneratorTest(unittest.TestCase):
    def test_four_team_two_shift(self):
        day = date(2024, 1, 1)
        for i in range(400):
            d = day + timedelta(days=i)
            self.assertNotEqual(shift_team(d, "주간"), shift_team(d, "야간"))
        for team in "ABCD":
            days = [shift_team(day + timedelta(days=i), "주간") for i in range(8)]
            self.assertEqual(days.count(team), 2)

    def test_crew_three_per_team_unique(self):
        names = [n for v in CREW.values() for n in v]
        self.assertTrue(all(len(v) == 3 for v in CREW.values()))
        self.assertEqual(len(names), len(set(names)))


class ProcessTest(unittest.TestCase):
    def setUp(self):
        maint = pd.DataFrame([
            # 이벤트1: 전기+기계 공동조치 + 조업 정지 → 1건, 자정 넘김(2025년)
            mrow(관리번호="E-1", 설비명="FM #1 메인모터", 발생일시=T("2025-12-31 23:00"),
                 조치완료일시=T("2026-01-01 01:00"), 라인정지="Y", **{"라인정지시간(분)": 100},
                 조치내용="베어링 교체"),
            mrow(관리번호="M-1", 정비구분="기계", 설비명="FM #1 메인모터", 이상유형="커플링 이상",
                 발생일시=T("2025-12-31 23:20"), 조치완료일시=T("2026-01-01 01:30"), 라인정지="Y",
                 **{"라인정지시간(분)": 100}, 조치내용="커플링 정렬 조정"),
            # 이벤트2: 임시조치 → 후속조치 완료로 해결
            mrow(관리번호="E-2", 설비명="FM #1 메인모터", 발생일시=T("2026-01-11 08:00"),
                 조치완료일시=T("2026-01-11 08:30"), 조치내용="베어링 교체", 조치결과="임시조치"),
            mrow(관리번호="E-2-F", 작업구분="후속조치", 설비명="FM #1 메인모터", 관련번호="E-2",
                 발생일시=T("2026-01-15 09:00"), 조치완료일시=T("2026-01-15 10:00"), 조치결과="완료"),
            # 이벤트3: 조치중(미해결), 라인정지 미기재
            mrow(관리번호="E-3", 설비명="FM #1 메인모터", 발생일시=T("2026-01-31 08:00"),
                 라인정지="", 조치결과=""),
            # 이벤트4: 부품대기, 후속조치 없음 → 미해결
            mrow(관리번호="H-1", 정비구분="유압", 설비명="FM #2 유압호스", 발생일시=T("2026-02-01 10:00"),
                 조치완료일시=T("2026-02-01 10:40"), 조치결과="부품대기"),
            # 중복(다른 파일 같은 내용) → 제외
            mrow(관리번호="H-1", 정비구분="유압", 설비명="FM #2 유압호스", 발생일시=T("2026-02-01 10:00"),
                 조치완료일시=T("2026-02-01 10:40"), 조치결과="부품대기", 원본파일="copy.xlsx"),
            mrow(설비명="어딘가", 발생일시=None),                                    # 발생일시 없음 → 제외
            mrow(작업구분="정기점검", 설비명="FM #1 메인모터", 발생일시=T("2026-02-02 10:00"), 고장내용=""),
            # 같은 설비지만 70분 뒤 → 별도 이벤트
            mrow(관리번호="H-2", 정비구분="유압", 설비명="FM #2 유압호스", 발생일시=T("2026-02-01 11:10"),
                 조치완료일시=T("2026-02-01 11:20")),
        ])
        ops = pd.DataFrame([
            orow(관련설비="FM #1 메인모터", 시작일시=T("2025-12-31 23:03"), 종료일시=T("2026-01-01 00:43")),
            orow(관련설비="FM 현장 HMI 패널", 시작일시=T("2026-03-01 10:00"), 종료일시=T("2026-03-01 10:05"),
                 내용="알람 리셋"),                                                    # 조업만
            orow(구분="정지", 정지사유="롤교체", 시작일시=T("2026-03-02 10:00"), **{"정지시간(분)": 30}),
            orow(구분="생산", 정지사유="", 시작일시=T("2026-03-02 07:00"), **{"생산량(톤)": 3000}),
        ])
        self.ev, self.rec, self.fu, self.op, self.problems, self.other = process(maint, ops)

    def test_events_grouped(self):
        self.assertEqual(len(self.ev), 6)
        self.assertEqual(len(self.rec), 6)
        e1 = self.ev.iloc[0]
        self.assertEqual(e1["관련부서"], "전기+기계")
        self.assertEqual(e1["공동조치"], "Y")
        self.assertEqual(e1["조업기록"], "있음")
        self.assertEqual(e1["라인정지시간(분)"], 100)                 # 조업일지 정지시간(중복 합산 안 함)
        self.assertEqual(e1["고장시간(분)"], 150)                     # 23:00 ~ 다음날 01:30
        self.assertEqual(self.ev["관련부서"].eq("조업만").sum(), 1)

    def test_resolution(self):
        status = self.ev.set_index("관리번호")["해결여부"]
        self.assertEqual(status["E-1 / M-1"], "해결")
        self.assertEqual(status["E-2"], "해결")       # 후속조치로 해결
        self.assertEqual(status["E-3"], "미해결")     # 조치중
        self.assertEqual(status["H-1"], "미해결")     # 부품대기
        self.assertEqual(status["H-2"], "해결")

    def test_summary_by_event_year(self):
        s = summary_table(self.ev, self.rec).set_index("구분")
        self.assertEqual(s.loc["2025", "고장 이벤트"], 1)
        self.assertEqual(s.loc["2025", "전기 기록"], 1)
        self.assertEqual(s.loc["2025", "기계 기록"], 1)               # 기계 기록은 2025 이벤트 소속
        self.assertEqual(s.loc["2026", "고장 이벤트"], 5)
        self.assertEqual(s.loc["2026", "미해결"], 2)
        self.assertEqual(s.loc["합계", "라인정지"], 2)                 # 이벤트1 + 조업만 이벤트

    def test_problems(self):
        msgs = " | ".join(p["문제"] for p in self.problems)
        for word in ["발생일시 없음", "중복", "라인정지 미기재", "정비일지 기록 없음"]:
            self.assertIn(word, msgs)
        self.assertEqual(self.other, 1)

    def test_cycle_and_sheets(self):
        c = cycle_table(self.rec).set_index("설비명").loc["FM #1 메인모터"]
        c = c[c["정비구분"] == "전기"].iloc[0]
        self.assertEqual(c["고장건수"], 3)
        self.assertEqual(c["교체 건수"], 2)
        sheets = build_sheets(self.ev, self.rec, self.fu, self.op, {"테스트": 1}, self.problems)
        self.assertEqual(len(sheets["라인정지 이벤트"]) + len(sheets["미정지 이벤트"]), len(self.ev))
        self.assertEqual(len(sheets["미해결 목록"]), 2)


if __name__ == "__main__":
    unittest.main()
