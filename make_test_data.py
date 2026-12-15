"""테스트용 가상 일지(조업 / 정비-전기 / 정비-기계 / 정비-유압)를 만든다.

- 실제 회사 데이터가 아니다. 사람 이름, 설비 번호, 고장 내용은 모두 가상이다.
- 프로젝트 폴더 밖(config.json 의 input_dir)에 일지 종류별 폴더 / 월별 엑셀로 저장한다.
    입력_일지/조업/조업일지_YYYY-MM.xlsx
    입력_일지/정비_전기/전기정비일지_YYYY-MM.xlsx   (기계, 유압도 같은 형식)
- 한 고장이 여러 일지에 같이 기록되는 경우를 넣는다.
    · 라인정지 고장 → 정비일지 + 조업일지(정지사유 '설비고장')
    · 모터 고장 일부 → 전기 + 기계가 함께 조치(공동조치)
    · 일부는 한쪽 일지에만 기록(기재 누락 상황)
- 조치결과: 완료 / 임시조치 / 부품대기. 임시조치·부품대기 건은 며칠 뒤 '후속조치' 기록(관련번호로 연결)이
  생기거나, 아직 안 생겨 미해결로 남는다.
- 같은 날짜는 항상 같은 내용으로 만들어진다(날짜별 고정 난수). --until 을 하루씩 늘리면 매일 갱신을 흉내낸다.
- 검증용 정답 요약(정답_요약.json)을 input_dir 의 상위 폴더에 저장한다.

사용 예)
    .venv\\Scripts\\python.exe make_test_data.py
    .venv\\Scripts\\python.exe make_test_data.py --start 2024-01-01 --until 2026-12-15
"""

import argparse
import json
import math
import random
from collections import defaultdict
from datetime import date, datetime, time, timedelta

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from paths import ensure_outside_project, load_config

MAINT_COLUMNS = ["관리번호", "근무일자", "교대조", "근무", "작성자", "정비구분", "작업구분", "설비구역",
                 "설비명", "이상유형", "발생일시", "조치완료일시", "라인정지", "라인정지시간(분)",
                 "고장내용", "조치내용", "조치결과", "관련번호", "비고"]
OP_COLUMNS = ["근무일자", "교대조", "근무", "작성자", "구분", "시작일시", "종료일시", "정지시간(분)",
              "정지사유", "관련설비", "생산량(톤)", "코일수", "내용"]

FOLDER = {"조업": "조업", "전기": "정비_전기", "기계": "정비_기계", "유압": "정비_유압"}
FILE_PREFIX = {"조업": "조업일지", "전기": "전기정비일지", "기계": "기계정비일지", "유압": "유압정비일지"}
DEPT_CODE = {"전기": "E", "기계": "M", "유압": "H"}
DEPT_RATE = {"전기": 0.45, "기계": 0.25, "유압": 0.20}   # 근무(12시간)당 평균 고장 건수

# 4조 2교대: 8일 주기로 주간 2일 → 야간 2일 → 휴무 4일
TEAM_OFFSET = {"A": 0, "B": 2, "C": 4, "D": 6}
CYCLE_BASE = date(2024, 1, 1)

# 가상 인물: 일지 종류(조업/전기/기계/유압)마다 조당 3명
_SURNAMES = "김이박최정강조윤장임한오서신권황안송류홍"
_GIVEN = ["도윤", "서준", "지호", "하준", "은우", "시우", "민재", "건우", "현우", "준서",
          "도현", "지훈", "예준", "유준", "승우", "지환", "수호", "민준", "준우", "재윤",
          "태윤", "한결", "시윤", "우진", "선우", "연우", "정우", "승현", "준혁", "민성",
          "지성", "은호", "현준", "윤호", "동현", "성민", "재원", "상훈", "영수", "철민",
          "광수", "병철", "재형", "종민", "형준", "기현", "태훈", "석진"]


def _build_crew():
    crew, i = {}, 0
    for dept in ("조업", "전기", "기계", "유압"):
        for team in "ABCD":
            crew[(dept, team)] = [_SURNAMES[(i + k) % len(_SURNAMES)] + _GIVEN[i + k] for k in range(3)]
            i += 3
    return crew


CREW = _build_crew()

# 표준 이상유형: (발생 가중치, 라인정지 확률, 조치시간 범위(분), [(설비명, 구역)], [(고장내용, 조치내용)], [표기 변형])
# 설비 목록의 첫 번째 설비는 자주 고장나는 설비(가중치 3배)
ELEC = {
    "모터 이상": (12, 0.45, (30, 240),
        [("FM #3 메인모터", "FM"), ("FM #1 메인모터", "FM"), ("FM #5 메인모터", "FM"),
         ("FM 루퍼 #2 모터", "FM"), ("FM 사이드가이드 모터", "FM")],
        [("모터 과전류 트립 발생", "인버터 리셋 후 부하 확인, 재기동"),
         ("모터 베어링 이음 및 진동 증가", "베어링 교체 및 그리스 주입"),
         ("모터 권선 온도 고온 알람", "냉각팬 필터 청소 및 온도 확인"),
         ("모터 브레이크 미해제", "브레이크 갭 조정")],
        ["모터이상", "모터 고장"]),
    "위치센서 이상": (10, 0.30, (20, 120),
        [("FM #2 위치센서(엔코더)", "FM"), ("FM #4 위치센서(엔코더)", "FM"),
         ("FM 루퍼 위치센서(LVDT)", "FM"), ("FM 압하 위치센서", "FM")],
        [("위치값 튐 현상(헌팅)", "엔코더 커플링 재체결"),
         ("위치값 미출력", "위치센서 교체 후 원점 보정"),
         ("위치 편차 알람", "센서 캘리브레이션 조정")],
        ["위치센서 불량", "엔코더 이상"]),
    "근접센서 이상": (12, 0.15, (10, 60),
        [("FM #3 근접센서(PX-03)", "FM"), ("FM #1 근접센서(PX-01)", "FM"),
         ("FM 입측 근접센서(PX-11)", "FM"), ("FM 출측 근접센서(PX-12)", "FM")],
        [("근접센서 감지 불량", "센서 감지면 이물 청소"),
         ("근접센서 상시 ON", "근접센서 교체"),
         ("센서 브라켓 이완으로 감지거리 이탈", "브라켓 재체결 및 감지거리 조정")],
        ["근접센서 불량", "근접SW 이상"]),
    "트래킹센서 이상": (10, 0.35, (15, 90),
        [("라인 트래킹센서(HMD-04)", "라인"), ("라인 트래킹센서(HMD-01)", "라인"),
         ("라인 트래킹센서(HMD-07)", "라인")],
        [("트래킹 신호 미검출로 소재 위치 상실", "HMD 렌즈 청소 및 감도 조정"),
         ("스케일 영향으로 트래킹 오검출", "에어퍼지 노즐 청소"),
         ("트래킹센서 신호 없음", "HMD 교체")],
        ["트래킹 이상", "HMD 불량"]),
    "케이블 이상": (6, 0.20, (30, 180),
        [("FM #2 모터 동력케이블", "FM"), ("라인 센서 신호케이블", "라인"),
         ("FM 루퍼 엔코더 케이블", "FM")],
        [("케이블 피복 손상", "손상 구간 절연처리 및 보호관 설치"),
         ("케이블 단선으로 신호 끊김", "케이블 교체"),
         ("커넥터 접촉 불량", "커넥터 재압착 및 재체결")],
        ["케이블 손상"]),
    "PLC 이상": (5, 0.50, (20, 150),
        [("FM 메인 PLC", "제어실"), ("라인 PLC #2", "제어실"), ("FM 리모트 I/O 판넬", "FM")],
        [("PLC CPU 통신 에러", "CPU 리셋 및 통신 상태 확인"),
         ("I/O 카드 고장", "I/O 카드 교체"),
         ("리모트 I/O 통신 끊김", "통신 커넥터 재체결")],
        ["PLC 에러"]),
    "PC 이상": (5, 0.10, (15, 90),
        [("운전실 운영PC #1", "운전실"), ("운전실 운영PC #2", "운전실"), ("데이터수집 서버 PC", "제어실")],
        [("PC 부팅 불가", "전원 재투입 후 디스크 점검"),
         ("운영 프로그램 멈춤", "PC 재부팅"),
         ("블루스크린 반복", "메모리 교체")],
        ["PC 불량"]),
    "전원공급장치 이상": (4, 0.40, (20, 120),
        [("FM 제어반 SMPS(24V)", "FM"), ("라인 센서 전원공급장치", "라인"), ("PLC 전원모듈", "제어실")],
        [("24V 출력 전압 저하", "SMPS 교체"),
         ("전원공급장치 과열 정지", "냉각팬 청소 및 재투입"),
         ("전원 순간 단절", "단자 재체결")],
        ["SMPS 이상", "전원 이상(SMPS)"]),
    "차단기 트립(누전)": (5, 0.35, (15, 120),
        [("FM 동력반 ELB-03", "FM"), ("라인 조명반 차단기", "라인"), ("FM 보조설비 MCCB", "FM")],
        [("누전으로 차단기 트립", "절연저항 측정 후 누전 개소 절연처리, 차단기 재투입"),
         ("우수 유입으로 누전 차단기 트립", "판넬 건조 및 실링 보강 후 재투입"),
         ("차단기 트립, 원인 미상", "절연 확인 후 재투입, 경과 관찰")],
        ["누전 차단기 트립", "차단기 트립"]),
    "조명 이상": (8, 0.0, (10, 60),
        [("FM 상부 조명", "FM"), ("라인 통로 조명", "라인"), ("운전실 조명", "운전실")],
        [("조명 소등", "LED등 교체"), ("조명 깜빡임", "안정기 교체")],
        ["조명 불량"]),
    "CCTV 이상": (7, 0.03, (10, 60),
        [("FM 출측 CCTV #3", "FM"), ("라인 CCTV #5", "라인"), ("코일 이송 CCTV", "라인")],
        [("영상 미표출", "카메라 전원 재투입"), ("영상 흐림", "카메라 하우징 렌즈 청소"),
         ("영상 끊김", "영상 커넥터 재체결")],
        ["CCTV 불량", "카메라 이상(CCTV)"]),
    "키보드 이상": (3, 0.0, (5, 30),
        [("운전실 운영PC #1 키보드", "운전실"), ("HMI 콘솔 키보드", "운전실")],
        [("키 입력 불량", "키보드 교체"), ("키보드 인식 안됨", "USB 재연결")],
        ["키보드 불량"]),
    "버튼 이상": (6, 0.10, (10, 60),
        [("FM 운전반 비상정지 버튼", "FM"), ("라인 조작반 기동 버튼", "라인"),
         ("FM 현장조작반 선택스위치", "FM")],
        [("버튼 접점 불량으로 입력 안됨", "버튼 접점 교체"), ("버튼 램프 미점등", "램프 교체"),
         ("선택스위치 접촉 불량", "접점 청소")],
        ["버튼 불량", "스위치 불량"]),
    "HMI 이상": (7, 0.10, (10, 60),
        [("FM 운전실 HMI #1", "운전실"), ("라인 HMI #2", "운전실"), ("FM 현장 HMI 패널", "FM")],
        [("화면 멈춤", "HMI 재부팅"), ("터치 입력 불량", "터치 캘리브레이션 조정"),
         ("통신 이상으로 데이터 미갱신", "통신 커넥터 재체결 및 재기동")],
        ["HMI 화면 이상", "HMI 불량"]),
}

MECH = {
    "베어링 이상": (8, 0.35, (60, 300),
        [("FM #3 스탠드 워크롤 베어링", "FM"), ("런아웃 테이블 롤러 베어링 #12", "라인"),
         ("핀치롤 베어링", "라인")],
        [("베어링 온도 상승 및 이음", "베어링 교체"), ("그리스 부족으로 베어링 발열", "그리스 급유 및 온도 확인")],
        ["베어링 불량", "베어링 발열"]),
    "감속기 이상": (5, 0.40, (60, 360),
        [("FM #2 감속기", "FM"), ("루퍼 감속기", "FM")],
        [("감속기 이음 발생", "감속기 오일 보충 및 경과 관찰"), ("감속기 오일 누유", "오일씰 교체")],
        ["감속기 소음"]),
    "커플링 이상": (5, 0.45, (40, 240),
        [("FM #4 스핀들 커플링", "FM"), ("핀치롤 커플링", "라인")],
        [("커플링 볼트 이완", "볼트 재체결"), ("커플링 고무 마모", "커플링 고무 교체")],
        ["커플링 불량"]),
    "체인·스프로킷 이상": (4, 0.20, (30, 180),
        [("코일 이송 체인컨베이어", "라인")],
        [("체인 늘어짐", "체인 장력 조정"), ("스프로킷 치형 마모", "스프로킷 교체")],
        ["체인 이상"]),
    "벨트 이상": (3, 0.10, (20, 90),
        [("냉각수 펌프 구동 벨트", "라인")],
        [("벨트 슬립", "벨트 장력 조정"), ("벨트 파손", "벨트 교체")],
        ["벨트 불량"]),
    "가이드 이상": (5, 0.25, (30, 150),
        [("FM 입측 사이드가이드 라이너", "FM"), ("코일러 입측 가이드", "라인")],
        [("가이드 라이너 마모", "라이너 교체"), ("가이드 고정볼트 이완", "볼트 재체결 및 간격 조정")],
        ["사이드가이드 마모"]),
    "롤 이상": (6, 0.30, (30, 240),
        [("런아웃 테이블 롤러 #27", "라인"), ("핀치롤", "라인")],
        [("롤러 고착으로 미회전", "롤러 교체"), ("롤 표면 이물 부착", "롤 표면 청소")],
        ["롤러 불량", "롤 고착"]),
    "구조물 이상": (2, 0.05, (60, 240),
        [("FM 출측 점검대 구조물", "FM")],
        [("점검대 고정볼트 탈락", "볼트 체결 및 보강 용접"), ("커버 균열", "균열부 용접 보수")],
        ["구조물 균열"]),
}

HYD = {
    "서보밸브 이상": (4, 0.50, (40, 200),
        [("FM #2 AGC 서보밸브", "FM"), ("루퍼 서보밸브", "FM")],
        [("서보밸브 응답 지연으로 헌팅", "서보밸브 교체"), ("서보밸브 스풀 고착", "서보밸브 플러싱 후 재조립")],
        ["서보 이상"]),
    "솔레노이드밸브 이상": (4, 0.20, (20, 120),
        [("사이드가이드 솔레노이드밸브", "FM"), ("핀치롤 SOL 밸브", "라인")],
        [("밸브 미동작", "솔레노이드 코일 교체"), ("밸브 동작 지연", "밸브 분해 청소")],
        ["SOL 밸브 불량"]),
    "유압펌프 이상": (3, 0.50, (60, 300),
        [("메인 유압유닛 펌프 #1", "유압실"), ("보조 유압펌프", "유압실")],
        [("펌프 토출압력 저하", "펌프 교체"), ("펌프 이음 발생", "커플링 정렬 조정 및 경과 관찰")],
        ["펌프 압력저하"]),
    "어큐뮬레이터 이상": (2, 0.30, (30, 120),
        [("AGC 어큐뮬레이터", "유압실")],
        [("질소 봉입압력 저하", "질소 보충"), ("블래더 손상", "블래더 교체")],
        ["ACC 압력 저하"]),
    "유압실린더 이상": (4, 0.35, (40, 240),
        [("FM #3 AGC 실린더", "FM"), ("사이드가이드 실린더", "FM")],
        [("실린더 로드 누유", "실린더 패킹 교체"), ("실린더 동작 불량", "실린더 교체")],
        ["실린더 누유"]),
    "호스·배관 누유": (6, 0.25, (20, 150),
        [("FM #2 유압호스", "FM"), ("밸브스탠드 유압배관", "유압실")],
        [("호스 파손으로 누유", "호스 교체"), ("피팅부 누유", "피팅 재체결")],
        ["호스 누유", "배관 누유"]),
    "필터 막힘": (3, 0.05, (20, 60),
        [("메인 유압유닛 리턴필터", "유압실")],
        [("필터 차압 알람", "필터 엘리먼트 교체")],
        ["필터 차압"]),
    "유온 이상": (3, 0.15, (30, 120),
        [("메인 유압유닛 오일쿨러", "유압실")],
        [("유압유 온도 상승", "쿨러 냉각수 라인 청소"), ("유온 저하로 점도 상승", "히터 점검 및 재투입")],
        ["유온 상승"]),
}

CATALOGS = {"전기": ELEC, "기계": MECH, "유압": HYD}

ROUTINE = {
    "전기": [("정기점검", "모터 절연저항 측정, 이상 없음"), ("순회점검", "판넬 내부 온도 및 팬 동작 확인")],
    "기계": [("정기점검", "감속기 오일 레벨 점검, 이상 없음"), ("급유작업", "롤러 베어링 그리스 급유")],
    "유압": [("정기점검", "유압유 레벨 및 오염도 점검"), ("순회점검", "배관 누유 여부 확인, 이상 없음")],
}
OP_PLANNED_STOPS = [  # (정지사유, 근무당 확률, 시간 범위, 내용)
    ("롤교체", 0.6, (20, 40), "워크롤 정기 교체"),
    ("조업대기", 0.2, (10, 60), "소재 공급 지연으로 대기"),
    ("품질확인", 0.1, (5, 20), "코일 표면 품질 확인 정지"),
]
STOP_TEXT = (["Y"] * 8) + ["정지"]       # 라인정지 표기 흔들림(현실 반영)
NOSTOP_TEXT = (["N"] * 8) + ["미정지"]
FAULT_WINDOW_MIN = 180   # 같은 설비 고장은 최소 3시간 간격(정답과 묶음 규칙이 헷갈리지 않게)


def shift_team(day, shift):
    """해당 날짜에 주간/야간 근무하는 조."""
    d = (day - CYCLE_BASE).days
    for team, offset in TEAM_OFFSET.items():
        pos = (d + offset) % 8
        if shift == "주간" and pos in (0, 1):
            return team
        if shift == "야간" and pos in (2, 3):
            return team
    raise RuntimeError("교대 계산 오류")


def poisson(rng, lam):
    limit, k, p = math.exp(-lam), 0, 1.0
    while True:
        p *= rng.random()
        if p <= limit:
            return k
        k += 1


def weighted(rng, items, weights):
    return rng.choices(items, weights=weights, k=1)[0]


def maint_record(rng, base, writer, no, dept, ftype, area, equip, occurred, duration,
                 stopped, stop_min, desc, action, variants):
    if variants is None:
        written = ftype
    else:
        r = rng.random()
        written = "" if r < 0.10 else (rng.choice(variants) if r < 0.25 else ftype)
    r = rng.random()
    result = "완료" if r < 0.85 else ("임시조치" if r < 0.95 else "부품대기")
    action_text = {"완료": action, "임시조치": action + " (임시조치, 추후 보완 필요)",
                   "부품대기": "부품 대기, 임시 운전 조치"}[result]
    return {**base, "관리번호": no, "작성자": writer, "정비구분": dept, "작업구분": "고장",
            "설비구역": area, "설비명": equip, "이상유형": written, "발생일시": occurred,
            "조치완료일시": occurred + timedelta(minutes=duration),
            "라인정지": rng.choice(STOP_TEXT if stopped else NOSTOP_TEXT), "라인정지시간(분)": stop_min,
            "고장내용": desc, "조치내용": action_text, "조치결과": result, "관련번호": "", "비고": "",
            "_type": ftype, "_final_action": action}


def make_day(day, seed):
    """하루치(주간+야간) 고장 이벤트, 일상 정비 기록, 조업 기록을 만든다."""
    rng = random.Random(f"{seed}-{day.isoformat()}")
    events, routine, op_rows = [], [], []
    seq = defaultdict(int)

    def new_no(dept):
        seq[dept] += 1
        return f"{DEPT_CODE[dept]}-{day:%Y%m%d}-{seq[dept]:02d}"

    for shift, start_hour in (("주간", 7), ("야간", 19)):
        team = shift_team(day, shift)
        shift_start = datetime.combine(day, time(start_hour))
        base = {"근무일자": day, "교대조": team, "근무": shift}

        def writer(dept):
            return rng.choice(CREW[(dept, team)])

        def op_stop(start, minutes, reason, equip, text):
            return {**base, "작성자": writer("조업"), "구분": "정지", "시작일시": start,
                    "종료일시": start + timedelta(minutes=minutes), "정지시간(분)": minutes,
                    "정지사유": reason, "관련설비": equip, "생산량(톤)": "", "코일수": "", "내용": text}

        # 정비 고장 (전기/기계/유압)
        for dept, catalog in CATALOGS.items():
            names = list(catalog)
            for _ in range(poisson(rng, DEPT_RATE[dept])):
                ftype = weighted(rng, names, [catalog[n][0] for n in names])
                _, stop_p, (dmin, dmax), equips, descs, variants = catalog[ftype]
                equip, area = weighted(rng, equips, [3] + [1] * (len(equips) - 1))
                desc, action = rng.choice(descs)
                occurred = shift_start + timedelta(minutes=rng.randint(0, 12 * 60 - 1))
                duration = rng.randint(dmin, dmax)
                stopped = rng.random() < stop_p
                stop_min = max(1, duration - rng.randint(0, min(10, duration // 3))) if stopped else 0
                records = [maint_record(rng, base, writer(dept), new_no(dept), dept, ftype, area, equip,
                                        occurred, duration, stopped, stop_min, desc, action, variants)]
                # 모터 고장 20%는 기계가 커플링 정렬을 함께 조치(공동조치)
                if dept == "전기" and ftype == "모터 이상" and rng.random() < 0.2:
                    lag = rng.randint(0, 30)
                    records.append(maint_record(
                        rng, base, writer("기계"), new_no("기계"), "기계", "커플링 이상", area, equip,
                        occurred + timedelta(minutes=lag), rng.randint(30, 120), stopped, stop_min,
                        "모터-감속기 커플링 정렬 불량 동반", "커플링 정렬 조정 및 볼트 재체결", None))
                op = None
                if stopped and rng.random() >= 0.03:   # 3%는 조업일지 정지 기록 누락
                    s = rng.randint(0, min(5, duration - stop_min))
                    op = op_stop(occurred + timedelta(minutes=s), stop_min, "설비고장", equip,
                                 f"{desc}로 라인 정지, {dept} 정비 조치 후 재가동")
                events.append({"equip": equip, "start": occurred, "records": records, "op": op})

        # 조업일지에만 있는 짧은 설비고장 정지(운전원 리셋)
        if rng.random() < 0.04:
            ftype = rng.choice(["HMI 이상", "버튼 이상", "근접센서 이상"])
            equip = rng.choice(ELEC[ftype][3])[0]
            start = shift_start + timedelta(minutes=rng.randint(0, 12 * 60 - 1))
            op = op_stop(start, rng.randint(3, 10), "설비고장", equip, "알람 발생, 운전원 리셋 후 재가동")
            events.append({"equip": equip, "start": start, "records": [], "op": op})

        # 일상 정비(고장 아님)
        for dept in CATALOGS:
            if rng.random() < 0.4:
                kind, text = rng.choice(ROUTINE[dept])
                ftype = rng.choice(list(CATALOGS[dept]))
                equip, area = CATALOGS[dept][ftype][3][0]
                at = shift_start + timedelta(minutes=rng.randint(0, 12 * 60 - 60))
                routine.append({**base, "관리번호": new_no(dept), "작성자": writer(dept), "정비구분": dept,
                                "작업구분": kind, "설비구역": area, "설비명": equip, "이상유형": "",
                                "발생일시": at, "조치완료일시": at + timedelta(minutes=rng.randint(20, 60)),
                                "라인정지": "", "라인정지시간(분)": "", "고장내용": "", "조치내용": text,
                                "조치결과": "완료", "관련번호": "", "비고": ""})

        # 조업: 생산 실적 + 계획/조업 정지
        tons = rng.randint(2600, 3600)
        op_rows.append({**base, "작성자": writer("조업"), "구분": "생산", "시작일시": shift_start,
                        "종료일시": shift_start + timedelta(hours=12), "정지시간(분)": "", "정지사유": "",
                        "관련설비": "", "생산량(톤)": tons, "코일수": tons // 25, "내용": "정상 조업"})
        for reason, p, (lo, hi), text in OP_PLANNED_STOPS:
            if rng.random() < p:
                start = shift_start + timedelta(minutes=rng.randint(0, 12 * 60 - 60))
                op_rows.append(op_stop(start, rng.randint(lo, hi), reason, "", text))
    return events, routine, op_rows


def make_followup(rec, seed):
    """임시조치/부품대기 건의 후속조치 기록(80%). 날짜는 1~20일 뒤."""
    rng = random.Random(f"{seed}-{rec['관리번호']}-follow")
    if rng.random() >= 0.8:
        return None
    fdate = rec["발생일시"].date() + timedelta(days=rng.randint(1, 20))
    team = shift_team(fdate, "주간")
    at = datetime.combine(fdate, time(9)) + timedelta(minutes=rng.randint(0, 420))
    return {"근무일자": fdate, "교대조": team, "근무": "주간", "관리번호": rec["관리번호"] + "-F",
            "작성자": rng.choice(CREW[(rec["정비구분"], team)]), "정비구분": rec["정비구분"],
            "작업구분": "후속조치", "설비구역": rec["설비구역"], "설비명": rec["설비명"],
            "이상유형": rec["_type"], "발생일시": at, "조치완료일시": at + timedelta(minutes=rng.randint(30, 180)),
            "라인정지": "N", "라인정지시간(분)": 0,
            "고장내용": f"{rec['발생일시']:%m/%d} {rec['조치결과']} 건 후속", "조치내용": rec["_final_action"],
            "조치결과": "완료", "관련번호": rec["관리번호"], "비고": ""}


def write_sheet(path, sheet_name, columns, rows, date_cols, datetime_cols):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(columns)
    for row in rows:
        ws.append([row.get(c) if row.get(c) is not None else "" for c in columns])
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
        cell.alignment = Alignment(horizontal="center")
    for i, c in enumerate(columns, start=1):
        width = 30 if c in ("설비명", "관련설비") else 40 if c in ("고장내용", "조치내용", "내용") else 14
        ws.column_dimensions[ws.cell(1, i).column_letter].width = width
        fmt = "yyyy-mm-dd" if c in date_cols else "yyyy-mm-dd hh:mm" if c in datetime_cols else None
        if fmt:
            for r in range(2, ws.max_row + 1):
                ws.cell(r, i).number_format = fmt
    ws.freeze_panes = "A2"
    wb.save(path)


def main():
    cfg = load_config()
    parser = argparse.ArgumentParser(description="테스트용 가상 일지 생성")
    parser.add_argument("--start", default="2024-01-01")
    parser.add_argument("--until", default=(date.today() - timedelta(days=1)).isoformat(),
                        help="마지막 날짜(기본: 어제 — 매일 아침 실행 시 어제 일지까지 있는 상황)")
    parser.add_argument("--seed", default="demo")
    parser.add_argument("--out", default=cfg["input_dir"], help="일지 저장 폴더")
    parser.add_argument("--if-missing", action="store_true",
                        help="일지 폴더에 이미 엑셀이 있으면 아무것도 하지 않음(setup.bat 용)")
    args = parser.parse_args()

    out_dir = ensure_outside_project(args.out)
    if args.if_missing and out_dir.exists() and any(out_dir.rglob("*.xlsx")):
        print(f"일지 폴더에 이미 파일이 있어 테스트 데이터를 만들지 않습니다: {out_dir}")
        return
    start, until = date.fromisoformat(args.start), date.fromisoformat(args.until)

    events, routine, op_rows = [], [], []
    day = start
    while day <= until:
        e, r, o = make_day(day, args.seed)
        events += e
        routine += r
        op_rows += o
        day += timedelta(days=1)

    # 같은 설비 고장이 3시간 안에 겹치면 뒤의 것은 버린다(앞쪽 결과는 --until 을 늘려도 변하지 않음)
    events.sort(key=lambda ev: ev["start"])
    kept, last = [], {}
    for ev in events:
        prev = last.get(ev["equip"])
        if prev is not None and ev["start"] - prev < timedelta(minutes=FAULT_WINDOW_MIN):
            continue
        last[ev["equip"]] = ev["start"]
        kept.append(ev)

    # 마지막 날의 마지막 전기 고장은 아직 조치 중
    last_day = [ev for ev in kept if any(r["정비구분"] == "전기" and r["근무일자"] == until
                                         for r in ev["records"])]
    if last_day:
        rec = next(r for r in last_day[-1]["records"] if r["정비구분"] == "전기")
        rec.update({"조치완료일시": None, "조치결과": "", "비고": "조치 진행중", "조치내용": "원인 조사 중"})

    # 후속조치(마감일 이후 날짜는 아직 없는 것)
    followups = {}
    for ev in kept:
        for rec in ev["records"]:
            if rec["조치결과"] in ("임시조치", "부품대기"):
                fu = make_followup(rec, args.seed)
                if fu and fu["근무일자"] <= until:
                    followups[rec["관리번호"]] = fu

    # ---- 파일 쓰기 (이전에 만든 테스트 일지는 지우고 새로 씀)
    by_file = defaultdict(list)
    for ev in kept:
        for rec in ev["records"]:
            by_file[(rec["정비구분"], rec["근무일자"].strftime("%Y-%m"))].append(rec)
        if ev["op"]:
            by_file[("조업", ev["op"]["근무일자"].strftime("%Y-%m"))].append(ev["op"])
    for rec in routine + list(followups.values()):
        by_file[(rec["정비구분"], rec["근무일자"].strftime("%Y-%m"))].append(rec)
    for row in op_rows:
        by_file[("조업", row["근무일자"].strftime("%Y-%m"))].append(row)

    for kind, folder in FOLDER.items():
        (out_dir / folder).mkdir(parents=True, exist_ok=True)
        for old in (out_dir / folder).glob(f"{FILE_PREFIX[kind]}_*.xlsx"):
            old.unlink()
    for (kind, ym), rows in sorted(by_file.items()):
        path = out_dir / FOLDER[kind] / f"{FILE_PREFIX[kind]}_{ym}.xlsx"
        if kind == "조업":
            rows.sort(key=lambda r: (r["시작일시"], r["구분"] != "생산"))
            write_sheet(path, "조업일지", OP_COLUMNS, rows, ["근무일자"], ["시작일시", "종료일시"])
        else:
            rows.sort(key=lambda r: r["발생일시"])
            write_sheet(path, f"{kind}정비일지", MAINT_COLUMNS, rows, ["근무일자"], ["발생일시", "조치완료일시"])

    # ---- 정답 요약(고장 이벤트 = 같은 고장을 여러 일지에서 묶은 것, 연도는 최초 발생일시 기준)
    def blank():
        return {"고장 이벤트": 0, "해결": 0, "미해결": 0, "라인정지": 0, "미정지": 0,
                "고장시간 합계(분)": 0, "라인정지시간 합계(분)": 0, "공동조치": 0, "조업기록만": 0,
                "부서별 기록": {"전기": 0, "기계": 0, "유압": 0}, "유형별 기록": defaultdict(int)}
    answer = defaultdict(blank)
    for ev in kept:
        recs, op = ev["records"], ev["op"]
        a = answer[str(ev["start"].year)]
        a["고장 이벤트"] += 1
        resolved = all(r["조치결과"] == "완료" or r["관리번호"] in followups for r in recs)
        a["해결" if resolved else "미해결"] += 1
        stopped = op is not None or any(r["라인정지시간(분)"] for r in recs)
        a["라인정지" if stopped else "미정지"] += 1
        if op is not None:
            a["라인정지시간 합계(분)"] += op["정지시간(분)"]
        elif stopped:
            a["라인정지시간 합계(분)"] += max(r["라인정지시간(분)"] for r in recs)
        if len({r["정비구분"] for r in recs}) >= 2:
            a["공동조치"] += 1
        if not recs:
            a["조업기록만"] += 1
        if all(r["조치완료일시"] is not None for r in recs):
            starts = [r["발생일시"] for r in recs] + ([op["시작일시"]] if op else [])
            ends = [r["조치완료일시"] for r in recs] + ([op["종료일시"]] if op else [])
            a["고장시간 합계(분)"] += int((max(ends) - min(starts)).total_seconds() // 60)
        for r in recs:
            a["부서별 기록"][r["정비구분"]] += 1
            a["유형별 기록"][f"{r['정비구분']}|{r['_type']}"] += 1

    answer_path = out_dir.parent / "정답_요약.json"
    answer_path.write_text(json.dumps(answer, ensure_ascii=False, indent=2), encoding="utf-8")
    n_files = len(by_file)
    print(f"일지 파일 {n_files}개 생성: {out_dir}")
    print(f"고장 이벤트 {len(kept)}건, 후속조치 {len(followups)}건 ({start} ~ {until})")
    print(f"정답 요약: {answer_path}")


if __name__ == "__main__":
    main()
