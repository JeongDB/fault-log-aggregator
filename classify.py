"""고장 이상유형 / 조치 / 조치결과 분류 규칙.

현장 용어가 바뀌면 이 파일의 키워드 표만 고치면 된다.
- 규칙은 정비구분(전기/기계/유압)별로 따로 있다.
- 각 표는 위에서부터 차례로 검사한다(먼저 맞는 것이 이긴다).
  예) "PLC 전원모듈"은 PLC보다 전원공급장치를 먼저 검사해야 전원 이상으로 분류된다.
- 키워드는 대소문자를 구분하지 않는다.
"""

# (표준 이상유형, 대분류, 키워드 목록) — 순서가 우선순위다.
ELEC_RULES = [
    ("키보드 이상", "제어", ["키보드"]),
    ("차단기 트립(누전)", "전기", ["차단기", "누전", "ELB", "MCCB"]),
    ("전원공급장치 이상", "전기", ["전원공급", "SMPS", "파워서플라이", "전원모듈"]),
    ("케이블 이상", "전기", ["케이블", "단선", "피복"]),
    ("트래킹센서 이상", "센서", ["트래킹", "HMD", "열간검출"]),
    ("근접센서 이상", "센서", ["근접센서", "근접", "PX-"]),
    ("위치센서 이상", "센서", ["위치센서", "엔코더", "ENCODER", "LVDT"]),
    ("PLC 이상", "제어", ["PLC", "I/O"]),
    ("HMI 이상", "제어", ["HMI", "터치"]),
    ("버튼 이상", "제어", ["버튼", "스위치"]),
    ("PC 이상", "제어", ["PC", "블루스크린"]),
    ("CCTV 이상", "부대설비", ["CCTV", "카메라"]),
    ("조명 이상", "부대설비", ["조명", "등기구", "LED등"]),
    ("모터 이상", "모터", ["모터", "MOTOR", "인버터", "베어링"]),
]

MECH_RULES = [
    ("베어링 이상", "구동부", ["베어링"]),
    ("감속기 이상", "구동부", ["감속기", "기어박스"]),
    ("커플링 이상", "구동부", ["커플링"]),
    ("체인·스프로킷 이상", "구동부", ["체인", "스프로킷"]),
    ("벨트 이상", "구동부", ["벨트"]),
    ("가이드 이상", "롤·가이드", ["가이드", "라이너"]),
    ("롤 이상", "롤·가이드", ["롤"]),
    ("구조물 이상", "구조물", ["구조물", "균열", "볼트 탈락", "점검대"]),
]

HYD_RULES = [
    ("서보밸브 이상", "밸브", ["서보"]),
    ("솔레노이드밸브 이상", "밸브", ["솔레노이드", "SOL"]),
    ("유압펌프 이상", "펌프·유닛", ["펌프"]),
    ("어큐뮬레이터 이상", "펌프·유닛", ["어큐뮬레이터", "ACC"]),
    ("유압실린더 이상", "액추에이터", ["실린더"]),
    ("호스·배관 누유", "배관", ["호스", "배관", "피팅", "누유"]),
    ("필터 막힘", "펌프·유닛", ["필터"]),
    ("유온 이상", "펌프·유닛", ["유온", "쿨러"]),
]

RULES_BY_DEPT = {"전기": ELEC_RULES, "기계": MECH_RULES, "유압": HYD_RULES}
DEPTS = list(RULES_BY_DEPT)

UNKNOWN_TYPE = "미분류"
UNKNOWN_GROUP = "미분류"

# (조치분류, 키워드 목록) — 순서가 우선순위다.
ACTION_RULES = [
    ("교체", ["교체", "신품"]),
    ("재체결·결선", ["재체결", "재압착", "결선", "체결"]),
    ("조정·보정", ["조정", "보정", "캘리브레이션"]),
    ("청소", ["청소", "이물", "플러싱"]),
    ("급유·보충", ["급유", "보충"]),
    ("용접·보수", ["용접", "보수"]),
    ("절연처리", ["절연처리", "절연 처리", "실링"]),
    ("리셋·재기동", ["리셋", "재부팅", "재기동", "재투입", "재연결"]),
]
OTHER_ACTION = "기타"


def _text(value):
    """빈 칸(None, NaN)을 빈 문자열로 바꾼다."""
    if value is None:
        return ""
    s = str(value).strip()
    return "" if s.lower() in ("nan", "nat", "none") else s


def _match(text, rules):
    upper = _text(text).upper()
    if not upper:
        return None
    for name, group, keywords in rules:
        if any(k.upper() in upper for k in keywords):
            return name, group
    return None


def classify_fault(type_written, equipment, description, dept=""):
    """작성자가 적은 이상유형 → 설비명 → 고장내용 순서로 표준 이상유형을 정한다.

    dept(정비구분)를 모르면 전기 → 기계 → 유압 규칙을 차례로 시도한다.
    반환: (표준 이상유형, 대분류, 근거, 정비구분)
    """
    depts = [dept] if dept in RULES_BY_DEPT else DEPTS
    for source, text in (("이상유형", type_written), ("설비명", equipment), ("고장내용", description)):
        for d in depts:
            hit = _match(text, RULES_BY_DEPT[d])
            if hit:
                return hit[0], hit[1], source, d
    return UNKNOWN_TYPE, UNKNOWN_GROUP, "없음", dept


def classify_action(action_text):
    text = _text(action_text)
    for name, keywords in ACTION_RULES:
        if any(k in text for k in keywords):
            return name
    return OTHER_ACTION


def normalize_result(value, has_completion):
    """조치결과 칸 → '완료' / '임시조치' / '미조치' / '조치중' / '확인필요'.

    비어 있으면 조치완료일시가 있으면 완료, 없으면 조치중으로 본다.
    """
    s = _text(value).replace(" ", "")
    if s == "":
        return "완료" if has_completion else "조치중"
    if "임시" in s:
        return "임시조치"
    if any(k in s for k in ("대기", "미조치", "보류", "미완")):
        return "미조치"
    if any(k in s for k in ("완료", "해결", "정상")):
        return "완료"
    if "진행" in s:
        return "조치중"
    return "확인필요"


_STOP_YES = {"Y", "YES", "예", "O", "정지", "라인정지", "TRUE", "1"}
_STOP_NO = {"N", "NO", "아니오", "X", "미정지", "무", "FALSE", "0", "-"}


def normalize_line_stop(value, stop_minutes=None):
    """라인정지 칸을 '정지' / '미정지' / '확인필요' 로 맞춘다.

    라인정지 칸이 비었어도 정지시간이 0보다 크면 '정지'로 본다.
    """
    s = _text(value).upper().replace(" ", "")
    if s in _STOP_YES:
        return "정지"
    if s in _STOP_NO:
        return "미정지"
    try:
        if stop_minutes is not None and float(stop_minutes) > 0:
            return "정지"
    except (TypeError, ValueError):
        pass
    if s == "":
        return "미정지"
    return "확인필요"
