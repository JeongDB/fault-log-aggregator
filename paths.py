"""설정(config.json) 읽기와 '데이터는 프로젝트 밖' 규칙 검사.

예외: 프로젝트 안에서는 아래 두 폴더만 허용한다.
  - '테스트_데이터' : 가상 테스트 일지 전용 (실제 회사 일지는 넣지 않는다)
  - '결과'         : 결과 엑셀·PPT 저장 폴더 (사용자 요청, 2026-12-15)
실제 회사 일지는 프로젝트 밖 폴더를 config.json 의 input_dir 로 지정한다.
"""

import json
import sys
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
CONFIG_PATH = PROJECT_DIR / "config.json"
TEST_DATA_DIR = PROJECT_DIR / "테스트_데이터"
RESULT_DIR = PROJECT_DIR / "결과"
ALLOWED_DIRS = (TEST_DATA_DIR, RESULT_DIR)


def load_config():
    with open(CONFIG_PATH, encoding="utf-8") as f:
        cfg = json.load(f)
    # 상대 경로는 프로젝트 폴더 기준으로 해석
    for key in ("input_dir", "output_dir"):
        p = Path(cfg[key])
        cfg[key] = str(p if p.is_absolute() else PROJECT_DIR / p)
    return cfg


def ensure_outside_project(path_text):
    """일지/결과 폴더가 프로젝트 안이면 멈춘다. 단, 테스트_데이터·결과 폴더는 허용."""
    path = Path(path_text).expanduser().resolve()
    if any(path == d or d in path.parents for d in ALLOWED_DIRS):
        return path
    if path == PROJECT_DIR or PROJECT_DIR in path.parents:
        sys.exit(f"[중단] 데이터 폴더가 프로젝트 안에 있습니다: {path}\n"
                 f"프로젝트 안에는 '테스트_데이터'(가상 일지)와 '결과' 폴더만 쓸 수 있습니다.\n"
                 f"실제 일지는 config.json 에서 프로젝트 밖 폴더로 지정해 주세요.")
    return path
