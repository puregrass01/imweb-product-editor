"""프로그램 파일 위치와 내 데이터 위치.

- 개발용(그냥 python으로 실행): 둘 다 이 파일이 있는 @코드 폴더의 상위 폴더(프로그램 폴더).
- 설치판(PyInstaller로 만든 exe): 프로그램 파일(APP_DIR)은 설치 폴더 안(읽기 전용, 사용방법 등),
  내 데이터(DATA_DIR: API 키, 백업, 저장본, 매칭표, 작업 내역…)는 문서\\아임웹상품수정기 폴더에 둔다.
  그래서 프로그램을 다시 설치·업데이트·삭제해도 내 데이터는 그대로 남는다.
- 환경 변수 IMWEB_DATA_DIR로 데이터 폴더를 바꿀 수 있다(시험·USB 휴대용).
"""
import os
import sys
from pathlib import Path

FROZEN = bool(getattr(sys, "frozen", False))
BASE_DIR = Path(__file__).resolve().parent.parent  # 개발용: 코드(@코드 폴더)의 상위 = 프로그램 폴더
APP_DIR = Path(getattr(sys, "_MEIPASS", "") or Path(__file__).parent) if FROZEN else BASE_DIR
DATA_NAME = "아임웹상품수정기"


def _documents():
    """‘문서’ 폴더(OneDrive로 옮겨져 있어도 Windows가 알려 주는 실제 위치)."""
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(0, 5, 0, 0, buf) == 0 and buf.value:  # CSIDL_PERSONAL
            return Path(buf.value)
    except Exception:
        pass
    return Path.home() / "Documents"


def _data_dir():
    env = os.environ.get("IMWEB_DATA_DIR")
    if env:
        return Path(env)
    return (_documents() / DATA_NAME) if FROZEN else BASE_DIR


DATA_DIR = _data_dir()

# 개발용(이 폴더)에서는 backup·cache·manual·backup_code를 한 폴더에 모아 둔다. 설치판·IMWEB_DATA_DIR 지정 시는 예전처럼 DATA_DIR 바로 아래.
STORE_NAME = "@프로그램 데이터(백업·캐시·사용방법)"
DEV_STORE = BASE_DIR / STORE_NAME
STORE_DIR = DATA_DIR if (FROZEN or os.environ.get("IMWEB_DATA_DIR")) else DEV_STORE  # backup·cache 위치
MANUAL_ROOT = APP_DIR if FROZEN else DEV_STORE  # manual 폴더가 있는 곳

for _d in (DATA_DIR, STORE_DIR):
    try:
        _d.mkdir(parents=True, exist_ok=True)
    except OSError:
        pass
