"""아임웹 상품 상세페이지 수정기 (GUI).

실행: '상품수정기 실행.vbs' 더블클릭 (검은 창 없이 실행) 또는 py imweb_gui.py

화면 구조 (8pt 그리드, 2026-10-26 UI/UX 2차 개선)
- 헤더 56 : 앱 이름 · 몰 선택 · 동기화 상태 | 새로고침 · 작업 내역 · 몰 설정
- 왼쪽 420 : 상품 목록(행 높이 36) + 선택 바(체크하면 ‘선택한 N개 일괄 수정’ 표시). 「목록 접기」로 32px 막대로 접을 수 있다.
  · 상품명(행)을 누르면 그 상품의 상세페이지가 열린다  → 개별 수정
  · 앞의 체크박스는 일괄 수정 대상만 고른다(체크해도 화면이 바뀌지 않는다)
- 작업 영역 : 상품 1개 수정(HTML 코드 + 실제 화면 + 변경점) / 일괄 수정 3단계 + 적용 결과 / 빈 상태
  하단 액션 바(64) : 주요 행동은 항상 우하단 한 곳 (빈 화면에서는 숨김)
- 상태 바 32 : 최근 작업 한 줄, 클릭하면 작업 기록 펼침
- 작업 내역 창 : 적용한 작업(개별·일괄·되돌리기)과 결과를 남기고, 작업 단위로 되돌린다(적용 후 다시 수정된 상품은 건너뜀).

데이터: 상품 목록은 cache/products.json에 저장해 즉시 표시하고 최신 정보는 뒤에서 갱신한다.
안전: 적용 전 원본은 backup/에 저장, 적용 직전 최신 내용 재확인, 일괄 적용은 첫 상품 검증.
"""
import bisect
import collections
import difflib
import hashlib
import html
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
import uuid
import webbrowser
from concurrent.futures import ThreadPoolExecutor
import traceback
import unicodedata
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, ttk

import imweb_openapi as oa
from imweb_paths import APP_DIR, DATA_DIR, FROZEN, MANUAL_ROOT, STORE_DIR
from imweb_api import ImwebClient, ImwebError, read_keys, write_key_file
from imweb_openapi import OpenApi, UnitClient

ROOT = DATA_DIR  # 내 데이터 위치(개발용은 이 폴더, 설치판은 문서\아임웹상품수정기)
BACKUP_DIR = STORE_DIR / "backup"   # 개발용은 @프로그램 데이터(…) 폴더 안, 설치판은 문서\아임웹상품수정기
CACHE_DIR = STORE_DIR / "cache"     # 몰별 폴더: cache/KR, cache/US, cache/JP
SHOPS_FILE = STORE_DIR / "shops.json"  # 마켓(언어 버전) 목록 (개발용은 @프로그램 데이터(…) 폴더 안, 설치판은 문서\아임웹상품수정기)
OPENAPI_FILE = ROOT / "아임웹_OpenAPI_설정.json"  # 새 OpenAPI(미국·일본 언어 버전) 앱 정보와 토큰 — 민감정보
OPENAPI_BASE = oa.BASE
DEFAULT_REDIRECT = "http://localhost:8765/callback"
PREVIEW_FILE = ROOT / "preview" / "미리보기.html"
ERROR_LOG = ROOT / "오류로그.txt"
MANUAL_DIR = MANUAL_ROOT / "manual"    # 사용방법 매뉴얼(HTML + 화면 캡처 img/). 화면이 바뀌면 manual/매뉴얼_캡처.py로 캡처를 다시 만든다
MANUAL_PAGES = [("처음 시작하기", "start"), ("상세페이지 수정 (상품 1개)", "detail"), ("상세페이지 일괄 수정", "bulk"),
                ("썸네일 수정 (상품 1개)", "thumb"), ("썸네일 일괄 수정", "thumb_bulk"), ("되돌리기 · 문제 해결", "help")]
JOBS_FILE = BACKUP_DIR / "작업내역.json"  # 적용한 작업 목록(작업 내역 창·작업 단위 되돌리기용)
MAX_JOBS = 300
SHOP_URL = "https://optic-glass.co.kr/shop_view?idx={}"
DEFAULT_SHOPS = [
    {"id": "KR", "name": "한국", "kind": "v2", "key_file": "아임웹_B2C_API Key.txt", "shop_url": SHOP_URL},
    {"id": "US", "name": "미국", "kind": "v2", "key_file": "아임웹_US_API Key.txt", "shop_url": ""},
    {"id": "JP", "name": "일본", "kind": "v2", "key_file": "아임웹_JP_API Key.txt", "shop_url": ""},
    {"id": "B2B", "name": "B2B", "kind": "v2", "key_file": "아임웹_B2B_API Key.txt", "shop_url": "", "linked": False},  # 별도 쇼핑몰(상품 구성·상품번호가 한국 몰과 다름)
]


def load_shops():
    """마켓(언어 버전) 목록을 shops.json에서 읽는다(없거나 깨졌으면 기본값 + 파일 생성).
    기본은 마켓마다 아임웹에서 발급한 API Key 파일(kind=v2)을 쓴다. 한국·미국·일본은 같은 상품번호의 언어 버전이다.
    kind=unit(새 OpenAPI의 유닛 코드)은 고급/예비 방식이며, 유닛 코드가 없는 unit 항목은 v2로 되돌린다. 키 값은 이 파일에 저장하지 않는다."""
    try:
        data = json.loads(SHOPS_FILE.read_text(encoding="utf-8"))["shops"]
        shops, changed = [], False
        for d in data:
            sid = d["id"]
            kind = d.get("kind") or "v2"
            if kind == "unit" and not d.get("unit_code"):
                kind, changed = "v2", True  # 유닛 연결 없이 unit으로만 표시된 항목 -> 언어별 API Key 방식으로 복구
            sh = {"id": sid, "name": d.get("name", sid), "kind": kind, "shop_url": d.get("shop_url", ""), "linked": bool(d.get("linked", sid != "B2B"))}
            if kind == "v2":
                sh["key_file"] = d.get("key_file") or f"아임웹_{'B2C' if sid == 'KR' else sid}_API Key.txt"
            else:
                sh["unit_code"] = d.get("unit_code", "")
            changed = changed or d.get("kind") != kind or ("key_file" not in d and kind == "v2")
            shops.append(sh)
        if shops:
            if not any(x["id"] == "B2B" for x in shops):  # 예전 shops.json에는 B2B가 없으므로 한 번 추가한다
                shops.append(dict(next(x for x in DEFAULT_SHOPS if x["id"] == "B2B")))
                changed = True
            if changed:
                save_shops(shops)
            return shops
    except (OSError, ValueError, KeyError, TypeError):
        pass
    shops = [dict(d) for d in DEFAULT_SHOPS]
    save_shops(shops)
    return shops


def save_shops(shops):
    try:
        SHOPS_FILE.write_text(json.dumps({"shops": shops}, ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass
MAX_PREVIEW = 30
LEFT_W = 420  # 상품 목록 패널 기본 폭(드래그로 340~760 조절, 「목록 접기」로 32px) — 남은 폭은 코드·화면 비교에 쓴다
ROW_H = 36    # 목록 행 높이(마우스 환경 기준, 20px 체크박스 + 위아래 8)
MAX_FAIL_STREAK = 3  # 일괄 적용 중 연속 실패가 이만큼이면 연결 문제로 보고 멈춘다

# ---- 디자인 토큰 — 아임웹 관리자 톤(2026-10-29 1차): 연회색 바탕 · 흰 카드 · 검정 주 버튼 · 파란 링크 · 회색 보조 버튼 ----
# 대비(WCAG 2.1, 직접 계산): text/surface 17.9:1, text2/bg 6.9:1, link/surface 5.4:1, 흰 글자/primary 16.6:1,
# border(입력·체크박스 테두리)/surface 3.2:1, ok/ok_bg 4.9:1, warn/warn_bg 5.5:1, err/err_bg 5.2:1
# 주의: 야간 모드 전환은 '옛 색 → 새 색'으로 다시 칠하므로, 한 팔레트 안에서 값이 같은 토큰은 다른 팔레트에서도 같아야 한다
#       (text와 primary는 거의 같은 검정이지만 야간에서 달라서 값을 1단계 다르게 둔다)
C = {
    "bg": "#ECF0F4", "surface": "#FFFFFF", "line": "#E2E5E9", "border": "#8B919B",
    "text": "#15181E", "text2": "#4B515B", "disabled": "#A9AEB6", "disabled_bg": "#F1F2F4",
    "primary": "#1A1D23", "primary_h": "#30353D", "primary_a": "#08090B",   # 주 버튼(아임웹 ‘저장’처럼 검정)
    "link": "#0062E6", "link_h": "#004DB3", "link_a": "#003A8C",            # 링크·선택 강조(파랑)
    "btn2": "#EEF0F2", "btn2_h": "#E3E6EA", "btn2_a": "#D7DBE0",            # 보조 버튼·세그먼트 바탕(회색 채움, 테두리 없음)
    "open": "#EAF2FF", "checked": "#F4F8FF", "hover": "#F5F6F8",
    "ok": "#0A7A3D", "ok_bg": "#E7F6EC", "warn": "#A14A00", "warn_bg": "#FFF3E3",
    "err": "#C0262D", "err_bg": "#FDECEC",
    "del_bg": "#FEE4E2", "del_hl": "#FDA29B", "add_bg": "#D1FADF", "add_hl": "#6CE9A6",  # 코드 차이 보기(삭제 / 추가)
    "kb": "#DCE8FB", "focus": "#0062E6",
    "del_tag": "#B42318",  # 규칙 행의 ‘삭제’ 표시(흰 배경 대비 6.6:1)
    "off_bg": "#EAECF0",   # 숨긴 영역 카드의 코드 배경
    "hl_cmt": "#6E7781", "hl_tag": "#0B4F8A", "hl_attr": "#B35900", "hl_str": "#0A7A3D",  # HTML 코드 색(주석·태그·속성·값)
}
# 야간 모드 팔레트 — 밝은 팔레트와 같은 이름·같은 짝을 유지한다(값이 서로 달라야 켜고 끌 때 색이 정확히 되돌아온다)
LIGHT = dict(C)
DARK = {
    "bg": "#111418", "surface": "#1A1E24", "line": "#2C323B", "border": "#8A94A6",
    "text": "#E9EBEE", "text2": "#B4BAC4", "disabled": "#69707C", "disabled_bg": "#262B33",
    "primary": "#3E73D0", "primary_h": "#5A8BE0", "primary_a": "#7AA3EA",
    "link": "#7AB0FF", "link_h": "#9CC4FF", "link_a": "#BBD7FF",
    "btn2": "#2B313A", "btn2_h": "#353C46", "btn2_a": "#404853",
    "open": "#22324C", "checked": "#1C2738", "hover": "#232931",
    "ok": "#5BD39B", "ok_bg": "#12301F", "warn": "#F2A65A", "warn_bg": "#33250F",
    "err": "#FF8A80", "err_bg": "#3A1B1A",
    "del_bg": "#4A2125", "del_hl": "#7A2E34", "add_bg": "#17402A", "add_hl": "#23663F",
    "kb": "#2B3A55", "focus": "#7AB0FF", "del_tag": "#FF9C93", "off_bg": "#2E3541",
    "hl_cmt": "#7D8590", "hl_tag": "#79B8FF", "hl_attr": "#F0A35E", "hl_str": "#7EE2A8",
}
THEME_FILE = STORE_DIR / "화면설정.json"  # 야간 모드 등 화면 설정


def load_dark():
    try:
        return bool(json.loads(THEME_FILE.read_text(encoding="utf-8")).get("dark"))
    except (OSError, ValueError, AttributeError):
        return False


def save_dark(on):
    try:
        THEME_FILE.write_text(json.dumps({"dark": bool(on)}), encoding="utf-8")
    except OSError:
        pass


if load_dark():
    C.update(DARK)
FONT = "Malgun Gothic"
F_BODY, F_BOLD, F_SMALL = (FONT, 10), (FONT, 10, "bold"), (FONT, 9)
F_STEP, F_STEP_B, F_CAP = (FONT, 12), (FONT, 12, "bold"), (FONT, 12, "bold")  # 단계 표시 / 전·후 제목
F_H1, F_H2, F_CODE = (FONT, 12, "bold"), (FONT, 14, "bold"), ("Consolas", 10)

FIT_CSS = "<style>body{margin:8px;word-break:break-all}img,table,iframe,video{max-width:100%!important;height:auto}</style>"
PLACEHOLDER = "<body style='font-family:sans-serif;color:#667085;padding:20px'>{}</body>"
STEPS = ("변경 방법 정하기", "변경 결과 확인", "쇼핑몰에 적용")

MODES = [  # (키, 라디오 문구, 왼쪽 칸 라벨, 오른쪽 칸 라벨)
    ("replace", "특정 내용을 찾아서 바꾸기", "찾을 내용", "바꿀 내용"),
    ("prepend", "맨 앞에 내용 추가", "맨 앞에 추가할 내용", None),
    ("append", "맨 뒤에 내용 추가", "맨 뒤에 추가할 내용", None),
    ("replace_all", "상세페이지 전체를 새 내용으로 교체", "새 상세페이지 내용", None),
    ("section", "옵틱글래스 영역(A~D)별로 바꾸기", "", None),  # 옵틱글래스 상품 전용: 고른 영역의 코드만 바꾼다
]
SEC_NAMES = {"A": "이미지 조건표", "B": "상세페이지 상단", "C": "상세페이지", "D": "상세페이지 하단"}  # 영역 이름은 상품마다 조금씩 달라 알파벳을 기준으로 삼는다
SEC_ACTIONS = [  # (키, 문구, 입력칸 라벨)
    ("replace", "찾아서 바꾸기", ""),
    ("prepend", "영역 맨 앞에 추가", "영역 맨 앞에 추가할 내용"),
    ("append", "영역 맨 뒤에 추가", "영역 맨 뒤에 추가할 내용"),
    ("replace_all", "영역 전체를 새 내용으로 교체", "영역에 넣을 새 내용"),
]

HtmlFrame = None  # tkinterweb는 처음 필요할 때 불러온다(시작 속도 최적화)


def ensure_web():
    global HtmlFrame
    if HtmlFrame:
        return True
    try:
        from tkinterweb import HtmlFrame as H
    except ImportError:  # 처음 한 번만 자동 설치
        exe = sys.executable.replace("pythonw", "python")
        subprocess.run([exe, "-m", "pip", "install", "tkinterweb"], capture_output=True, creationflags=0x08000000)
        try:
            from tkinterweb import HtmlFrame as H
        except ImportError:
            return False
    HtmlFrame = H
    return True


# 옵틱글래스 상세페이지 영역(HTML 주석 <!--A .이미지 조건표--> 등으로 구분)
SECTION_COLORS = {"A": "#1B4FA8", "B": "#05603A", "C": "#9A3412", "D": "#6B21A8", "": "#475467"}
SECTION_RE = re.compile(r"<!--\s*([A-DＡ-Ｄ])\s*[.．]\s*([^<>]*?)\s*-->")  # 일본 상품은 전각 문자(Ｂ Ｃ Ｄ)로 쓴 주석도 있다
DISABLED_RE = re.compile(r"<!--(?=\s*<)(.*?)-->", re.S)  # 주석 처리된(미리보기에 안 보이는) HTML 블록


OPTIC_WORDS = ("옵틱글래스", "optic glass", "optic-glass", "opticglass", "オプティックグラス")


def is_optic(p):
    text = f"{p.get('name', '')} {p.get('brand', '')}".lower()
    return any(w in text for w in OPTIC_WORDS)


def split_sections(content):
    """영역 주석 기준으로 [{key, title, text}] 로 나눈다(합치면 원본과 완전히 같음). 영역 주석이 없으면 None."""
    ms = list(SECTION_RE.finditer(content))
    if not ms:
        return None
    secs = []
    if ms[0].start() > 0:
        secs.append({"key": "", "title": "첫 영역 앞", "text": content[:ms[0].start()]})
    for i, m in enumerate(ms):
        end = ms[i + 1].start() if i + 1 < len(ms) else len(content)
        secs.append({"key": unicodedata.normalize("NFKC", m.group(1)), "title": m.group(2).strip(), "text": content[m.start():end]})  # 전각 -> 반각 글자로 통일
    assert "".join(x["text"] for x in secs) == content
    return secs


def section_meta(text):
    """(보이는 이미지 수, 주석 처리된 이미지 수)"""
    off = sum(m.group(0).count("<img") for m in DISABLED_RE.finditer(text))
    return text.count("<img") - off, off


def annotate_sections(parts, shown):
    """parts: [(key, title, html)]. 체크한 영역에 색 띠와 제목 띠를 붙여 미리보기에서 구분한다(저장되는 코드에는 영향 없음)."""
    if not any(shown):
        return "".join(t for _, _, t in parts)
    out = []
    for i, (key, title, text) in enumerate(parts):
        if shown[i]:
            col = SECTION_COLORS.get(key, SECTION_COLORS[""])
            label = html.escape(f"{key}. {title}" if key else title)
            out.append(f'<div id="sec{i}" style="border-left:8px solid {col};margin:0;padding:0">'
                       f'<div style="background:{col};color:#FFFFFF;font-weight:bold;font-size:13px;padding:5px 10px">{label}</div>{text}</div>')
        else:
            out.append(text)
    return "".join(out)


def to_int(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return 0


def apply_mode(mode, a, b, old):
    old = old or ""
    if mode == "replace":
        return old.replace(a, b)
    if mode == "prepend":
        return a + old
    if mode == "append":
        return old + a
    return a


def apply_sections(content, keys, action, rules, a):
    """옵틱글래스 상세페이지에서 keys(A~D)로 고른 영역의 본문만 바꾼다. 영역 구분 주석(<!--A .이름-->)과 다른 영역은 그대로 둔다.
    돌려주는 값: (새 내용, 규칙별 치환 횟수 또는 None, 이 상품에서 찾은 고른 영역 집합). 영역 주석이 없으면 원본 그대로."""
    secs = split_sections(content)
    counts = [0] * len(rules) if rules else None
    if not secs:
        return content, counts, set()
    found, out = set(), []
    for s in secs:
        if s["key"] not in keys:
            out.append(s["text"])
            continue
        found.add(s["key"])
        m = SECTION_RE.match(s["text"])
        head, body = s["text"][:m.end()], s["text"][m.end():]
        if action == "replace":
            body, c = apply_rules(rules, body)
            counts = [x + y for x, y in zip(counts, c)]
        elif action == "prepend":
            body = a + body
        elif action == "append":
            body = body + a
        else:
            body = a
        out.append(head + body)
    return "".join(out), counts, found


def apply_rules(rules, text):
    """(찾을 내용, 바꿀 내용) 규칙을 위에서부터 차례로 적용한다. 규칙별 치환 횟수도 함께 돌려준다."""
    counts = []
    for find, repl in rules:
        n = text.count(find)
        counts.append(n)
        if n:
            text = text.replace(find, repl)
    return text, counts


def fmt_eta(n_products, per=1.2):
    sec = int(n_products * per + 0.5)
    return f"{sec // 60}분 {sec % 60}초" if sec >= 60 else f"{sec}초"


def text_hunks(old, new, ctx=40):
    """상세페이지를 고친 부분(바뀐 구간)만 뽑는다: [(앞 문맥, 원래 글, 바뀐 글, 뒤 문맥)].
    다른 마켓의 상세페이지에 ‘같은 수정’을 적용할 때, 그 마켓 내용 전체를 덮어쓰지 않고 이 구간만 찾아 바꾸기 위한 재료다."""
    if len(old) + len(new) > 80000:  # 아주 큰 내용은 줄 단위로(글자 단위 비교가 너무 느려진다)
        a, b = old.splitlines(True), new.splitlines(True)
        sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
        offs = [0]
        for x in a:
            offs.append(offs[-1] + len(x))
        ops = [(t, offs[i1], offs[i2], "".join(b[j1:j2])) for t, i1, i2, j1, j2 in sm.get_opcodes() if t != "equal"]
    else:
        sm = difflib.SequenceMatcher(None, old, new, autojunk=False)
        ops = [(t, i1, i2, new[j1:j2]) for t, i1, i2, j1, j2 in sm.get_opcodes() if t != "equal"]
    return [(old[max(i1 - ctx, 0):i1], old[i1:i2], b, old[i2:i2 + ctx]) for _t, i1, i2, b in ops]


def apply_hunks(target, hunks):
    """다른 마켓의 상세페이지(target)에 같은 수정(hunks)을 적용한다. 돌려주는 값: (새 내용, "") 또는 (None, 못 적용한 이유).
    - 각 수정 구간은 ‘앞 문맥 + 원래 글 + 뒤 문맥’이 target 안에서 정확히 한 곳과 일치할 때만 바꾼다(없거나 여러 곳이면 중단).
    - 하나라도 못 찾으면 전부 적용하지 않는다(일부만 바뀐 상태를 만들지 않는다)."""
    spots = []
    for pre, mid, rep, post in hunks:
        key = pre + mid + post
        if not (pre or post):
            return None, "수정한 곳을 찾을 기준 글이 없어요"
        n = target.count(key)
        if n == 0:
            return None, "수정한 부분을 이 마켓의 내용에서 찾지 못했어요"
        if n > 1:
            return None, "수정한 부분과 같은 내용이 여러 곳에 있어서 위치를 정할 수 없어요"
        i = target.index(key) + len(pre)
        spots.append((i, i + len(mid), rep))
    spots.sort()
    for (a0, a1, _r), (b0, _b1, _r2) in zip(spots, spots[1:]):
        if a1 > b0:
            return None, "수정한 구간이 서로 겹쳐서 위치를 정할 수 없어요"
    out, pos = [], 0
    for a0, a1, rep in spots:
        out.append(target[pos:a0])
        out.append(rep)
        pos = a1
    out.append(target[pos:])
    return "".join(out), ""


def chash(text):
    """상세 설명 비교용 지문(작업 내역에는 내용 대신 지문만 남긴다)."""
    return hashlib.sha1((text or "").encode("utf-8")).hexdigest()[:16]


IMG_CDN = "https://cdn.imweb.me/upload/"
IMG_EXTS = (".jpg", ".jpeg", ".png", ".gif", ".webp")
IMG_FILTERS = [("all", "전체"), ("multi", "이미지 2장 이상"), ("none", "이미지 없음"), ("unreplaced", "썸네일 교체 이력 없음"),
               ("replaced", "썸네일 교체 이력 있음"), ("map_todo", "교체 필요 (매칭표 대상 중 아직 안 올림)"), ("map_new", "매칭표에 없는 새 상품")]  # 목록의 이미지 필터
MAX_UPLOAD = 10 * 1024 * 1024  # PC 이미지 1장의 최대 크기(아임웹에 data 주소로 보내므로 너무 큰 파일은 막는다)
SRC_RE = re.compile(r"https?://[^\s,\"'<>]+|[A-Za-z]:[\\/][^\t\r\n]*?\.(?:jpe?g|png|gif|webp)(?=[\t\s,]|$)", re.I)  # 이미지 주소(URL) 또는 PC 파일 경로
CODE_RE = re.compile(r"\[\s*No\.?\s*(\d+)\s*\]", re.I)  # 상품명 끝의 [No.1505]
FILE_CODE_RE = re.compile(r"No\.?\s*(\d+)", re.I)


def is_url(src):
    return src.lower().startswith(("http://", "https://"))


def img_urls(p):
    """상품의 현재 이미지 주소 목록(첫 번째가 썸네일)."""
    m = p.get("image_url") or {}
    return [IMG_CDN + m[i] for i in (p.get("images") or []) if m.get(i)]


def img_sig(p):
    """이미지 구성 비교용 지문. 이미지를 교체하면 아임웹이 새 ID를 만들므로 ID 목록으로 비교한다."""
    return chash("|".join(p.get("images") or []))


def file_to_data_uri(path):
    """PC 이미지 파일 -> data 주소. 아임웹 API는 파일 업로드 대신 이 주소를 받아 이미지를 그대로 저장한다(2026-10-29 바이트 단위 동일 확인)."""
    import base64
    ext = Path(path).suffix.lower()
    mime = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".gif": "image/gif", ".webp": "image/webp"}.get(ext)
    if not mime:
        raise ImwebError(f"지원하지 않는 이미지 형식이에요: {ext}")
    data = Path(path).read_bytes()
    if len(data) > MAX_UPLOAD:
        raise ImwebError(f"파일이 너무 커요({len(data) / 1048576:.1f}MB, 최대 {MAX_UPLOAD // 1048576}MB): {Path(path).name}")
    return f"data:{mime};base64," + base64.b64encode(data).decode()


def parse_thumb_input(text, targets, by_no):
    """붙여넣은 글에서 [(상품번호, [새 이미지(주소 또는 PC 파일 경로)...])]를 만든다. 돌려주는 값: (행 목록, 오류 목록).
    - '상품번호 ⇥ 이미지 [⇥ 이미지...]' 줄(엑셀에서 복사): 그 상품에만 적용
    - 이미지만 있는 줄들: 체크한(또는 열려 있는) 상품 모두에 같은 이미지 목록으로 적용
    - '#'으로 시작하는 줄은 무시(PC 폴더 찾기에서 ‘확인 필요’ 항목을 이렇게 꺼 둔다)"""
    numbered, shared, errors = {}, [], []
    for ln, line in enumerate(text.splitlines(), 1):
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        ms = list(SRC_RE.finditer(line))
        if not ms:
            errors.append(f"{ln}번째 줄: 이미지 주소(http://…)나 PC 파일 경로(C:\\…\\사진.jpg)가 없어요")
            continue
        srcs = [m.group(0).strip() for m in ms]
        bad = False
        for sr in srcs:
            if is_url(sr):
                continue
            if not os.path.isfile(sr):
                errors.append(f"{ln}번째 줄: 파일을 찾을 수 없어요 ({clip(sr, 40)})")
                bad = True
            elif os.path.getsize(sr) > MAX_UPLOAD:
                errors.append(f"{ln}번째 줄: 파일이 너무 커요({os.path.getsize(sr) / 1048576:.1f}MB, 최대 {MAX_UPLOAD // 1048576}MB)")
                bad = True
        head = line[:ms[0].start()].strip(" \t,:;|-")
        if bad:
            continue
        if not head:
            shared += srcs
            continue
        if not head.isdigit():
            errors.append(f"{ln}번째 줄: 이미지 앞은 상품번호(숫자)만 쓸 수 있어요 ('{clip(head, 12)}')")
            continue
        if head not in by_no:
            errors.append(f"{ln}번째 줄: 상품번호 {head}은(는) 이 몰에 없어요")
        elif head in numbered:
            errors.append(f"{ln}번째 줄: 상품번호 {head}이(가) 두 번 나와요")
        else:
            numbered[head] = srcs
    if numbered and shared:
        errors.append("상품번호가 있는 줄과 이미지만 있는 줄을 함께 쓸 수 없어요")
    if shared:
        if not targets:
            errors.append("이미지만 입력하려면 먼저 목록에서 상품을 체크하거나 상품을 열어 주세요")
        return [(no, list(shared)) for no in targets], errors
    return list(numbered.items()), errors


def natural_key(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def _norm_name(s):
    s = CODE_RE.sub("", s or "").lower().replace("옵틱글래스", "")
    return re.sub(r"[^0-9a-z가-힣ぁ-んァ-ン一-龥]", "", s)


def _xlsx_rows(path):
    """xlsx의 모든 시트를 [(시트이름, [행(글자 목록)])]로 읽는다(표준 라이브러리만 사용)."""
    import zipfile
    import xml.etree.ElementTree as ET
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    out = []
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", ns):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % ns["m"])))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        for sh in wb.find("m:sheets", ns):
            target = rels[sh.get("{%s}id" % ns["r"])].lstrip("/")
            target = target if target.startswith("xl/") else "xl/" + target
            rows = []
            for row in ET.fromstring(z.read(target)).iter("{%s}row" % ns["m"]):
                while row.get("r") and len(rows) < int(row.get("r")) - 1:  # 비어서 빠진 줄도 채워 줄 번호(rows[i] = 엑셀 i+1번째 줄)를 맞춘다
                    rows.append([])
                cells = {}
                for c in row.findall("m:c", ns):
                    col = re.match(r"[A-Z]+", c.get("r")).group(0)
                    idx = 0
                    for ch in col:
                        idx = idx * 26 + ord(ch) - 64
                    v = c.find("m:v", ns)
                    if c.get("t") == "s" and v is not None:
                        val = shared[int(v.text)]
                    elif c.get("t") == "inlineStr":
                        val = "".join(t.text or "" for t in c.iter("{%s}t" % ns["m"]))
                    else:
                        val = v.text if v is not None else ""
                    cells[idx - 1] = (val or "").strip()
                rows.append([cells.get(i, "") for i in range(max(cells) + 1)] if cells else [])
            out.append((sh.get("name"), rows))
    return out


def thumb_key(name):
    """썸네일 파일 이름 비교용 키: 확장자·‘_썸네일’·대소문자·연식 구분 기호(~ - )·중복 밑줄 차이를 무시한다."""
    s = unicodedata.normalize("NFC", str(name)).lower().strip()
    s = re.sub(r"\.(?:jpe?g|png|gif|webp)$", "", s)  # 연식의 점(12.03)을 확장자로 착각하지 않도록 이미지 확장자만 뗀다
    s = re.sub(r"[_\s]*썸네일(?:[_\s]*\d{1,2})?$", "", s)  # ‘_썸네일’, ‘_썸네일_1’
    s = re.sub(r"[~∼〜～–—]", "-", s)
    s = re.sub(r"\s*-\s*", "-", s)  # ‘15.02 - 17.03’ = ‘15.02-17.03’
    return re.sub(r"[_\s,/&()]+", "_", s).strip("_ ")  # ‘M3, M340i Pro’ = ‘M3_M340i_Pro’ (쉼표·빗금·괄호 차이 무시)


def load_thumb_map(path, products):
    """매칭표(엑셀)에서 ‘아임웹 ID ↔ 썸네일 파일명’을 읽는다. 돌려주는 값: ({파일키: [상품번호]}, 정보).
    - 열 이름으로 찾는다: ‘아임웹 ID’ + ‘수정할 파일명 (추천)’(있으면 우선) 또는 ‘썸네일 파일명 (N열)’. 그냥 ‘썸네일.jpg’는 이름이 정해지지 않은 것으로 본다.
    - 쇼핑몰에 없는 상품번호는 건너뛰고 정보에 남긴다."""
    by_no = {str(p["no"]) for p in products}
    want, rec, state = {}, {}, {}  # state: {상품번호: (상태, 기준 해시)} — 기준 매칭표의 4번 시트에서
    for _title, rows in _xlsx_rows(path):
        head = next((r for r in rows if "아임웹 ID" in r), None)
        if not head:
            continue
        ci = head.index("아임웹 ID")
        if "상태" in head and "기준 해시(표 만든 때)" in head:
            cs, cb = head.index("상태"), head.index("기준 해시(표 만든 때)")
            for r in rows[rows.index(head) + 1:]:
                if len(r) > max(ci, cs) and r[ci].strip().isdigit():
                    state.setdefault(r[ci].strip(), (r[cs].strip(), (r[cb] if len(r) > cb else "").strip()))
        cr = head.index("수정할 파일명 (추천)") if "수정할 파일명 (추천)" in head else None
        cn = head.index("썸네일 파일명 (N열)") if "썸네일 파일명 (N열)" in head else None
        if cr is None and cn is None:
            continue
        for r in rows[rows.index(head) + 1:]:
            if len(r) <= ci:
                continue
            ids = re.findall(r"\d+", r[ci])
            for col, dest in ((cr, rec), (cn, want)):
                if col is None or len(r) <= col or not r[col] or thumb_key(r[col]) in ("", "썸네일"):
                    continue
                for i in ids:
                    if r[col] not in dest.setdefault(i, []):
                        dest[i].append(r[col])
    final = {i: rec.get(i) or names for i, names in want.items()}
    final.update({i: n for i, n in rec.items() if i not in final})
    tmap, absent = {}, set()
    for i, names in final.items():
        if i not in by_no:
            absent.add(i)
            continue
        for n in names:
            tmap.setdefault(thumb_key(n), [])
            if i not in tmap[thumb_key(n)]:
                tmap[thumb_key(n)].append(i)
    return tmap, {"products": len(final) - len(absent), "files": len(tmap), "absent": sorted(absent, key=int), "ids": {i for i in final if i not in absent}, "state": state}


TABLE_DIR = ROOT / "썸네일 매칭"                 # 썸네일 기준 엑셀 보관 폴더
TABLE_FILE = TABLE_DIR / "썸네일_매칭표.xlsx"      # (예전 방식) 브랜드 엑셀로 만든 매칭표. 새 차종이 나올 때마다 [매칭표 갱신…]으로 추가분만 합친다
GEN_FILE = TABLE_DIR / "상품 썸네일 매칭.xlsx"     # ★ 썸네일 기준 엑셀(상품번호·상품명·세대·연식·썸네일 이미지명). 썸네일 화면을 열면 자동으로 불러온다
TABLE_OLD = TABLE_DIR / "이전판"                  # 기준을 바꾸기 직전 표를 자동 보관
THUMB_XL_HEAD = ["상품번호", "상품명", "세대", "연식", "썸네일 이미지명"]  # 기준 엑셀·대량 등록 양식의 열(이름·순서 고정)
THUMB_XL_EXAMPLES = [  # 양식의 예시 줄: 상품번호가 숫자가 아니라서(‘예시)’) 읽을 때 자동으로 건너뛴다 → 지우지 않아도 적용되지 않음
    ["예시) 2154", "옵틱글래스 푸조 208 광각미러 [No.1505]", "2세대", "19~23", "208_2세대_19-23.png"],
    ["예시) 2150", "옵틱글래스 재규어 F 타입 광각미러 [No.952]", "1세대", "2013~현재", "F 타입_1세대_13-24.png"],
    ["예시) 2151", "옵틱글래스 재규어 X 타입 광각미러 [No.960]", "", "01~09", "X 타입_01-09.png"],
]
THUMB_XL_GUIDE = [
    "1. ‘썸네일 매칭’ 시트에 상품 하나당 한 줄씩 적어요. 첫 줄(열 이름)의 이름과 순서는 바꾸지 마세요.",
    "2. 열 설명",
    "   · A 상품번호 (꼭 필요): 아임웹 상품번호를 숫자로만 적어요. 예) 2154",
    "   · B 상품명 (참고용): 내가 알아보기 위한 칸이에요. 비워 둬도 돼요.",
    "   · C 세대 · D 연식 (있으면 좋음): 같은 차종 이름 상품이 여러 개일 때 이미지를 구분하는 데 써요. 예) 2세대 / 19~23",
    "   · E 썸네일 이미지명 (꼭 필요): 올릴 이미지 파일 이름이에요. 프로그램에서 고른 폴더 안의 같은 이름 파일이 그 상품의 썸네일이 돼요. 예) 208_2세대_19-23.png",
    "3. 회색 ‘예시)’ 줄은 보기용이라 쇼핑몰에 적용되지 않아요. 지워도 되고 그대로 둬도 돼요.",
    "4. 다 적었으면 저장하고, 프로그램의 [엑셀로 썸네일 교체] → 1번 [다른 매칭표 선택…]에서 이 파일을 고른 뒤 2번에서 이미지 폴더를 고르세요.",
    "5. 지금 보고 있는 마켓(한국·미국·일본·B2B)의 상품번호로 찾아요. 쇼핑몰에 없는 상품번호는 건너뛰어요.",
    "6. 썸네일 기준 엑셀(프로그램 폴더의 ‘썸네일 매칭\\상품 썸네일 매칭.xlsx’)도 이 양식과 같은 구조예요. 새 상품은 기준 엑셀에도 한 줄 추가해 두면 다음부터 자동으로 쓰여요.",
]
_TCOLS = ["브랜드 파일명", "행번호", "아임웹 ID", "상품명", "썸네일 파일명 (N열)", "조견표 파일명", "상태", "비고"]
_HCOLS = ["날짜", "유형", "아임웹 ID", "상품명", "이전 파일명", "이후 파일명", "브랜드 파일명"]
_GENERIC_THUMB = ("", "썸네일")  # 이름이 정해지지 않은 대표 이미지(‘썸네일.jpg’·빈칸)


def thumb_hash(p):
    """상품의 지금 대표 이미지(썸네일) 파일 이름(확장자 뺀 해시). 쇼핑몰 내보내기 엑셀의 Q열(대표이미지URL) 끝부분과 같은 값이다.
    일괄등록으로 올라간 이미지는 13자리, 아임웹 화면에서 개별 등록한 이미지는 16자리."""
    m = p.get("image_url") or {}
    first = next(iter(p.get("images") or []), None)
    return Path(m.get(first, "")).stem if first else ""


def scan_brand_excels(src_dir, products):
    """브랜드 상품등록 엑셀(‘대표 이미지 파일명’ 열이 있는 ‘버전2 내차종찾기 -○○.xlsx’)의 각 줄을 쇼핑몰 상품번호와 연결한다. 쇼핑몰은 읽기만 한다.
    돌려주는 값: ([(브랜드 파일, 엑셀 줄번호, 상품번호(없으면 ''), 상품명, 썸네일 파일명, 조견표 파일명, 비고)], 읽은 파일 수).
    - 연결: 상품명이 같은 상품(같은 이름이 여럿이면 엑셀 줄 순서 ↔ 상품번호 작은 순서) → 이름이 달라진 줄은 [No.코드]가 같은 상품 중 이름이 가장 비슷한 것"""
    import urllib.parse
    files = [f for f in sorted(Path(src_dir).glob("*.xlsx")) if not f.name.startswith("~$")]
    src = []  # (브랜드 파일, 엑셀 줄번호, 상품명, 썸네일 파일명, 조견표 파일명)
    for f in files:
        try:
            sheets = _xlsx_rows(f)
        except Exception:
            continue
        for _t, data in sheets:
            head = next((r for r in data[:3] if "대표 이미지 파일명" in r and "상품명" in r), None)
            if not head:
                continue
            cn, cname = head.index("대표 이미지 파일명"), head.index("상품명")
            chtml = head.index("상품 상세정보") if "상품 상세정보" in head else None
            for i in range(data.index(head) + 3, len(data)):  # 머리글 아래 설명 2줄(필수/선택사항, 안내문)은 건너뛴다
                r = data[i]
                if len(r) <= cname or not r[cname].strip():
                    continue
                html_ = r[chtml] if chtml is not None and len(r) > chtml else ""
                ref = ""
                for u in re.findall(r"<img[^>]+src=[\"']([^\"']+)", html_):
                    u = urllib.parse.unquote(u)
                    if "/조견표/" in u:
                        ref = u.rsplit("/", 1)[-1]
                        break
                src.append((f.name, i + 1, r[cname].strip(), (r[cn] if len(r) > cn else "").strip(), ref))
            break  # 첫 번째로 찾은 시트만 사용
    if not src:
        raise ImwebError("이 폴더에서 ‘대표 이미지 파일명’ 열이 있는 상품등록 엑셀(.xlsx)을 찾지 못했어요.")
    norm = lambda s: re.sub(r"\s+", " ", unicodedata.normalize("NFC", s or "")).strip()
    by_name = {}
    for p in sorted(products, key=lambda p: int(p["no"])):
        by_name.setdefault(norm(p.get("name")), []).append(str(p["no"]))
    shop_name = {str(p["no"]): p.get("name", "") for p in products}
    code_re = re.compile(r"\[\s*No\.?\s*([^\]\s]+)\s*\]", re.I)  # 숫자뿐 아니라 K147·H123-1·S101 같은 코드도
    by_code = {}
    for p in products:
        m = code_re.search(p.get("name", ""))
        if m:
            by_code.setdefault(m.group(1).upper(), []).append(str(p["no"]))
    taken, pos, got, note = set(), {}, {}, {}
    for k, row in enumerate(src):  # ① 이름이 같은 상품
        ids = by_name.get(norm(row[2]), [])
        j = pos.get(norm(row[2]), 0)
        if j < len(ids):
            if len(ids) > 1:
                note[k] = f"같은 이름 상품 {len(ids)}개 중 {j + 1}번째로 연결(순서 기준 — 맞는지 확인)"
            got[k] = ids[j]
            taken.add(ids[j])
            pos[norm(row[2])] = j + 1
    for k, row in enumerate(src):  # ② 이름이 달라진 줄: 코드가 같은 상품 중 이름이 가장 비슷한 것
        if k in got:
            continue
        m = code_re.search(row[2])
        cands = by_code.get(m.group(1).upper(), []) if m else []  # 이미 다른 줄에 연결된 상품도 후보(두 줄이 한 상품으로 합쳐 등록된 경우)
        if cands:
            best = max(cands, key=lambda n: (difflib.SequenceMatcher(None, norm(row[2]), norm(shop_name[n])).ratio(), n not in taken))
            if difflib.SequenceMatcher(None, norm(row[2]), norm(shop_name[best])).ratio() >= 0.6:
                got[k] = best
                if best in taken:
                    note[k] = "다른 줄과 같은 상품에 연결됨(두 줄이 한 상품으로 통합 등록됐는지 확인)"
                taken.add(best)
    return [(bf, rn, got.get(k, ""), name, thumb, ref, note.get(k, "")) for k, (bf, rn, name, thumb, ref) in enumerate(src)], len(files)


def read_table_rows(path):
    """저장해 둔 매칭표에서 줄들·갱신 이력·기준 해시를 읽는다. 돌려주는 값: ([(브랜드 파일, 줄번호, 상품번호, 상품명, 썸네일, 조견표, 비고)], [이력 줄], {상품번호: 기준 해시}, {상품번호: Q열 해시})."""
    rows, hist, base, qold = [], [], {}, {}
    for _t, data in _xlsx_rows(path):
        head = next((r for r in data[:3] if "아임웹 ID" in r), None)
        if not head:
            continue
        if "썸네일 파일명 (N열)" in head and "상태" in head:
            ix = {h: head.index(h) for h in _TCOLS if h in head}
            g_ = lambda r, h: (r[ix[h]] if h in ix and len(r) > ix[h] else "").strip()
            for r in data[data.index(head) + 1:]:
                if not any(r):
                    continue
                keep = " · ".join(x for x in g_(r, "비고").split(" · ") if x and not x.startswith("쇼핑몰 상품명:"))  # 쇼핑몰 이름 차이는 갱신할 때마다 다시 계산한다
                rows.append((g_(r, "브랜드 파일명"), int(g_(r, "행번호") or 0), g_(r, "아임웹 ID"), g_(r, "상품명"), g_(r, "썸네일 파일명 (N열)"), g_(r, "조견표 파일명"), keep))
                if "기준 해시(표 만든 때)" in head:
                    bh = (r[head.index("기준 해시(표 만든 때)")] if len(r) > head.index("기준 해시(표 만든 때)") else "").strip()
                    if bh and g_(r, "아임웹 ID"):
                        base.setdefault(g_(r, "아임웹 ID"), bh)  # 처음 기록한 값을 계속 유지한다
                if "Q열 해시(내보내기)" in head and g_(r, "아임웹 ID"):
                    qh_ = (r[head.index("Q열 해시(내보내기)")] if len(r) > head.index("Q열 해시(내보내기)") else "").strip()
                    if qh_:
                        qold.setdefault(g_(r, "아임웹 ID"), qh_)
        elif "이전 파일명" in head:
            hist = [tuple((r[i] if len(r) > i else "").strip() for i in range(len(_HCOLS))) for r in data[data.index(head) + 1:] if any(r)][::-1]  # 파일에는 최근 것이 위에 있으므로 오래된 순으로 되돌린다
    return rows, hist, base, qold


def merge_table_rows(old, new, scanned):
    """기준표(old)에서 이번에 다시 읽은 브랜드 엑셀(scanned)의 줄만 새로 읽은 줄(new)로 바꾼다 — 읽지 않은 브랜드는 그대로 둔다.
    돌려주는 값: (합친 줄들, 이력 줄들(날짜 없이)). 이력: 추가(새 상품) / 변경(썸네일 파일명이 바뀜) / 삭제(엑셀에서 사라진 줄)."""
    scanned = set(scanned)
    kept = [r for r in old if r[0] not in scanned]
    gone = [r for r in old if r[0] in scanned]
    before, after, names = {}, {}, {}
    for r in old:
        if r[2]:
            before.setdefault(r[2], []).append(r[4])
    for r in new:
        if r[2]:
            after.setdefault(r[2], []).append(r[4])
            names[r[2]] = r[3]
    for r in old:
        names.setdefault(r[2], r[3])
    ev = []
    bf_of = {r[2]: r[0] for r in new if r[2]}
    for pid, th in after.items():
        if pid not in before:
            ev.append(("추가", pid, names[pid], "", " + ".join(th), bf_of[pid]))
        elif sorted(before[pid]) != sorted(th):
            ev.append(("변경", pid, names[pid], " + ".join(before[pid]), " + ".join(th), bf_of[pid]))
    for r in gone:
        if r[2] and r[2] not in after and not any(r[2] == x[2] for x in kept):
            ev.append(("삭제", r[2], r[3], r[4], "", r[0]))
    return sorted(kept + list(new), key=lambda r: (r[0], r[1])), ev


def q_hashes(export_path):
    """쇼핑몰 내보내기 엑셀(상품_전체_….xlsx)의 ‘대표이미지URL’(Q열)에서 {상품번호: 해시(파일 이름)}를 읽는다.
    API로는 읽을 수 없는 값이다(API의 image_url 파일명과 다름). 13자리는 일괄등록, 16자리는 개별등록으로 보인다."""
    out = {}
    for _t, data in _xlsx_rows(export_path)[:1]:
        head = data[0]
        ci, cu = head.index("상품번호"), head.index("대표이미지URL")
        for r in data[1:]:
            m = re.search(r"/([0-9a-f]+)\.\w+$", r[cu]) if len(r) > cu else None
            if m and len(r) > ci:
                out[r[ci].strip()] = m.group(1)
    return out


def assemble_table(raw, products, history=(), baseline=None, qhash=None):
    """줄들(브랜드 파일, 줄번호, 상품번호, 상품명, 썸네일, 조견표, 비고)에 지금 쇼핑몰 상태를 맞춰 상태를 매기고 엑셀 시트 내용을 만든다.
    돌려주는 값: {"sheets": [(시트이름, 머리글, 줄들, 열너비)], "stats": {...}}.
    상태: 쇼핑몰에 없음 > 파일명 미지정(‘썸네일.jpg’/빈칸) > 동일썸네일 공유 > 조견표 누락 > 상품명 불일치 > 정상"""
    norm = lambda s: re.sub(r"\s+", " ", unicodedata.normalize("NFC", s or "")).strip()
    shop_name = {str(p["no"]): p.get("name", "") for p in products}
    now_hash = {str(p["no"]): thumb_hash(p) for p in products}
    qh = dict(qhash or {})  # 내보내기 Q열 해시(API로는 못 읽는 값)
    base = dict(baseline or {})  # 기준 해시 = 표에 처음 올린 때의 썸네일. 이후 쇼핑몰 값이 달라지면 ‘교체됨’
    for r in raw:
        if r[2] in now_hash and r[2] not in base and now_hash[r[2]]:
            base[r[2]] = now_hash[r[2]]
    share = {}
    for k, r in enumerate(raw):
        if r[2] in shop_name and thumb_key(r[4]) not in _GENERIC_THUMB:
            share.setdefault(thumb_key(r[4]), []).append(k)
    final = []
    for k, (bf, rn, pid, name, thumb, ref, note) in enumerate(raw):
        ok = pid in shop_name
        if not ok:
            st = "쇼핑몰에 없음"
        elif thumb_key(thumb) in _GENERIC_THUMB:
            st = "파일명 미지정"
        elif len(share.get(thumb_key(thumb), [])) > 1:
            st = "동일썸네일 공유"
        elif not ref:
            st = "조견표 누락"
        elif norm(shop_name[pid]) != norm(name):
            st = "상품명 불일치"
        else:
            st = "정상"
        why = f"쇼핑몰 상품명: {shop_name[pid]}" if ok and norm(shop_name[pid]) != norm(name) else ""
        final.append((bf, rn, pid, name, thumb, ref, st, " · ".join(x for x in (why, note) if x), why))
    num = lambda v: int(v) if str(v).isdigit() else v
    s1 = [(bf, rn, num(pid), name, thumb or "(빈칸)", ref, (Path(ref).stem + "_썸네일.jpg") if ref else "", "쇼핑몰에 등록됨")
          for bf, rn, pid, name, thumb, ref, st, _n, _w in final if st == "파일명 미지정"]
    s2 = []
    for bf, rn, pid, name, thumb, ref, st, _n, why in final:
        if st == "상품명 불일치":
            s2.append(("상품명 다름", bf, rn, num(pid), name, f"{why} — 엑셀과 쇼핑몰 중 맞는 쪽으로 통일", thumb))
        elif st == "조견표 누락":
            s2.append(("상세페이지 조견표 누락", bf, rn, num(pid), "상품 상세정보 열에 조견표 이미지(/조견표/…)가 없음", "상세페이지 맨 위에 차종 조견표 이미지 추가 필요", thumb))
        elif st == "쇼핑몰에 없음":
            s2.append(("쇼핑몰에 없음", bf, rn, num(pid), name, "같은 이름·코드의 상품을 쇼핑몰에서 찾지 못함 — 등록이 안 됐거나 이름이 크게 바뀐 줄", thumb))
    s3, gi = [], 0
    for ks in share.values():
        if len(ks) < 2:
            continue
        gi += 1
        for k in ks:
            bf, rn, pid, name, thumb, ref, _st, _n, _w = final[k]
            s3.append((f"공유그룹 {gi}", bf, rn, name, thumb, ref))
    used = {r[2] for r in raw if r[2]}
    only_shop = [p for p in sorted(products, key=lambda p: int(p["no"])) if str(p["no"]) not in used and "[No." in p.get("name", "")]
    s5 = [(int(p["no"]), p.get("name", ""), "표에 없는 상품 — 새 차종이면 브랜드 엑셀에 줄을 추가한 뒤 [매칭표 갱신…]") for p in only_shop]
    def hcols(pid, thumb, st):
        cur, b, q_ = now_hash.get(pid, ""), base.get(pid, ""), qh.get(pid, "")
        kind = {16: "개별등록 추정(16자리)", 13: "일괄등록(13자리)"}.get(len(q_), "")
        if st in ("쇼핑몰에 없음", "파일명 미지정"):
            done = "해당 없음"
        else:
            done = "교체됨" if cur != b else "아직"
        return cur, b, done, q_, kind
    s4 = [(bf, rn, num(pid), name, thumb, ref, st, *hcols(pid, thumb, st), n) for bf, rn, pid, name, thumb, ref, st, n, _w in final]
    s6 = [tuple(num(c) if i == 2 else c for i, c in enumerate(h)) for h in reversed(list(history))]  # 최근 것이 위로
    W = lambda *a: list(a)
    sheets = [
        (f"1_썸네일미지정_{len(s1)}건", ["브랜드 파일명", "행번호", "아임웹 ID", "상품명", "현재 N열", "조견표 파일명 (참고)", "수정할 파일명 (추천)", "비고"], s1, W(34, 8, 10, 48, 14, 30, 34, 18)),
        (f"2_상품명및조견표오류_{len(s2)}건", ["수정 유형", "브랜드 파일명", "행번호", "아임웹 ID", "현재 상태 (수정 전)", "수정해야 할 내용 (조치사항)", "현재 썸네일 파일명"], s2, W(24, 34, 8, 10, 50, 60, 34)),
        (f"3_동일썸네일공유_{len(s3)}건", ["그룹", "브랜드 파일명", "행번호", "상품명 (No.번호 차이 확인)", "공유 중인 썸네일 파일명 (N열)", "조견표 파일명 (스펙 차이 확인)"], s3, W(12, 34, 8, 48, 40, 30)),
        ("4_전체상품_간편조회", _TCOLS[:7] + ["현재 썸네일 해시", "기준 해시(표 만든 때)", "교체 여부", "Q열 해시(내보내기)", "등록 방식", "비고"], s4, W(34, 8, 10, 48, 40, 30, 16, 18, 18, 10, 20, 22, 60)),
        (f"5_표에없는쇼핑몰상품_{len(s5)}건", ["아임웹 ID", "쇼핑몰 상품명", "비고"], s5, W(10, 60, 60)),
        ("6_갱신이력", _HCOLS, s6, W(18, 8, 10, 48, 40, 40, 34)),
    ]
    cnt = collections.Counter(f[6] for f in final)
    todo = collections.Counter(r[9] for r in s4)
    return {"sheets": sheets, "stats": {"rows": len(final), "교체여부": dict(todo), "status": dict(cnt), "only_shop": len(only_shop), "brands": len({r[0] for r in raw})}}


def backup_master_table():
    """갱신 직전의 기준 매칭표를 ‘매칭표/이전판’에 날짜·시간 이름으로 보관한다."""
    if not TABLE_FILE.exists():
        return None
    TABLE_OLD.mkdir(parents=True, exist_ok=True)
    dst = TABLE_OLD / f"썸네일_매칭표_{datetime.fromtimestamp(TABLE_FILE.stat().st_mtime):%Y%m%d_%H%M%S}.xlsx"
    shutil.copy2(TABLE_FILE, dst)
    return dst


def save_master_table(sheets):
    """기준 매칭표를 저장한다(이전 표는 먼저 보관). 엑셀에서 열려 있으면 OSError."""
    TABLE_DIR.mkdir(parents=True, exist_ok=True)
    backup_master_table()
    tmp = TABLE_FILE.with_suffix(".tmp")
    write_xlsx(tmp, sheets)
    os.replace(tmp, TABLE_FILE)


def write_xlsx(path, sheets):
    """표준 라이브러리만으로 xlsx를 쓴다. sheets: [(시트이름, 머리글, 줄들, 열너비[, 옵션])] — 첫 줄 고정·필터·머리글 굵게.
    옵션(dict, 생략 가능): head_style(1 = 연파랑 굵게(기본) / 2 = 진파랑 바탕·흰 굵은 글자·가운데), row_style({줄 번호(0부터): 3 = 회색 기울임(예시 줄)}), filter(기본 True)."""
    import zipfile
    from xml.sax.saxutils import escape
    bad = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
    bad_name = re.compile(r"[\[\]\\/*?:]")  # 시트 이름에 못 쓰는 글자

    def col(n):
        s = ""
        while True:
            n, r = divmod(n, 26)
            s = chr(65 + r) + s
            if n == 0:
                return s
            n -= 1

    def cell(ref, v, style=0):
        st = f' s="{style}"' if style else ""
        if isinstance(v, int) and not isinstance(v, bool):
            return f'<c r="{ref}"{st}><v>{v}</v></c>'
        return f'<c r="{ref}"{st} t="inlineStr"><is><t xml:space="preserve">{escape(bad.sub("", str(v)))}</t></is></c>'

    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   + "".join(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(len(sheets))) + "</Types>")
        z.writestr("_rels/.rels", head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", head + f'<workbook {ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + "".join(f'<sheet name="{escape(bad_name.sub("", sh[0])[:31])}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, sh in enumerate(sheets)) + "</sheets></workbook>")
        z.writestr("xl/_rels/workbook.xml.rels", head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>' for i in range(len(sheets)))
                   + f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", head + f'<styleSheet {ns}><fonts count="4"><font><sz val="11"/><name val="Malgun Gothic"/></font><font><b/><sz val="11"/><name val="Malgun Gothic"/></font>'
                   '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Malgun Gothic"/></font><font><i/><sz val="11"/><color rgb="FF667085"/><name val="Malgun Gothic"/></font></fonts>'
                   '<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDCE6F7"/></patternFill></fill>'
                   '<fill><patternFill patternType="solid"><fgColor rgb="FF2F5597"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F4F7"/></patternFill></fill></fills>'
                   '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                   '<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
                   '<xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
                   '<xf numFmtId="0" fontId="3" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>')
        for i, sh in enumerate(sheets):
            _name, header, rows, widths = sh[:4]
            opt = sh[4] if len(sh) > 4 else {}
            hs, rs = opt.get("head_style", 1), opt.get("row_style", {})
            body = ['<row r="1">' + "".join(cell(f"{col(c)}1", h, hs) for c, h in enumerate(header)) + "</row>"]
            for r, row in enumerate(rows, 2):
                st = rs.get(r - 2, 0)
                body.append(f'<row r="{r}">' + "".join(cell(f"{col(c)}{r}", v, st) for c, v in enumerate(row) if v != "" or st) + "</row>")
            last = f"{col(len(header) - 1)}{max(len(rows) + 1, 1)}"
            flt = f'<autoFilter ref="A1:{last}"/>' if opt.get("filter", True) else ""
            z.writestr(f"xl/worksheets/sheet{i + 1}.xml", head + f'<worksheet {ns}><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
                       '<cols>' + "".join(f'<col min="{c + 1}" max="{c + 1}" width="{w}" customWidth="1"/>' for c, w in enumerate(widths)) + "</cols>"
                       f'<sheetData>{"".join(body)}</sheetData>{flt}</worksheet>')


def write_thumb_template(path):
    """썸네일 대량 등록 양식(예시 파일)을 만든다: 기준 엑셀(상품 썸네일 매칭.xlsx)과 같은 열 + 회색 예시 줄 + ‘작성 방법’ 시트."""
    widths = [12, 60, 16, 18, 60]
    write_xlsx(path, [("썸네일 매칭", THUMB_XL_HEAD, [list(r) for r in THUMB_XL_EXAMPLES], widths,
                       {"head_style": 2, "row_style": {i: 3 for i in range(len(THUMB_XL_EXAMPLES))}}),
                      ("작성 방법", ["썸네일 대량 등록 양식 · 작성 방법"], [[t] for t in THUMB_XL_GUIDE], [130], {"head_style": 2, "filter": False})])


TITLE_STOP = {"옵틱글래스", "광각미러", "사이드미러"}  # 상품명에서 차종을 가리지 않는 공통 낱말


def _tnorm(s):
    return re.sub(r"[^0-9a-z가-힣ぁ-んァ-ン一-龥]", "", unicodedata.normalize("NFC", str(s)).lower())


def _image_model(text):
    """이미지 파일·폴더 이름의 차종 부분: ‘3시리즈_7세대_19.03-현재_썸네일’ → ‘3시리즈’ (첫 ‘_’ 앞)."""
    s = re.sub(r"[_\s]*썸네일$", "", re.sub(r"\.(?:jpe?g|png|gif|webp)$", "", str(text), flags=re.I))
    return _tnorm(s.split("_")[0])


_PHASES = (("페리", ("페이스리프트", "페리", "마이너체인지", "부분변경", "f/l", "fl")), ("초기", ("초기",)), ("중기", ("중기",)),
           ("전기", ("전기형", "전기")), ("후기", ("후기형", "후기")))


def gen_info(text):
    """‘5세대 전기형 · 05.05~09.02’, ‘3시리즈_5세대 전기_05.05-09.02’ 같은 글에서 (세대, 시기, 시작(연,월), 끝 연)을 뽑는다. 없으면 None."""
    s = unicodedata.normalize("NFC", str(text or "")).lower()
    m = re.search(r"(\d+(?:\.\d+)?)\s*세대", s)
    g = m.group(1) if m else None
    s = re.sub(r"\d+(?:\.\d+)?\s*세대", " ", s)
    ph = next((name for name, words in _PHASES if any(w in s for w in words)), None)
    s = re.sub(r"\d+\s*인승|\d+\s*도어|\d+\s*차", " ", s)
    ys = [(y[-2:], mo) for y, mo in re.findall(r"(?<!\d)(\d{4}|\d{2})(?:\s*[.년]\s*(\d{1,2}))?(?!\d)", s)]
    start = ys[0] if ys else None
    end = ys[1][0] if len(ys) > 1 else None
    return (g, ph, start, end) if (g or start) else None


def gen_score(a, b):
    """세대·연식 정보 두 개가 얼마나 같은지(높을수록 같음, 음수는 서로 다름)."""
    s = 0
    if a[0] and b[0]:
        s += 4 if a[0] == b[0] else -6
    if a[1] and b[1]:
        s += 2 if a[1] == b[1] else -3
    elif a[1] or b[1]:
        s -= 0.5
    if a[2] and b[2]:
        s += 3 if a[2][0] == b[2][0] else -3
        if a[2][0] == b[2][0] and a[2][1] and b[2][1]:
            s += 1 if int(a[2][1]) == int(b[2][1]) else -1
    if a[3] and b[3]:
        s += 1 if a[3] == b[3] else -1
    return s


def load_gen_table(path):
    """세대·연식표(엑셀: ‘상품번호’ + ‘세대’ [+ ‘연식’] 열)를 읽는다. 돌려주는 값: {상품번호: ‘세대 연식’ 글}.
    여러 차종을 한 칸에 줄바꿈으로 적은 상품(예: ‘5시리즈: 7세대⏎3시리즈: 7세대’)은 한 이미지로 정할 수 없어 건너뛴다."""
    out = {}
    for _title, rows in _xlsx_rows(path):
        head = next((r for r in rows[:5] if "상품번호" in r and "세대" in r), None)
        if not head:
            continue
        ci, cg = head.index("상품번호"), head.index("세대")
        cy = head.index("연식") if "연식" in head else None
        for r in rows[rows.index(head) + 1:]:
            if len(r) <= max(ci, cg) or not r[ci].strip().isdigit():
                continue
            g, y = r[cg].strip(), (r[cy].strip() if cy is not None and len(r) > cy else "")
            if (g or y) and "\n" not in g + y and r[ci].strip() not in out:
                out[r[ci].strip()] = f"{g} {y}".strip()
    return out


def load_image_names(path, products):
    """세대·연식표에 적어 둔 이미지 파일명(‘상품번호’ + ‘썸네일 이미지명’ 열)을 매칭표처럼 읽는다. 돌려주는 값: ({파일키: [상품번호]}, 상품 수).
    한 칸에 여러 줄이면(여러 차종 상품) 모두 그 상품의 이미지로 본다. 쇼핑몰에 없는 상품번호는 건너뛴다."""
    by_no = {str(p["no"]) for p in products}
    imap, nos = {}, set()
    for _title, rows in _xlsx_rows(path):
        head = next((r for r in rows[:5] if "상품번호" in r and any("이미지명" in c for c in r)), None)
        if not head:
            continue
        ci, cn = head.index("상품번호"), next(i for i, c in enumerate(head) if "이미지명" in c)
        for r in rows[rows.index(head) + 1:]:
            if len(r) <= max(ci, cn) or not r[ci].strip().isdigit() or r[ci].strip() not in by_no:
                continue
            no = r[ci].strip()
            for name in r[cn].split("\n"):
                k = thumb_key(name)
                if k in _GENERIC_THUMB:
                    continue
                imap.setdefault(k, [])
                if no not in imap[k]:
                    imap[k].append(no)
                nos.add(no)
    return imap, len(nos)


def merge_thumb_maps(base, extra):
    """기준 매칭표(base)에 세대·연식표의 이미지명(extra)을 합친다. extra에 있는 상품은 extra 쪽 파일명만 쓴다(최신 작업본 우선)."""
    if not extra:
        return base
    mine = {no for nos in extra.values() for no in nos}
    out = {k: [n for n in nos if n not in mine] for k, nos in (base or {}).items()}
    out = {k: v for k, v in out.items() if v}
    for k, nos in extra.items():
        out[k] = list(dict.fromkeys(out.get(k, []) + nos))
    return out


def match_by_title(items, products, stop_words=(), gens=None):
    """상품 제목 ↔ 이미지 이름(차종)으로 연결한다. items: [(경로, 폴더 이름들(가까운 것부터), 같은 폴더인지 판단용 부모 경로)].
    상품 제목에서 공통 낱말(옵틱글래스·광각미러·브랜드명·카테고리명, 대상 상품 절반 이상에 나오는 낱말)과 [No.코드]를 빼면 차종만 남는다
    (‘옵틱글래스 BMW 2시리즈 그란쿠페 광각미러 [No.121]’ → ‘2시리즈그란쿠페’). 이미지 이름의 첫 ‘_’ 앞(→ 폴더 이름)과 같으면 연결.
    돌려주는 값: (확실 {상품번호: [경로]}, 확인 필요 [(사유, 상품번호, [경로])], 같은 이름 묶음 [(차종, [상품번호], [경로])], 못 찾은 [items])
    - 차종이 같은 상품이 하나뿐이고 이미지도 하나(또는 같은 폴더·같은 이름의 연번 이미지)면 확실.
    - 같은 차종 이름의 상품이 여럿이거나(세대가 제목에 없음) 한 상품에 서로 다른 이미지가 여러 개 맞으면 ‘같은 이름 묶음’으로 돌려 사용자가 고르게 한다."""
    stop = {_tnorm(w) for w in TITLE_STOP} | {_tnorm(w) for w in stop_words if _tnorm(w)}
    code_any = re.compile(r"\[\s*No\.?[^\]]*\]", re.I)  # [No.190] · [No.H123-1] · [No.104(옵)] 모두
    toks = {str(p["no"]): [t for t in re.split(r"\s+", code_any.sub(" ", str(p.get("name", "")))) if _tnorm(t)] for p in products}
    if len(toks) >= 4:  # 대상 상품 절반 이상에 나오는 낱말(브랜드·상품 종류)은 차종 구분에 쓸모없다
        freq = collections.Counter(w for ts in toks.values() for w in {_tnorm(t) for t in ts})
        stop |= {w for w, c in freq.items() if c >= len(toks) / 2}
    pkey = {}
    for no, ts in toks.items():
        k = "".join(_tnorm(t) for t in ts if _tnorm(t) not in stop)
        if len(k) >= 2:
            pkey[no] = k
    by_key = {}
    for no, k in pkey.items():
        by_key.setdefault(k, []).append(no)
    exact, part, left = {}, {}, []
    for it in items:
        path, folders, _parent = it
        keys = [_image_model(Path(path).name)] + [_image_model(f) for f in folders]
        keys = [k for k in keys if len(k) >= 2 and k not in stop]
        hit = next((k for k in keys if k in by_key), None)
        if hit:
            exact.setdefault(hit, []).append(it)
            continue
        best = None  # 이름 일부가 같음: 이미지 이름이 상품 차종을 포함하거나 그 반대(가장 긴 것)
        for k in keys[:1]:
            cand = [(len(pk), pk) for pk in by_key if len(min(pk, k, key=len)) >= 2 and (pk in k or k in pk)]
            if cand:
                best = max(cand)[1]
        if best:
            part.setdefault(best, []).append(it)
        else:
            left.append(it)

    def base(p):  # ‘X5_1.jpg’, ‘X5_2.jpg’처럼 끝 번호만 다른 이미지는 같은 상품의 여러 장으로 본다
        return re.sub(r"[_\s\-()]*\d{1,2}\)?$", "", thumb_key(Path(p).name))

    gens = gens or {}

    def img_gen(it):  # 이미지 이름의 차종 뒤 부분(‘_7세대_19.03-현재’) → 없으면 가까운 폴더 이름에서
        for t in [Path(it[0]).name] + list(it[1]):
            t = re.sub(r"\.(?:jpe?g|png|gif|webp)$", "", t, flags=re.I)
            gi = gen_info(" ".join(t.split("_")[1:])) if "_" in t else None
            if gi:
                return gi
        return None

    def by_gen(k, nos, its, why_part=None):
        """세대·연식표로 같은 이름 묶음의 상품 ↔ 이미지를 짝짓는다. 남은 것은 다시 묶음으로 돌려준다."""
        pg = {no: gen_info(gens[no]) for no in nos if no in gens}
        pg = {no: g for no, g in pg.items() if g}
        ig = {it[0]: img_gen(it) for it in its}
        if not pg or not any(ig.values()):
            return [], [], list(nos), [it[0] for it in its]
        sc = {(no, p): gen_score(g, ig[p]) for no, g in pg.items() for p in ig if ig[p]}
        got, got_maybe, used_no, used_p = {}, [], set(), set()
        for (no, p), s in sorted(sc.items(), key=lambda x: -x[1]):
            if s < 4 or no in used_no or p in used_p:
                continue
            tie = any(v == s for (n2, p2), v in sc.items() if (n2 == no) != (p2 == p) and n2 not in used_no and p2 not in used_p)
            used_no.add(no)
            used_p.add(p)
            if tie or why_part:
                got_maybe.append((f"{why_part or '같은 이름'} · 세대·연식이 맞음(‘{gens[no]}’)" + (" · 점수가 같은 후보가 있어요" if tie else ""), no, [p]))
            else:
                got[no] = [p]
        return got, got_maybe, [n for n in nos if n not in used_no], [it[0] for it in its if it[0] not in used_p]

    sure, maybe, groups = {}, [], []
    for k, its in exact.items():
        nos, paths = by_key[k], [it[0] for it in its]
        one_set = len({base(p) for p in paths}) == 1 or (len({it[2] for it in its}) == 1 and its[0][1] and _image_model(its[0][1][0]) == k)
        if len(nos) == 1 and (len(paths) == 1 or one_set):
            no = nos[0]
            pg, ig = gen_info(gens.get(no)), img_gen(its[0])
            if pg and ig and gen_score(pg, ig) < 0:  # 차종은 하나뿐이지만 세대·연식이 표와 다르면 확인 필요로
                maybe.append((f"차종은 같지만 세대·연식이 표(‘{gens[no]}’)와 달라요", no, paths))
            else:
                sure[no] = sorted(paths, key=lambda s: natural_key(Path(s).name))
            continue
        got, got_maybe, rest_no, rest_p = by_gen(k, nos, its)
        sure.update(got)
        maybe += got_maybe
        if rest_p:
            groups.append((k, rest_no or list(nos), rest_p))
    for k, its in part.items():
        nos, paths = by_key[k], [it[0] for it in its]
        if len(nos) == 1:
            maybe.append((f"이름 일부가 같음(‘{k}’)", nos[0], paths))
            continue
        _got, got_maybe, rest_no, rest_p = by_gen(k, nos, its, why_part=f"이름 일부가 같음(‘{k}’)")
        maybe += got_maybe
        if rest_p:
            groups.append((k, rest_no or list(nos), rest_p))
    return sure, maybe, groups, left


def match_images(root, products, progress=None, thumb_map=None, files=None, stop_words=(), gens=None):
    """PC 폴더(하위 폴더 포함)의 이미지를 상품에 연결한다. 돌려주는 값: (확실 {상품번호: [경로]}, 확인 필요 [(사유, 상품번호, [경로])], 안 맞음 [경로], 이미지 수, 파일 없는 상품번호 목록).
    ① 매칭표(thumb_map)가 있으면 파일 이름이 표의 썸네일 파일명과 같을 때 그 표의 상품에 연결(확실). 같은 파일을 여러 상품이 쓰면 모두에 연결.
    ② 그 밖에는 파일 이름 → 폴더 이름 순으로 찾는다. 상품번호/[No.코드]가 맞으면 ‘확실’, 이름이 비슷하거나 번호·코드가 겹치면 ‘확인 필요’.
    - 'No.1505'처럼 쓴 글자는 상품 코드, 그냥 숫자(3자리 이상)는 상품번호로 본다. 같은 코드의 상품이 여럿이면(이 몰은 코드를 여러 차종이 함께 씀) 항상 ‘확인 필요’ 후보로만 올린다.
    - 폴더 안 이미지는 파일 이름 순서(1, 2, 10 순)로 들어가고 첫 번째가 썸네일."""
    by_no = {str(p["no"]): p for p in products}
    by_code = {}
    for p in products:
        m = CODE_RE.search(p.get("name", ""))
        if m:
            by_code.setdefault(m.group(1), []).append(str(p["no"]))
    names = [(str(p["no"]), _norm_name(p.get("name", ""))) for p in products]
    names = [(no, n) for no, n in names if len(n) >= 3]
    nm = dict(names)

    def code_hit(code, text, why):
        """같은 코드의 상품이 하나면 확실, 여럿이면 글자와 가장 비슷한 상품 몇 개를 확인 필요로."""
        nos = by_code[code]
        if len(nos) == 1:
            return nos, why, True
        n = _norm_name(re.sub(r"\d+|No\.?", "", text))
        if len(n) >= 2:
            rank = sorted(((difflib.SequenceMatcher(None, n, nm.get(no, "")).ratio(), no) for no in nos), reverse=True)
            top = [no for r, no in rank[:3] if r >= rank[0][0] - 0.05]
            return top, f"{why}는 {len(nos)}개 상품이 함께 써요 · 이름이 가장 비슷한 후보", False
        return nos[:3], f"{why}는 {len(nos)}개 상품이 함께 써요 · 앞의 3개만 후보로", False

    def by_text(text):
        """글자 안의 번호·코드로 찾기: (상품번호 목록, 사유, 확실한지) 또는 None"""
        m = FILE_CODE_RE.search(text)
        if m and m.group(1) in by_code:
            return code_hit(m.group(1), text, f"코드 No.{m.group(1)}")
        m = re.match(r"[\s\[\(#_\-]*(\d{3,})(?!\d)", text)  # 이름 맨 앞의 숫자만 ‘번호’로 본다(‘푸조 208’처럼 이름 속 숫자와 헷갈리지 않게)
        if m and re.match(r"[\s_]*\d+(?:[.\-]\d+)?\s*세대", text[m.end():]):  # ‘2008_2세대_19-현재’: 앞의 숫자는 차종 이름(푸조 2008)이지 상품번호가 아니다
            m = None
        if m:
            t = m.group(1)
            if t in by_no:
                if t in by_code:
                    return [t], f"상품번호 {t}와 코드 No.{t}가 모두 있어요", False
                return [t], f"상품번호 {t}", True
            if t in by_code:
                nos, why, _ok = code_hit(t, text, f"코드 {t}로 추정")
                return nos, why, False
        for t in sorted({t for t in re.findall(r"\d{3,}", text)}, key=lambda t: (-len(t), text.index(t))):
            if t in by_no:
                return [t], f"이름 중간의 숫자 {t}를 상품번호로 추정", False
        return None

    def by_similar(text):
        n = _norm_name(text)
        if len(n) < 3:
            return None
        best = []
        for no, pn in names:
            sm = difflib.SequenceMatcher(None, n, pn)
            if sm.real_quick_ratio() < 0.6 or sm.quick_ratio() < 0.6:
                continue
            best.append((sm.ratio(), no))
        best.sort(reverse=True)
        if not best or best[0][0] < 0.7:
            return None
        tied = [no for r, no in best if r >= best[0][0] - 0.05]  # 이름이 거의 같은 상품이 여럿이면 모두 후보로 올리고 사용자가 고르게 한다
        if len(tied) > 5:
            return None
        return tied, f"이름이 비슷함 {int(best[0][0] * 100)}%" + (f" · 같은 이름 후보 {len(tied)}개" if len(tied) > 1 else ""), False

    if files is not None:  # 고른 파일들: 폴더 이름은 가까운 두 단계만 참고(브랜드·차종 폴더)
        files = sorted({Path(f) for f in files if Path(f).suffix.lower() in IMG_EXTS}, key=lambda f: natural_key(f.name))
        folders_of = {f: [p.name for p in list(f.parents)[:2] if p.name] for f in files}
    else:
        root = Path(root)
        files = sorted((f for f in root.rglob("*") if f.is_file() and f.suffix.lower() in IMG_EXTS), key=lambda f: natural_key(str(f.relative_to(root))))
        folders_of = {f: list(reversed(f.relative_to(root).parent.parts)) for f in files}  # 가까운 폴더부터
    sure, maybe, nomatch = {}, {}, []
    tmap = thumb_map or {}
    table_nos = {n for nos in tmap.values() for n in nos}

    def put(f, res):
        nos, why, ok = res
        for no in nos:
            if ok:
                sure.setdefault(no, []).append(str(f))
            else:
                maybe.setdefault((why, no), []).append(str(f))

    # ① 매칭표 · 상품번호/[No.코드](확실한 것만 먼저 확정, 애매한 번호 추정은 제목 매칭보다 뒤로)
    rest, guess = [], {}
    for i, f in enumerate(files):
        folders = folders_of[f]
        res = ([n for n in tmap.get(thumb_key(f.stem), []) if n in by_no], "매칭표의 썸네일 파일명과 같음", True) if thumb_key(f.stem) in tmap else None
        res = res if res and res[0] else None
        res = res or by_text(f.stem)
        for fo in folders:
            res = res or by_text(fo)
        if res and res[2] and res[1] != "매칭표의 썸네일 파일명과 같음" and set(res[0]) <= table_nos:
            # ‘360 모데나’, ‘718 박스터’처럼 차종 이름의 숫자가 상품번호와 겹친 경우: 그 상품은 매칭표에 이미지가 정해져 있으니 확실로 보지 않는다
            res = (res[0], res[1] + " · 매칭표에는 다른 이미지가 적혀 있어요", False)
        if res and res[2]:
            put(f, res)
        else:
            if res:
                guess[f] = res
            rest.append(f)
        if progress and i % 50 == 0:
            progress(i, len(files))
    # ② 상품 제목의 차종 ↔ 이미지 이름
    t_sure, t_maybe, groups, t_left = match_by_title([(str(f), folders_of[f], str(f.parent)) for f in rest], products, stop_words, gens)
    for no, fs in t_sure.items():
        if no in sure:  # 번호로 이미 연결된 상품이면 겹치지 않게 확인 필요로
            maybe.setdefault(("번호와 상품명으로 각각 찾은 이미지가 달라요", no), []).extend(fs)
        else:
            sure[no] = list(fs)
    for why, no, fs in t_maybe:
        maybe.setdefault((why, no), []).extend(fs)
    # ③ 그래도 못 찾은 파일: 애매한 번호 추정 → 이름 비슷함
    for path, _folders, _parent in t_left:
        f = Path(path)
        res = guess.get(f) or by_similar(f.stem)
        for fo in folders_of[f]:
            res = res or by_similar(fo)
        if res:
            put(f, res)
        else:
            nomatch.append(str(f))
    for no, fs in sure.items():  # 같은 이름의 파일이 여러 폴더에 있으면(예: GM대우·쉐보레의 ‘알페온’) 한 장만 쓴다
        seen, keep = set(), []
        for f in fs:
            if thumb_key(Path(f).name) not in seen:
                seen.add(thumb_key(Path(f).name))
                keep.append(f)
        sure[no] = keep
    missing = sorted({n for ns in tmap.values() for n in ns if n in by_no and n not in sure}, key=int)  # 매칭표에는 있는데 폴더에서 파일을 못 찾은 상품
    return sure, [(w, no, fs) for (w, no), fs in maybe.items()], nomatch, len(files), missing, groups


def format_matches(root, products, sure, maybe, nomatch, n_files, missing=(), groups=()):
    """match_images 결과를 입력칸에 넣을 글로 만든다(확인 필요·안 맞음은 # 줄이라 적용되지 않는다. 확인 후 맨 앞의 # 를 지우면 적용)."""
    order = {str(p["no"]): i for i, p in enumerate(products)}
    name = {str(p["no"]): p.get("name", "") for p in products}
    n_grp = sum(len(fs) for _k, _n, fs in groups)
    lines = [f"# {root} · 이미지 {n_files:,}개 → 상품 {len(sure):,}개에 연결 · 확인 필요 {len(maybe):,}건" + (f" · 같은 이름 상품 고르기 {n_grp:,}개" if groups else "")
             + f" · 연결 못 함 {len(nomatch):,}개" + (f" · 매칭표에 있지만 파일 없음 {len(missing):,}개" if missing else ""),
             "# ‘#’으로 시작하는 줄은 적용되지 않아요. 확인한 뒤 맨 앞의 ‘# ’를 지우면 적용 대상이 돼요. 줄을 고치거나 지워도 돼요."]
    for no in sorted(sure, key=lambda n: order.get(n, 0)):
        lines.append(f"{no}\t" + "\t".join(sure[no]))
    if groups:
        lines.append("# ---- 같은 이름의 상품이 여러 개(상품명만으로는 세대·연식을 구분할 수 없어요) ----")
        lines.append("# 각 이미지 줄의 ‘?’를 맞는 상품번호로 바꾸고 맨 앞의 ‘# ’를 지우세요. 쓰지 않을 줄은 그대로 두면 돼요.")
        for k, nos, fs in sorted(groups, key=lambda g: min(order.get(n, 0) for n in g[1])):
            nos = sorted(nos, key=lambda n: order.get(n, 0))
            lines.append(f"# [{clip(name.get(nos[0], k), 40)} 등 상품 {len(nos)}개 · 이미지 {len(fs)}개]")
            lines.append("#   후보: " + " · ".join(f"{n}{(' ' + m.group(0)) if (m := CODE_RE.search(name.get(n, ''))) else ''}" for n in nos))
            for f in sorted(fs, key=lambda s: natural_key(Path(s).name)):
                lines.append(f"# {nos[0] if len(nos) == 1 else '?'}\t{f}")
    if maybe:
        lines.append("# ---- 확인 필요 ----")
        for why, no, fs in sorted(maybe, key=lambda x: order.get(x[1], 0)):
            lines.append(f"# [{why}] {clip(name.get(no, ''), 30)}")
            lines.append(f"# {no}\t" + "\t".join(fs))
    if nomatch:
        lines.append("# ---- 연결하지 못한 파일 ----")
        lines += [f"# {x}" for x in nomatch[:50]] + ([f"# … 외 {len(nomatch) - 50:,}개"] if len(nomatch) > 50 else [])
    return "\n".join(lines) + "\n"


def check_image_url(url):
    """주소가 실제로 열리는 이미지인지 확인한다(아임웹이 못 받는 주소를 보내면 이미지가 사라질 수 있어 미리 확인)."""
    import urllib.request
    try:
        req = urllib.request.Request(url, headers={"Range": "bytes=0-0", "User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as r:
            kind = (r.headers.get("Content-Type") or "").lower()
            return r.status in (200, 206) and (not kind or kind.startswith("image/"))
    except Exception:
        return False


def load_jobs():
    try:
        return json.loads(JOBS_FILE.read_text(encoding="utf-8")).get("jobs", [])
    except (OSError, ValueError):
        return []


def save_job(job):
    """작업 1건을 작업 내역 맨 앞에 저장(같은 id면 갱신). 실패해도 적용 자체에는 영향을 주지 않는다."""
    try:
        jobs = [j for j in load_jobs() if j.get("id") != job["id"]]
        jobs.insert(0, job)
        BACKUP_DIR.mkdir(exist_ok=True)
        tmp = JOBS_FILE.with_suffix(".tmp")
        tmp.write_text(json.dumps({"jobs": jobs[:MAX_JOBS]}, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, JOBS_FILE)
    except OSError:
        pass


def job_counts(job):
    """작업의 상품 수: (완료, 건너뜀, 실패, 미적용)."""
    gs = job.get("groups", [])
    return tuple(sum(len(g.get(k, [])) for g in gs) for k in ("applied", "skipped", "failed", "pending"))


def job_time(job):
    try:
        t = datetime.fromisoformat(job["created"])
    except (KeyError, ValueError):
        return ""
    return f"{t:%m/%d %H:%M}" if t.date() != datetime.now().date() else f"오늘 {t:%H:%M}"


def job_title(job):
    shops = " · ".join(g.get("shop_name", g.get("shop", "")) for g in job.get("groups", []))
    return f"[{shops}] {job.get('title', '')}" if shops else job.get("title", "")


def job_result_text(job):
    ok, skip, fail, pend = job_counts(job)
    parts = [f"완료 {ok}개"]
    if skip:
        parts.append(f"건너뜀 {skip}개")
    if fail:
        parts.append(f"실패 {fail}개")
    if pend:
        parts.append(f"미적용 {pend}개")
    if job.get("undone"):
        parts.append("되돌림")
    return " · ".join(parts)


def job_color(job):
    ok, skip, fail, pend = job_counts(job)
    if fail or (not ok and (skip or pend)):
        return C["err"]
    if skip or pend:
        return C["warn"]
    return C["ok"] if not job.get("undone") else C["text2"]


def pretty_html(text):
    """보기 좋게 줄바꿈만 넣는다(화면 결과는 동일)."""
    return re.sub(r"(?<!\n)(<(?:p|div|table|tr|h[1-6]|ul|ol|li|br|!--)\b)", r"\n\1", text).lstrip("\n")


def build_preview_html(plan, by_no, limit=MAX_PREVIEW, url_of=None):
    """바꾸기 전/후를 실제 화면처럼 나란히 보여 주는 HTML 파일(브라우저용)."""
    cards = []
    for no, old, new in plan[:limit]:
        def box(v):
            return f'<iframe class="d" srcdoc="{html.escape(FIT_CSS + str(v or ""), quote=True)}" onload="fit(this)"></iframe>'
        url = url_of(no) if url_of else ""
        link = f'<a href="{url}" target="_blank">현재 쇼핑몰 페이지 ↗</a>' if url else ""
        cards.append(
            f'<section><h3>상품 {no} · {html.escape(str(by_no[no]["name"]))} '
            f'{link}</h3>'
            f'<div class="cols"><div><h4>변경 전</h4>{box(old)}</div><div class="new"><h4>변경 후</h4>{box(new)}</div></div></section>')
    more = f'<p>… 외 {len(plan) - limit}개 (처음 {limit}개만 표시)</p>' if len(plan) > limit else ""
    doc = f"""<!doctype html><html lang="ko"><head><meta charset="utf-8"><title>미리보기</title><style>
body{{font-family:'Malgun Gothic',sans-serif;background:#f3f4f6;margin:0;padding:20px;color:#1d2939}}
.top{{background:#fff;border-radius:8px;padding:14px 18px;margin-bottom:16px;border-left:5px solid #1b4fa8}}
section{{background:#fff;border-radius:8px;padding:14px 18px;margin-bottom:18px}}
h3{{margin:0 0 10px;font-size:16px}} h3 a{{font-size:12px;margin-left:10px;font-weight:normal}}
h4{{margin:4px 0;color:#475467}} .new h4{{color:#1b4fa8}} .cols{{display:grid;grid-template-columns:1fr 1fr;gap:16px}}
iframe.d{{width:100%;height:600px;border:1px solid #d0d5dd;border-radius:6px;background:#fff}}
.new iframe.d{{border-color:#1b4fa8;border-width:2px}}
</style></head><body><div class="top"><b>적용 전 미리보기</b> · 변경 예정 {len(plan)}개 · 아직 아임웹에는 아무것도 바뀌지 않았습니다.</div>
{''.join(cards)}{more}
<script>function fit(f){{try{{f.style.height=(f.contentWindow.document.documentElement.scrollHeight+20)+'px'}}catch(e){{}}}}</script>
</body></html>"""
    PREVIEW_FILE.parent.mkdir(exist_ok=True)
    PREVIEW_FILE.write_text(doc, encoding="utf-8")
    return PREVIEW_FILE


# ======================= 공용 위젯 =======================
class Tip:
    """마우스를 0.5초 올리면 뜨는 한 줄 툴팁."""

    def __init__(self, widget, text):
        self.w, self.text, self.job, self.top = widget, text, None, None
        widget.bind("<Enter>", self._enter, add="+")
        widget.bind("<Leave>", self._leave, add="+")
        widget.bind("<ButtonPress>", self._leave, add="+")

    def _enter(self, _e):
        self.job = self.w.after(500, self._show)

    def _show(self):
        x, y = self.w.winfo_rootx() + 8, self.w.winfo_rooty() + self.w.winfo_height() + 4
        self.top = tk.Toplevel(self.w)
        self.top.wm_overrideredirect(True)
        self.top.wm_geometry(f"+{x}+{y}")
        tk.Label(self.top, text=self.text, bg=C["text"], fg="#FFFFFF", font=F_SMALL, padx=8, pady=4).pack()

    def _leave(self, _e=None):
        if self.job:
            self.w.after_cancel(self.job)
            self.job = None
        if self.top:
            self.top.destroy()
            self.top = None


class Dialog(tk.Toplevel):
    """‘예/아니요’ 대신 행동이 드러나는 버튼 문구를 쓰는 확인 창."""

    def __init__(self, parent, title, body, ok, cancel, primary_is_ok=True):
        super().__init__(parent)
        self.result = False
        self.title(title)
        self.configure(bg=C["surface"])
        self.transient(parent)
        self.resizable(False, False)
        box = tk.Frame(self, bg=C["surface"], padx=24, pady=24)
        box.pack()
        tk.Label(box, text=title, font=F_H1, bg=C["surface"], fg=C["text"], anchor="w", justify="left", wraplength=440).pack(anchor="w")
        tk.Label(box, text=body, font=F_BODY, bg=C["surface"], fg=C["text2"], anchor="w", justify="left", wraplength=440).pack(anchor="w", pady=(8, 24))
        row = tk.Frame(box, bg=C["surface"])
        row.pack(anchor="e")
        if primary_is_ok:
            left = ttk.Button(row, text=cancel, style="Secondary.TButton", command=lambda: self._close(False))
            right = ttk.Button(row, text=ok, style="Primary.TButton", command=lambda: self._close(True))
        else:
            left = ttk.Button(row, text=ok, style="Secondary.TButton", command=lambda: self._close(True))
            right = ttk.Button(row, text=cancel, style="Primary.TButton", command=lambda: self._close(False))
        left.pack(side="left", padx=(0, 8))
        right.pack(side="left")
        right.focus_set()
        self.bind("<Escape>", lambda e: self._close(False))
        self.bind("<Return>", lambda e: right.invoke())
        self.protocol("WM_DELETE_WINDOW", lambda: self._close(False))
        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()
        parent.wait_window(self)

    def _close(self, value):
        self.result = value
        self.destroy()


class CategoryPicker(tk.Toplevel):
    """카테고리 단위로 상품을 체크하는 창. 상위를 체크하면 그 안의 하위 상품까지 모두, 하위를 체크하면 그 하위 상품만.
    상태는 ‘체크된 상품 집합’ 하나로 관리하고 카테고리 체크 모양(전체/일부/없음)은 거기서 계산한다
    → 같은 상품이 여러 카테고리에 있어도 어긋나지 않고, 카테고리 밖 상품의 체크는 건드리지 않는다.
    result: 확인을 누르면 새 체크 집합, 취소하면 None."""

    NONE_KEY = "__none__"  # 카테고리가 없는 상품 묶음

    def __init__(self, parent, tree, products, checked):
        super().__init__(parent)
        self.result = None
        self.title("카테고리로 선택")
        self.configure(bg=C["surface"])
        self.transient(parent)
        self.minsize(380, 420)
        self.sel = set(checked)
        self.start = set(checked)
        # 카테고리 코드 → 상품번호 집합
        by_code, none = {}, set()
        for p in products:
            cs = p.get("categories") or []
            if not cs:
                none.add(str(p["no"]))
            for c in cs:
                by_code.setdefault(str(c), set()).add(str(p["no"]))
        self.members = {}  # 트리 iid → 상품번호 집합
        self.img = {"on": make_checkbox(True, 20), "off": make_checkbox(False, 20), "mixed": make_checkbox(False, 20, mixed=True)}

        box = tk.Frame(self, bg=C["surface"], padx=20, pady=20)
        box.pack(fill="both", expand=True)
        tk.Label(box, text="카테고리로 선택", font=F_H1, bg=C["surface"], fg=C["text"], anchor="w").pack(anchor="w")
        tk.Label(box, text="체크한 카테고리의 상품이 모두 선택돼요. 상위를 체크하면 하위 카테고리 상품까지 함께 선택돼요.\n▸를 누르면 하위 카테고리가 펼쳐져요.",
                 font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="w", justify="left", wraplength=420).pack(anchor="w", pady=(6, 10))
        top_row = tk.Frame(box, bg=C["surface"])
        top_row.pack(fill="x", pady=(0, 6))
        for txt, cmd in (("모두 펼치기", lambda: self._expand(True)), ("모두 접기", lambda: self._expand(False))):
            ttk.Button(top_row, text=txt, style="Link.TButton", command=cmd).pack(side="left", padx=(0, 8))
        ttk.Button(top_row, text="모두 해제", style="Link.TButton", command=self._clear_all).pack(side="right")
        wrap = tk.Frame(box, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        wrap.pack(fill="both", expand=True)
        self.tv = ttk.Treeview(wrap, columns=("cnt",), show="tree", selectmode="none", height=14)
        self.tv.column("#0", width=300, stretch=True)
        self.tv.column("cnt", width=110, anchor="e", stretch=False)
        self.tv.tag_configure("empty", foreground=C["text2"])
        self.tv.tag_configure("kb", background=C["kb"])
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=vs.set)
        self.tv.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")

        for t in tree:
            kids = t.get("list") or []
            tid = "t:" + str(t["code"])
            mem = set(by_code.get(str(t["code"]), set()))
            for k in kids:
                mem |= by_code.get(str(k["code"]), set())
            self.members[tid] = mem
            self.tv.insert("", "end", iid=tid, text="  " + t["name"])
            for k in kids:
                kid = "s:" + str(t["code"]) + ":" + str(k["code"])
                self.members[kid] = set(by_code.get(str(k["code"]), set()))
                self.tv.insert(tid, "end", iid=kid, text="  " + k["name"])
        if none:
            self.members[self.NONE_KEY] = none
            self.tv.insert("", "end", iid=self.NONE_KEY, text="  (카테고리 없음)")

        foot = tk.Frame(box, bg=C["surface"])
        foot.pack(fill="x", pady=(14, 0))
        self.info = tk.Label(foot, text="", font=F_BOLD, bg=C["surface"], fg=C["text"], anchor="w")
        self.info.pack(side="left")
        self.ok_btn = ttk.Button(foot, text="", style="Primary.TButton", command=self._ok)
        self.ok_btn.pack(side="right")
        ttk.Button(foot, text="취소", style="Secondary.TButton", command=self._cancel).pack(side="right", padx=(0, 8))

        self._kb = None
        self.tv.bind("<Button-1>", self._click)
        self.tv.bind("<Up>", lambda e: self._move(-1))
        self.tv.bind("<Down>", lambda e: self._move(1))
        self.tv.bind("<Right>", lambda e: self._open_kb(True))
        self.tv.bind("<Left>", lambda e: self._open_kb(False))
        self.tv.bind("<space>", lambda e: (self._toggle(self._kb) if self._kb else None, "break")[1])
        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self._cancel())
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self._paint()

        self.update_idletasks()
        w, h = max(self.winfo_reqwidth(), 460), min(max(self.winfo_reqheight(), 560), parent.winfo_height() - 40)
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
        self.geometry(f"{w}x{h}+{max(x, 0)}+{max(y, 0)}")
        self.tv.focus_set()
        self.grab_set()
        parent.wait_window(self)

    def _all_iids(self):
        out = []
        for t in self.tv.get_children():
            out.append(t)
            out.extend(self.tv.get_children(t))
        return out

    def _state(self, iid):
        mem = self.members.get(iid) or set()
        n = len(mem & self.sel)
        return "empty" if not mem else ("on" if n == len(mem) else ("mixed" if n else "off"))

    def _paint(self):
        for iid in self._all_iids():
            mem = self.members.get(iid) or set()
            st = self._state(iid)
            n = len(mem & self.sel)
            cnt = f"{n:,} / {len(mem):,}개" if n and n != len(mem) else f"{len(mem):,}개"
            tags = ("kb",) if iid == self._kb else (("empty",) if st == "empty" else ())
            self.tv.item(iid, image=self.img["off" if st == "empty" else st], values=(cnt,), tags=tags)
        added, removed = len(self.sel - self.start), len(self.start - self.sel)
        change = []
        if added:
            change.append(f"+{added:,}")
        if removed:
            change.append(f"−{removed:,}")
        self.info.config(text=f"{len(self.sel):,}개 선택됨" + (f"  ({' · '.join(change)})" if change else ""))
        self.ok_btn.config(text=f"{len(self.sel):,}개 선택하기" if self.sel else "선택 해제하기")

    def _toggle(self, iid):
        mem = self.members.get(iid) or set()
        if not mem:
            return
        if self._state(iid) == "on":
            self.sel -= mem
        else:
            self.sel |= mem
        self._paint()

    def _click(self, e):
        self.tv.focus_set()
        iid = self.tv.identify_row(e.y)
        if not iid:
            return None
        if self.tv.identify_element(e.x, e.y).endswith("indicator"):
            return None  # ▸ 펼치기/접기는 기본 동작 그대로
        self._kb = iid
        self._toggle(iid)
        return "break"

    def _visible(self):
        out = []
        for t in self.tv.get_children():
            out.append(t)
            if self.tv.item(t, "open"):
                out.extend(self.tv.get_children(t))
        return out

    def _move(self, d):
        order = self._visible()
        if order:
            i = 0 if self._kb not in order else max(0, min(order.index(self._kb) + d, len(order) - 1))
            self._kb = order[i]
            self.tv.see(self._kb)
            self._paint()
        return "break"

    def _open_kb(self, state):
        if self._kb and self.tv.get_children(self._kb):
            self.tv.item(self._kb, open=state)
        elif self._kb and not state and self.tv.parent(self._kb):  # 하위에서 ←: 상위로
            self._kb = self.tv.parent(self._kb)
            self.tv.item(self._kb, open=False)
            self._paint()
        return "break"

    def _expand(self, state):
        for t in self.tv.get_children():
            self.tv.item(t, open=state)

    def _clear_all(self):
        cats = set().union(*self.members.values()) if self.members else set()
        self.sel -= cats
        self._paint()

    def _ok(self):
        self.result = set(self.sel)
        self.destroy()

    def _cancel(self):
        self.result = None
        self.destroy()


def make_checkbox(checked, size=24, mixed=False):
    """24px 체크박스 이미지(Treeview 글자는 크기를 키울 수 없어 직접 그린다). mixed=True는 ‘일부만 선택됨’(가운데 가로줄)."""
    img = tk.PhotoImage(width=size, height=size)
    on = checked or mixed
    edge_c = C["primary"] if on else C["border"]
    fill_c = C["primary"] if on else C["surface"]
    lo, hi, bw = 2, size - 3, 2
    for y in range(lo, hi + 1):
        for x in range(lo, hi + 1):
            if (x in (lo, hi)) and (y in (lo, hi)):
                continue  # 모서리를 한 칸 깎아 살짝 둥글게
            img.put(edge_c if (x < lo + bw or y < lo + bw or x > hi - bw or y > hi - bw) else fill_c, (x, y))
    if mixed and not checked:
        k, mid = size / 24, size // 2 - 1
        for x in range(round(7 * k), round(17 * k) + 1):
            for dy in (0, 1):
                img.put("#FFFFFF", (x, mid + dy))
    elif checked:
        k = size / 24
        pts = [(round(6 * k), round(12 * k)), (round(10 * k), round(16 * k)), (round(17 * k), round(7 * k))]
        for (x0, y0), (x1, y1) in zip(pts, pts[1:]):
            for i in range(21):
                x, y = round(x0 + (x1 - x0) * i / 20), round(y0 + (y1 - y0) * i / 20)
                for dx in (0, 1):
                    for dy in (0, 1):
                        img.put("#FFFFFF", (x + dx, y + dy))
    return img


def make_radio(checked, size=24):
    """24px 원형 라디오 아이콘 — 여러 개 중 하나만 고르는 곳은 사각 체크박스와 모양을 다르게 한다."""
    img = tk.PhotoImage(width=size, height=size)
    c = (size - 1) / 2
    edge_c = C["primary"] if checked else C["border"]
    for y in range(size):
        for x in range(size):
            d = ((x - c) ** 2 + (y - c) ** 2) ** 0.5
            if d <= 10.5:
                img.put(edge_c if d > 8.5 else C["surface"], (x, y))
            if checked and d <= 5.2:
                img.put(C["primary"], (x, y))
    return img


def make_magnifier(color, size=20):
    """돋보기 아이콘(이모지는 첫 표시에 글꼴 탐색으로 느려져서 직접 그린다)."""
    img = tk.PhotoImage(width=size, height=size)
    cx = cy = 8.0
    for y in range(size):
        for x in range(size):
            if 4.6 <= ((x - cx) ** 2 + (y - cy) ** 2) ** 0.5 <= 6.9:
                img.put(color, (x, y))
    for i in range(61):
        t = i / 60
        x, y = round(12.5 + t * 5.5), round(12.5 + t * 5.5)
        for dx in (0, 1):
            for dy in (0, 1):
                img.put(color, (x + dx, y + dy))
    return img


def make_funnel(color, size=20):
    """필터(깔때기) 아이콘."""
    img = tk.PhotoImage(width=size, height=size)
    for y in range(3, 17):
        if y <= 9:
            half = 8 - (y - 3) / 6 * 4.5
            x0, x1 = round(10 - half), round(10 + half)
        else:
            x0, x1 = 8, 11
        for x in range(x0, x1 + 1):
            img.put(color, (x, y))
    return img


def clip(text, n=24):
    text = text.replace("\n", " ")
    return text if len(text) <= n else text[:n] + "…"


HL_COLORS = {"h_cmt": C["hl_cmt"], "h_tag": C["hl_tag"], "h_attr": C["hl_attr"], "h_str": C["hl_str"]}
HL_TAG_RE = re.compile(r"""<!--.*?-->|<\/?[A-Za-z][^>"']*(?:(?:"[^"]*"|'[^']*')[^>"']*)*>""", re.S)
HL_ATTR_RE = re.compile(r"""([\w:.-]+)(\s*=\s*)("[^"]*"|'[^']*'|[^\s"'>]+)?""")
HL_MAX = 600_000


def html_spans(text):
    """HTML 코드의 주석·태그·속성·값 위치를 찾는다. 반환: {태그이름: ["줄.칸", "줄.칸", ...(시작,끝 번갈아)]} — 뒤 스레드에서도 쓸 수 있다."""
    out = {k: [] for k in HL_COLORS}
    if not text or len(text) > HL_MAX:
        return out
    starts = [0]
    for m in re.finditer("\n", text):
        starts.append(m.end())

    def pos(i):
        ln = bisect.bisect_right(starts, i) - 1
        return f"{ln + 1}.{i - starts[ln]}"

    def add(tag, a, b):
        if b > a:
            out[tag] += [pos(a), pos(b)]

    for m in HL_TAG_RE.finditer(text):
        a, b = m.span()
        if text.startswith("<!--", a):
            add("h_cmt", a, b)
            continue
        inner = text[a:b]
        nm = re.match(r"<\/?[A-Za-z][\w:-]*", inner)
        add("h_tag", a, a + nm.end())
        add("h_tag", b - (2 if inner.endswith("/>") else 1), b)
        for am in HL_ATTR_RE.finditer(inner, nm.end()):
            add("h_attr", a + am.start(1), a + am.end(1))
            if am.group(3):
                add("h_str", a + am.start(3), a + am.end(3))
    return out


def setup_hl_tags(t):
    for tag, col in HL_COLORS.items():
        t.tag_configure(tag, foreground=col)
    t.tag_lower("h_cmt")


def apply_hl(t, spans, clear=True):
    if clear:
        for tag in HL_COLORS:
            t.tag_remove(tag, "1.0", "end")
    for tag, pts in spans.items():
        for i in range(0, len(pts), 4000):
            t.tag_add(tag, *pts[i:i + 4000])


def highlight_widget(t):
    try:
        apply_hl(t, html_spans(t.get("1.0", "end-1c")))
    except tk.TclError:
        pass


class DiffView(tk.Frame):
    """변경 전 / 변경 후 HTML 코드를 나란히 놓고 삭제(−)·추가(+)된 줄을 표시한다.
    줄 앞의 −/+ 기호와 색을 함께 써서 색을 구별하지 못해도 알 수 있고, 바뀐 줄 안에서는 바뀐 글자를 더 진하게 칠한다.
    바뀌지 않은 부분이 길게 이어지면 접어서 변경된 곳을 바로 찾게 한다. 화면(렌더링)은 달라지지 않고 줄바꿈만 넣어 비교한다."""
    CONTEXT = 3

    def __init__(self, parent, empty_text="바뀐 내용이 없어요."):
        super().__init__(parent, bg=C["surface"])
        self.empty_text, self._sync = empty_text, False
        self._token, self._shown, self._polling = 0, 0, False
        self._cache, self._done = {}, queue.Queue()
        self.columnconfigure((0, 1), weight=1, uniform="diff")
        self.rowconfigure(2, weight=1)
        self.summary = tk.Label(self, text="", font=F_BODY, bg=C["surface"], fg=C["text"], anchor="w", justify="left")
        self.summary.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 8))
        self.txt = []
        for col, (title, bg, fg) in enumerate((("변경 전", C["hover"], C["text"]), ("변경 후", C["open"], C["link"]))):
            pad = (0, 4) if col == 0 else (4, 0)
            tk.Label(self, text=title, font=F_CAP, bg=bg, fg=fg, pady=6).grid(row=1, column=col, sticky="ew", padx=pad)
            t = tk.Text(self, wrap="none", font=F_CODE, bd=0, padx=8, pady=8, width=10, height=8, bg=C["surface"], fg=C["text"],
                        highlightthickness=1, highlightbackground=C["line"], highlightcolor=C["focus"], cursor="arrow",
                        selectbackground=C["open"], selectforeground=C["text"], state="disabled")
            t.grid(row=2, column=col, sticky="nsew", padx=pad)
            xs = ttk.Scrollbar(self, orient="horizontal", command=t.xview)
            xs.grid(row=3, column=col, sticky="ew", padx=pad)
            t.configure(xscrollcommand=xs.set, yscrollcommand=self._on_yscroll)
            t.bind("<MouseWheel>", self._wheel)
            t.bind("<Button-1>", lambda e, t=t: t.focus_set())
            t.tag_configure("del", background=C["del_bg"])
            t.tag_configure("add", background=C["add_bg"])
            t.tag_configure("del_ch", background=C["del_hl"])
            t.tag_configure("add_ch", background=C["add_hl"])
            t.tag_configure("pad", background=C["bg"], foreground=C["disabled"])
            t.tag_configure("fold", background=C["bg"], foreground=C["text2"])
            setup_hl_tags(t)
            self.txt.append(t)
        self.vs = ttk.Scrollbar(self, orient="vertical", command=self._yview)
        self.vs.grid(row=2, column=2, sticky="ns")

    def _yview(self, *a):
        for t in self.txt:
            t.yview(*a)

    def _on_yscroll(self, first, last):
        self.vs.set(first, last)
        if self._sync:
            return
        self._sync = True
        for t in self.txt:
            t.yview_moveto(first)
        self._sync = False

    def _wheel(self, e):
        self.txt[0].yview_scroll(-int(e.delta / 120) * 3, "units")
        return "break"

    @staticmethod
    def _rows(a, b):
        sm = difflib.SequenceMatcher(None, a, b, autojunk=len(a) * len(b) > 4_000_000)
        rows = []  # (종류, 왼쪽 줄, 오른쪽 줄)
        for op, i1, i2, j1, j2 in sm.get_opcodes():
            if op == "equal":
                rows += [("eq", x, x) for x in a[i1:i2]]
                continue
            left, right = a[i1:i2], b[j1:j2]
            for k in range(max(len(left), len(right))):
                l = left[k] if k < len(left) else None
                r = right[k] if k < len(right) else None
                rows.append(("chg" if l is not None and r is not None else "del" if l is not None else "add", l, r))
        out, i = [], 0
        while i < len(rows):  # 같은 줄이 길게 이어지면 앞뒤 CONTEXT줄만 남기고 접는다
            if rows[i][0] != "eq":
                out.append(rows[i])
                i += 1
                continue
            j = i
            while j < len(rows) and rows[j][0] == "eq":
                j += 1
            run = rows[i:j]
            head = 0 if i == 0 else DiffView.CONTEXT
            tail = 0 if j == len(rows) else DiffView.CONTEXT
            if len(run) > head + tail + 1:
                out += run[:head] + [("fold", len(run) - head - tail, None)] + run[len(run) - tail:]
            else:
                out += run
            i = j
        return out

    def show(self, old, new):
        """무거운 비교(줄·글자 단위)는 뒤에서 계산하고, 화면은 계산이 끝나면 채워 화면이 멈추지 않게 한다. 같은 내용은 결과를 재사용한다."""
        old, new = old or "", new or ""
        self._token += 1
        key = (hash(old), hash(new), len(old), len(new))
        hit = self._cache.get(key)
        if hit is not None:
            self._paint(hit)
            return
        self.summary.config(text="변경 내용을 비교하는 중…")
        tok = self._token

        def work():
            try:
                res = self._compute(old, new)
            except Exception as e:
                res = ("비교 중 오류가 났어요: " + str(e), [[], []], [], [{}, {}])
            self._done.put((tok, key, res))

        threading.Thread(target=work, daemon=True).start()
        if not self._polling:
            self._polling = True
            self.after(15, self._poll)

    def _poll(self):
        try:
            while True:
                tok, key, res = self._done.get_nowait()
                self._cache[key] = res
                if len(self._cache) > 24:
                    self._cache.pop(next(iter(self._cache)))
                if tok == self._token:
                    self._paint(res)
        except queue.Empty:
            pass
        if self._shown == self._token:
            self._polling = False
            return
        self.after(15, self._poll)

    def _compute(self, old, new):
        a, b = pretty_html(old).split("\n"), pretty_html(new).split("\n")
        if old == new:
            summary = self.empty_text
            rows = [("eq", x, x) for x in a][:200]
        else:
            rows = self._rows(a, b)
            n_add = sum(1 for r in rows if r[0] == "add")
            n_del = sum(1 for r in rows if r[0] == "del")
            n_chg = sum(1 for r in rows if r[0] == "chg")
            summary = f"변경된 줄: 수정 {n_chg:,}줄 · 추가(+) {n_add:,}줄 · 삭제(−) {n_del:,}줄    바뀌지 않은 부분은 접어 두었어요."
        parts, marks = [[], []], []  # parts: 왼쪽/오른쪽 (글, 태그) 조각, marks: (칸, 태그, 시작, 끝)
        for ln, (kind, l, r) in enumerate(rows, 1):
            if kind == "fold":
                for p in parts:
                    p.append((f"  ⋯ 바뀌지 않은 {l:,}줄\n", "fold"))
                continue
            ml, mr = {"eq": ("  ", "  "), "chg": ("− ", "+ "), "del": ("− ", "  "), "add": ("  ", "+ ")}[kind]
            for p, mark, text, tag in ((parts[0], ml, l, "del"), (parts[1], mr, r, "add")):
                if text is None:
                    p.append(("\n", "pad"))
                else:
                    p.append((mark + text + "\n", tag if kind != "eq" else ""))
            if kind == "chg" and len(l) + len(r) <= 4000 and len(marks) < 4000:
                for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, l, r, autojunk=False).get_opcodes():
                    if op == "equal":
                        continue
                    if i2 > i1:
                        marks.append((0, "del_ch", f"{ln}.{2 + i1}", f"{ln}.{2 + i2}"))
                    if j2 > j1:
                        marks.append((1, "add_ch", f"{ln}.{2 + j1}", f"{ln}.{2 + j2}"))
        hl = [html_spans("".join(x for x, _ in p)) for p in parts]
        return summary, parts, marks, hl

    def _paint(self, res):
        summary, parts, marks, hl = res
        self._shown = self._token
        self.summary.config(text=summary)
        for t, p in zip(self.txt, parts):
            t.config(state="normal")
            t.delete("1.0", "end")
            for i in range(0, len(p), 400):  # 한 번에 너무 많이 넣지 않도록 나눠서 채운다
                args = []
                for text, tag in p[i:i + 400]:
                    args += [text, tag]  # 태그가 없는 줄도 빈 태그("")를 넣어 글/태그 짝이 어긋나지 않게 한다
                t.insert("end", *args)
        for col, tag, i1, i2 in marks:
            self.txt[col].tag_add(tag, i1, i2)
        for t, sp in zip(self.txt, hl):
            apply_hl(t, sp, clear=False)
        for t in self.txt:
            t.config(state="disabled")
            t.yview_moveto(0)


_ROUND_IMGS = {}  # 둥근 버튼 그림(야간 모드 전환 때 같은 그림을 다시 칠한다 — ttk 요소가 그림을 붙잡고 있다)


def _hex_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def _paint_round(img, fill, outer, size=24, r=8):
    """모서리 반지름 r의 둥근 사각형을 그린다. 가장자리는 바깥 색과 섞어 계단 현상을 줄인다."""
    f, o = _hex_rgb(fill), _hex_rgb(outer)
    rows = []
    for y in range(size):
        row = []
        for x in range(size):
            px, py = x + 0.5, y + 0.5
            cx, cy = min(max(px, r), size - r), min(max(py, r), size - r)
            a = max(0.0, min(1.0, r - ((px - cx) ** 2 + (py - cy) ** 2) ** 0.5 + 0.5))
            row.append("#%02x%02x%02x" % tuple(round(o[i] + (f[i] - o[i]) * a) for i in range(3)))
        rows.append("{" + " ".join(row) + "}")
    img.put(" ".join(rows))


def _round_button_style(st, root, name, colors):
    """name.TButton을 둥근 사각형(8px) 이미지 요소로 바꾼다. colors = (기본, 마우스 올림, 누름, 비활성)."""
    imgs = []
    for state, col in zip(("n", "h", "a", "d"), colors):
        key = f"{name}_{state}"
        if key not in _ROUND_IMGS:
            _ROUND_IMGS[key] = tk.PhotoImage(master=root, width=24, height=24)
        _paint_round(_ROUND_IMGS[key], col, C["surface"])
        imgs.append(_ROUND_IMGS[key])
    el = f"{name}Round.border"
    if el not in st.element_names():
        st.element_create(el, "image", imgs[0], ("disabled", imgs[3]), ("pressed", imgs[2]), ("active", imgs[1]), border=9, padding=0, sticky="nsew")
    st.layout(f"{name}.TButton", [(el, {"sticky": "nsew", "children": [("Button.focus", {"sticky": "nsew", "children": [
        ("Button.padding", {"sticky": "nsew", "children": [("Button.label", {"sticky": "nsew"})]})]})]})])


def seg_kw():
    """보기 전환·마켓 선택 같은 세그먼트 버튼: 회색 바탕 위에서 고른 칸만 흰색(아임웹 ‘이미지로 등록 | 에디터로 등록’)."""
    return dict(bg=C["btn2"], fg=C["text"], selectcolor=C["surface"], activebackground=C["btn2_h"], activeforeground=C["text"],
                relief="flat", offrelief="flat", bd=0, highlightthickness=0)


def setup_style(root):
    st = ttk.Style(root)
    st.theme_use("clam")
    root.configure(bg=C["bg"])
    st.configure(".", font=F_BODY, background=C["bg"], foreground=C["text"], focuscolor=C["primary"])
    st.configure("TFrame", background=C["bg"])
    st.configure("Surface.TFrame", background=C["surface"])
    st.configure("TLabel", background=C["bg"], foreground=C["text"])
    st.configure("Surface.TLabel", background=C["surface"])
    st.configure("Muted.TLabel", background=C["surface"], foreground=C["text2"], font=F_SMALL)
    # 주 버튼 = 검정 채움, 보조 버튼 = 회색 채움(테두리 없음), 둘 다 모서리 8px — 아임웹 관리자 버튼 모양
    for name, colors, fg, pad, font in (
        ("Primary", (C["primary"], C["primary_h"], C["primary_a"], C["disabled_bg"]), "#FFFFFF", (18, 10), F_BOLD),
        ("Secondary", (C["btn2"], C["btn2_h"], C["btn2_a"], C["disabled_bg"]), C["text"], (16, 10), F_BOLD),
        ("Small", (C["btn2"], C["btn2_h"], C["btn2_a"], C["disabled_bg"]), C["text"], (12, 6), F_BODY),
    ):
        _round_button_style(st, root, name, colors)
        # 키보드 포커스 표시(Focus-visible): 주 버튼은 흰 점선, 보조 버튼은 파란 점선
        st.configure(f"{name}.TButton", foreground=fg, padding=pad, font=font,
                     focuscolor="#FFFFFF" if name == "Primary" else C["focus"], focusthickness=1)
        st.map(f"{name}.TButton", foreground=[("disabled", C["disabled"])])
    st.configure("TCombobox", fieldbackground=C["surface"], background=C["surface"], foreground=C["text"], bordercolor=C["border"],
                 lightcolor=C["border"], darkcolor=C["border"], arrowcolor=C["text2"], padding=8)
    st.map("TCombobox", fieldbackground=[("disabled", C["bg"]), ("readonly", C["surface"])],
           foreground=[("disabled", C["disabled"]), ("readonly", C["text"])],
           selectbackground=[("readonly", C["surface"])], selectforeground=[("readonly", C["text"])],
           bordercolor=[("focus", C["focus"])], lightcolor=[("focus", C["focus"])], darkcolor=[("focus", C["focus"])])
    st.configure("Search.TEntry", padding=(10, 8, 104, 8))  # 오른쪽 104px은 필터·돋보기·지우기 아이콘 자리
    root.option_add("*TCombobox*Listbox.font", "{Malgun Gothic} 10")
    root.option_add("*TCombobox*Listbox.selectBackground", C["open"])
    root.option_add("*TCombobox*Listbox.selectForeground", C["text"])
    root.option_add("*TCombobox*Listbox.background", C["surface"])
    st.configure("Link.TButton", background=C["surface"], foreground=C["link"], borderwidth=0, padding=(8, 4), relief="flat", lightcolor=C["surface"], darkcolor=C["surface"],
                 focuscolor=C["focus"], focusthickness=1)
    st.map("Link.TButton", foreground=[("disabled", C["disabled"]), ("pressed", C["link_a"]), ("active", C["link_h"])], background=[("active", C["surface"])])
    st.configure("Treeview", rowheight=ROW_H, background=C["surface"], fieldbackground=C["surface"], borderwidth=0, font=F_BODY)
    st.map("Treeview", background=[("selected", C["open"])], foreground=[("selected", C["text"])])
    st.configure("Treeview.Heading", background=C["hover"], foreground=C["text2"], font=F_SMALL, relief="flat", padding=(8, 8), bordercolor=C["line"], lightcolor=C["hover"], darkcolor=C["line"])
    st.map("Treeview.Heading", background=[("active", C["btn2"])])
    # 결과·규칙 요약 표: 체크박스가 없으므로 행 높이 28로 촘촘하게(읽기 전용 표)
    st.configure("Compact.Treeview", rowheight=28, background=C["surface"], fieldbackground=C["surface"], borderwidth=0, font=F_BODY)
    st.map("Compact.Treeview", background=[("selected", C["open"])], foreground=[("selected", C["text"])])
    st.configure("TEntry", fieldbackground=C["surface"], bordercolor=C["border"], lightcolor=C["border"], darkcolor=C["border"], padding=8)
    st.map("TEntry", bordercolor=[("focus", C["focus"])], lightcolor=[("focus", C["focus"])], darkcolor=[("focus", C["focus"])])
    st.configure("Horizontal.TProgressbar", troughcolor=C["btn2"], background=C["primary"], bordercolor=C["btn2"], lightcolor=C["primary"], darkcolor=C["primary"])
    st.configure("TScrollbar", background=C["btn2_a"], troughcolor=C["surface"], bordercolor=C["surface"], lightcolor=C["btn2_a"], darkcolor=C["btn2_a"], arrowcolor=C["text2"], arrowsize=12)
    st.map("TScrollbar", background=[("active", C["border"])])
    st.configure("TRadiobutton", background=C["surface"], font=F_BODY)
    st.map("TRadiobutton", background=[("active", C["surface"])])
    st.configure("TPanedwindow", background=C["bg"])


class ShopSettings(tk.Toplevel):
    """마켓 설정. 한국(기본 버전)은 기존 API Key, 미국·일본(언어 버전)은 아임웹 OpenAPI(개발자센터 앱) 연결."""

    def __init__(self, app, initial_id):
        super().__init__(app)
        self.app = app
        self.title("몰 설정")
        self.configure(bg=C["surface"])
        self.transient(app)
        self.resizable(False, False)
        box = tk.Frame(self, bg=C["surface"], padx=24, pady=20)
        box.pack()
        tk.Label(box, text="몰 설정", font=F_H2, bg=C["surface"], fg=C["text"]).pack(anchor="w")
        tk.Label(box, text="한국·미국·일본은 같은 상품번호의 언어 버전이에요. 마켓마다 아임웹에서 발급한 API Key / Secret Key를 등록하면 그 마켓의 상세페이지를 수정할 수 있어요.",
                 font=F_BODY, bg=C["surface"], fg=C["text2"], justify="left", wraplength=560).pack(anchor="w", pady=(4, 12))
        self.nb = ttk.Notebook(box)
        self.nb.pack(fill="both")
        self.forms, self.tab_of = {}, {}
        for sh in app.shops:
            if sh.get("kind") != "unit":
                self._tab(sh)
                self.tab_of[sh["id"]] = self.nb.index("end") - 1
        self.units = [x for x in app.shops if x.get("kind") == "unit"]
        if self.units:
            self._unit_tab()
            for x in self.units:
                self.tab_of[x["id"]] = self.nb.index("end") - 1
        if initial_id in self.tab_of:
            self.nb.select(self.tab_of[initial_id])
        row = tk.Frame(box, bg=C["surface"])
        row.pack(fill="x", pady=(14, 0))
        ttk.Button(row, text="닫기", style="Secondary.TButton", command=self.destroy).pack(side="right")
        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        x = app.winfo_rootx() + (app.winfo_width() - self.winfo_width()) // 2
        y = app.winfo_rooty() + (app.winfo_height() - self.winfo_height()) // 4
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()

    # ----- 한국(기존 API Key) -----
    def _tab(self, sh):
        app = self.app
        f = tk.Frame(self.nb, bg=C["surface"], padx=16, pady=16)
        self.nb.add(f, text=f"  {sh['name']}  ")
        f.columnconfigure(1, weight=1)
        ready = app.shop_ready(sh)
        key = secret = ""
        if ready:
            try:
                key, secret = read_keys(app.key_path(sh))
            except ImwebError:
                pass
        v = {"key": tk.StringVar(value=key), "secret": tk.StringVar(value=secret), "url": tk.StringVar(value=sh.get("shop_url", ""))}
        status = tk.Label(f, text=f"✓ {sh['name']} 키가 등록되어 있어요" if ready else f"{sh['name']} 키가 아직 등록되지 않았어요",
                          font=F_BOLD, bg=C["surface"], fg=C["ok"] if ready else C["warn"])
        status.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))
        for r, (label, var, show) in enumerate((("API Key", v["key"], ""), ("Secret Key", v["secret"], "•"), ("상품 페이지 주소", v["url"], "")), 1):
            tk.Label(f, text=label, font=F_BODY, bg=C["surface"], fg=C["text"]).grid(row=r, column=0, sticky="w", pady=6, padx=(0, 12))
            e = ttk.Entry(f, textvariable=var, width=44, show=show)
            e.grid(row=r, column=1, sticky="ew", pady=6)
            if label == "Secret Key":
                ttk.Button(f, text="보기", style="Link.TButton", command=lambda e=e: e.config(show="" if str(e.cget("show")) else "•")).grid(row=r, column=2, padx=(6, 0))
        tk.Label(f, text="예) https://내쇼핑몰주소/shop_view?idx={}   ({} 자리에 상품번호가 들어가요. 비워 두면 ‘쇼핑몰에서 보기’가 꺼져요)",
                 font=F_SMALL, bg=C["surface"], fg=C["text2"], justify="left", wraplength=470).grid(row=4, column=1, columnspan=2, sticky="w")
        result = tk.Label(f, text="", font=F_BODY, bg=C["surface"], fg=C["text2"], justify="left", wraplength=470, anchor="w")
        result.grid(row=5, column=0, columnspan=3, sticky="w", pady=(10, 0))
        btns = tk.Frame(f, bg=C["surface"])
        btns.grid(row=6, column=0, columnspan=3, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="연결 확인", style="Secondary.TButton", command=lambda: self.test(sh)).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="저장", style="Primary.TButton", command=lambda: self.save(sh)).pack(side="left")
        v.update({"status": status, "result": result})
        self.forms[sh["id"]] = v

    def _say(self, sid, text, color):
        if self.winfo_exists():
            self.forms[sid]["result"].config(text=text, fg=color)

    def test(self, sh):
        v = self.forms[sh["id"]]
        k, sec = v["key"].get().strip(), v["secret"].get().strip()
        if not (k and sec):
            return self._say(sh["id"], "⚠ API Key와 Secret Key를 모두 입력해 주세요.", C["err"])
        self._say(sh["id"], "연결을 확인하는 중…", C["text2"])

        def work():
            c = ImwebClient(key=k, secret=sec)
            c.connect()
            return c.product_count()

        self.app.spawn(work, lambda n: self._say(sh["id"], f"✓ 연결됐어요 · 상품 {n:,}개를 확인했어요.", C["ok"]),
                       lambda e: self._say(sh["id"], f"⚠ 연결하지 못했어요. 키를 다시 확인해 주세요. ({e})", C["err"]))

    def save(self, sh):
        v = self.forms[sh["id"]]
        k, sec, url = v["key"].get().strip(), v["secret"].get().strip(), v["url"].get().strip()
        if bool(k) != bool(sec):
            return self._say(sh["id"], "⚠ API Key와 Secret Key를 모두 입력해 주세요.", C["err"])
        if url and "{}" not in url:
            return self._say(sh["id"], "⚠ 상품 페이지 주소에 상품번호 자리 {} 를 넣어 주세요. 예) https://내쇼핑몰주소/shop_view?idx={}", C["err"])
        if k and sec:
            write_key_file(self.app.key_path(sh), k, sec)
        sh["shop_url"] = url
        save_shops(self.app.shops)
        self.app.on_shop_saved(sh["id"])
        ready = self.app.shop_ready(sh)
        v["status"].config(text=f"✓ {sh['name']} 키가 등록되어 있어요" if ready else f"{sh['name']} 키가 아직 등록되지 않았어요", fg=C["ok"] if ready else C["warn"])
        self._say(sh["id"], "✓ 저장했어요.", C["ok"])

    # ----- 미국·일본(아임웹 OpenAPI) -----
    def _unit_tab(self):
        app, api = self.app, self.app.openapi
        f = tk.Frame(self.nb, bg=C["surface"], padx=16, pady=14)
        self.nb.add(f, text="  미국 · 일본  ")
        f.columnconfigure(1, weight=1)
        self.ustatus = tk.Label(f, text="", font=F_BOLD, bg=C["surface"], anchor="w")
        self.ustatus.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))
        tk.Label(f, text="① 아임웹 개발자센터에서 앱을 만들고(권한: 사이트 정보 읽기, 상품 읽기·쓰기) 아래 Redirect URI를 앱에 똑같이 등록하세요.\n"
                         "② 값을 입력하고 ‘승인하기’ → 브라우저에서 승인  ③ ‘언어 버전 불러오기’에서 미국·일본에 맞는 항목을 고르고 저장하세요.",
                 font=F_SMALL, bg=C["surface"], fg=C["text2"], justify="left", wraplength=540).grid(row=1, column=0, columnspan=3, sticky="w")
        ttk.Button(f, text="개발자센터 열기", style="Link.TButton", command=lambda: webbrowser.open("https://developers.imweb.me")).grid(row=2, column=0, columnspan=3, sticky="w")
        self.uv = {"cid": tk.StringVar(value=api.cfg.get("client_id", "")), "sec": tk.StringVar(value=api.cfg.get("client_secret", "")),
                   "site": tk.StringVar(value=api.cfg.get("site_code") or app.guess_site_code()),
                   "redir": tk.StringVar(value=api.cfg.get("redirect_uri") or DEFAULT_REDIRECT), "paste": tk.StringVar()}
        for r, (label, key, show) in enumerate((("Client ID", "cid", ""), ("Client Secret", "sec", "•"), ("사이트 코드", "site", ""), ("Redirect URI", "redir", "")), 3):
            tk.Label(f, text=label, font=F_BODY, bg=C["surface"], fg=C["text"]).grid(row=r, column=0, sticky="w", pady=4, padx=(0, 12))
            e = ttk.Entry(f, textvariable=self.uv[key], width=46, show=show)
            e.grid(row=r, column=1, sticky="ew", pady=4)
            if key == "sec":
                ttk.Button(f, text="보기", style="Link.TButton", command=lambda e=e: e.config(show="" if str(e.cget("show")) else "•")).grid(row=r, column=2, padx=(6, 0))
        row = tk.Frame(f, bg=C["surface"])
        row.grid(row=7, column=0, columnspan=3, sticky="w", pady=(8, 0))
        ttk.Button(row, text="승인하기 (브라우저 열기)", style="Secondary.TButton", command=self.start_auth).pack(side="left")
        tk.Label(row, text="   승인 뒤 주소창의 주소/코드 붙여넣기:", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(side="left")
        row2 = tk.Frame(f, bg=C["surface"])
        row2.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(4, 0))
        ttk.Entry(row2, textvariable=self.uv["paste"], width=44).pack(side="left", fill="x", expand=True)
        ttk.Button(row2, text="연결 완료", style="Secondary.TButton", command=self.finish_manual).pack(side="left", padx=(8, 0))
        self.umsg = tk.Label(f, text="", font=F_BODY, bg=C["surface"], fg=C["text2"], justify="left", wraplength=540, anchor="w")
        self.umsg.grid(row=9, column=0, columnspan=3, sticky="w", pady=(8, 0))
        ttk.Button(f, text="언어 버전 불러오기", style="Secondary.TButton", command=self.load_units).grid(row=10, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.ucombo, self.uurl, self.unit_by_label, self.unit_labels = {}, {}, {}, []
        r = 11
        for sh in self.units:
            tk.Label(f, text=f"{sh['name']} 언어 버전", font=F_BODY, bg=C["surface"], fg=C["text"]).grid(row=r, column=0, sticky="w", pady=4, padx=(0, 12))
            cb = ttk.Combobox(f, state="readonly", font=F_BODY, width=44, values=[])
            cb.grid(row=r, column=1, columnspan=2, sticky="ew", pady=4)
            if sh.get("unit_code"):
                cb.set(f"저장된 유닛 {sh['unit_code']}")
            self.ucombo[sh["id"]] = cb
            tk.Label(f, text=f"{sh['name']} 상품 페이지 주소", font=F_BODY, bg=C["surface"], fg=C["text"]).grid(row=r + 1, column=0, sticky="w", pady=4, padx=(0, 12))
            self.uurl[sh["id"]] = tk.StringVar(value=sh.get("shop_url", ""))
            ttk.Entry(f, textvariable=self.uurl[sh["id"]], width=46).grid(row=r + 1, column=1, columnspan=2, sticky="ew", pady=4)
            r += 2
        tk.Label(f, text="상품 페이지 주소 예) https://내쇼핑몰주소/shop_view?idx={}  (선택 사항)", font=F_SMALL, bg=C["surface"], fg=C["text2"]).grid(row=r, column=1, columnspan=2, sticky="w")
        btns = tk.Frame(f, bg=C["surface"])
        btns.grid(row=r + 1, column=0, columnspan=3, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="저장", style="Primary.TButton", command=self.save_units).pack()
        self._unit_status()

    def _unit_status(self):
        api = self.app.openapi
        ok = api.connected
        self.ustatus.config(text="✓ 아임웹 OpenAPI가 연결되어 있어요" if ok else "아임웹 OpenAPI가 아직 연결되지 않았어요", fg=C["ok"] if ok else C["warn"])

    def _usay(self, text, color):
        if self.winfo_exists():
            self.umsg.config(text=text, fg=color)
            self._unit_status()

    def _apply_app(self):
        v = self.uv
        vals = [v[k].get().strip() for k in ("cid", "sec", "site", "redir")]
        if not all(vals):
            self._usay("⚠ Client ID, Client Secret, 사이트 코드, Redirect URI를 모두 입력해 주세요.", C["err"])
            return False
        self.app.openapi.set_app(*vals)
        return True

    def start_auth(self):
        if not self._apply_app():
            return
        api = self.app.openapi
        state = uuid.uuid4().hex
        webbrowser.open(api.authorize_url(state))
        redir = api.cfg["redirect_uri"]
        import urllib.parse as up
        u = up.urlparse(redir)
        if u.scheme == "http" and u.hostname in ("localhost", "127.0.0.1") and u.port:
            self._usay("브라우저에서 아임웹 승인 화면을 열었어요. 승인하면 자동으로 이어져요… (최대 3분)", C["text2"])
            self.app.spawn(lambda: oa.wait_for_code(redir, state, 180), self._got_code, lambda e: self._usay(f"⚠ {e}", C["err"]))
        else:
            self._usay("브라우저에서 승인한 뒤, 주소창에 나온 주소(또는 code 값)를 위 칸에 붙여 넣고 ‘연결 완료’를 눌러 주세요.", C["text2"])

    def _got_code(self, code):
        if not code:
            return self._usay("⚠ 시간이 지났어요. 다시 ‘승인하기’를 눌러 주세요.", C["err"])
        self._exchange(code)

    def finish_manual(self):
        code = oa.extract_code(self.uv["paste"].get())
        if not code:
            return self._usay("⚠ 붙여 넣은 내용에서 코드를 찾지 못했어요.", C["err"])
        self._exchange(code)

    def _exchange(self, code):
        if not self._apply_app():
            return
        self._usay("연결하는 중…", C["text2"])

        def done(_):
            self._usay("✓ 연결됐어요. 언어 버전을 불러오는 중…", C["ok"])
            self.load_units()

        self.app.spawn(lambda: self.app.openapi.exchange_code(code), done, lambda e: self._usay(f"⚠ 연결하지 못했어요: {e}", C["err"]))

    def load_units(self):
        if not self.app.openapi.connected:
            return self._usay("⚠ 먼저 ‘승인하기’로 연결해 주세요.", C["err"])
        self._usay("언어 버전을 불러오는 중…", C["text2"])
        self.app.spawn(lambda: self.app.openapi.units(), self._fill_units, lambda e: self._usay(f"⚠ 불러오지 못했어요: {e}", C["err"]))

    @staticmethod
    def _guess(shop_id, units):
        want = {"US": ("US", "EN", "ENG"), "JP": ("JP", "JA", "JPN")}.get(shop_id, (shop_id,))
        cur = {"US": "USD", "JP": "JPY"}.get(shop_id)
        for u in units:
            if (u.get("langCode") or "").upper() in want:
                return u
        for u in units:
            if cur and u.get("currency") == cur:
                return u
        return None

    def _fill_units(self, units):
        if not self.winfo_exists():
            return
        self.unit_labels = [f"{u['name']} · {u['currency']} · {u['langCode'] or '?'}" for u in units]
        self.unit_by_label = {lb: u["unitCode"] for lb, u in zip(self.unit_labels, units)}
        for sh in self.units:
            cb = self.ucombo[sh["id"]]
            cb.config(values=self.unit_labels)
            pick = next((lb for lb, u in zip(self.unit_labels, units) if u["unitCode"] == sh.get("unit_code")), None)
            if not pick:
                g = self._guess(sh["id"], units)
                pick = self.unit_labels[units.index(g)] if g else ""
            cb.set(pick)
        self._usay(f"✓ 언어 버전 {len(units)}개를 불러왔어요. 미국·일본에 맞는 항목인지 확인하고 저장하세요.", C["ok"])

    def save_units(self):
        v = self.uv
        vals = [v[k].get().strip() for k in ("cid", "sec", "site", "redir")]
        if any(vals):
            if not all(vals):
                return self._usay("⚠ 앱 정보 4가지를 모두 입력하거나 모두 비워 주세요.", C["err"])
            self.app.openapi.set_app(*vals)
        for sh in self.units:
            url = self.uurl[sh["id"]].get().strip()
            if url and "{}" not in url:
                return self._usay(f"⚠ {sh['name']} 상품 페이지 주소에 상품번호 자리 {{}} 를 넣어 주세요.", C["err"])
        for sh in self.units:
            code = self.unit_by_label.get(self.ucombo[sh["id"]].get())
            if code:
                sh["unit_code"] = code
            sh["shop_url"] = self.uurl[sh["id"]].get().strip()
        save_shops(self.app.shops)
        for sh in self.units:
            self.app.on_shop_saved(sh["id"])
        self._usay("✓ 저장했어요.", C["ok"])


IMG_ATTRS = ("img_on", "img_off", "img_on24", "img_off24", "img_rb_on", "img_rb_off", "img_search", "img_search_on", "img_filter", "img_filter_on")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("아임웹 상품 상세페이지 수정기")
        # 기본 창: 화면에 맞춰 최대 1680×1000(1920×1080 배율 100% 기준, 작업 표시줄·창 테두리 여유 80px), 화면 가운데
        sw, sh_ = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = max(1200, min(1680, sw - 80)), max(760, min(1000, sh_ - 80))
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh_ - h) // 2 - 20, 0)}")
        self.minsize(1200, 760)
        setup_style(self)
        self.shops = load_shops()
        self.openapi = OpenApi(OPENAPI_FILE, OPENAPI_BASE)  # 미국·일본(언어 버전)용 새 OpenAPI
        self._pending_checked = set()   # 마켓을 바꿔도 같은 상품(상품번호 동일)을 이어서 열기 위한 선택 기억
        self._pending_open = None       # 마켓을 바꾸기 전에 열려 있던 상품번호
        self._kb_row = None             # 키보드로 가리킨 목록 행
        self.plan_delete, self.plan_mode = [], None  # 일괄 수정에서 내용을 지우는 규칙 / 선택한 방식(적용 전 경고용)
        self.plan_skipped = []          # 바꿀 내용이 없어 건너뛰는 상품 [(몰ID, 상품번호, 상품명, 이유)] — 결과 화면에서 이유와 함께 알려 준다
        self.plan_sec = None            # 영역별 변경이면 (영역 집합, 영역 안에서 할 일)
        self.sec_keys, self.sec_action = set(), "replace"  # 영역별 바꾸기: 고른 영역(A~D) / 할 일
        self.fetched = {}               # (마켓ID, 상품번호) -> (시각, 상품)  언어 버전 상세 설명을 필요할 때 받아 둔 것
        self.shop = self.shops[0]   # 현재 선택한 몰
        self.shop_gen = 0           # 몰을 바꿀 때마다 +1 (이전 몰의 늦게 도착한 결과를 버리기 위함)
        self.clients = {}           # 몰별 API 클라이언트
        self.client_lock = threading.Lock()
        self.products, self.by_no, self.merged = [], {}, []
        self.checked = set()
        self.last_click = None
        self.cur_no = None          # 수정 중인 상품
        self.orig_text = ""
        self.plan = []              # 일괄: [(no, old, new)]
        self.view = "empty"         # empty | single | bulk | thumb
        self.thumb_cur, self.thumb_rows, self.t_view, self._t_job = None, [], None, None
        self.thumb_map = None  # 매칭표(엑셀): {"path", "map": {파일키: [상품번호]}, "info"}
        self.gen_table = None  # 세대·연식표(엑셀): {"path", "gen": {상품번호: ‘세대 연식’}, "master"} — 같은 이름 상품을 이미지의 세대·연식으로 구분
        self.t_markets, self._act_sig = set(), None  # 썸네일을 적용할 마켓 ID들 / 적용 막대 마켓 영역을 다시 그릴 필요가 있는지 비교용
        self.t_guide_open, self._t_auto = True, False  # 썸네일 화면의 1·2·3 안내 카드 펼침 여부 / 적용할 줄이 처음 생겼을 때 한 번 자동으로 접었는지
        self.thumb_all = False  # True: [엑셀로 썸네일 교체]로 들어옴 — 체크와 상관없이 전체 상품에서 찾고, 엑셀(상품번호 줄)이 대상을 정한다
        self.thumb_mode = "bulk"  # product:열어 둔 상품 1개의 썸네일 탭(상세페이지 탭과 함께 쓴다) / bulk: 체크한 여러 상품
        self.img_filter_key = "all"  # 목록의 이미지 필터
        self._tip_imgs = {}  # 목록 마우스 오버 미리보기 이미지 캐시 {주소: PhotoImage}
        self.step_no = 1
        self.q = queue.Queue()
        self.busy = False
        self.refreshing = False
        self.cancel = threading.Event()
        self._render_job = self._banner_job = self._draw_job = self._bulk_job = None
        self.target_sel = set()      # 일괄 수정에서 함께 적용할 다른 마켓(몰) ID
        self.include_cur = True      # 일괄 수정에서 지금 보는 마켓도 적용할지(체크 해제하면 선택한 다른 마켓에만 적용)
        self.flag_tabs = []
        self.other_scope = "same_no"  # 다른 언어 버전의 대상: same_no(체크한 상품과 같은 상품번호) | match(찾을 내용이 있는 모든 상품, 한국 저장본 기준)
        self.extra_plans = {}        # {몰ID: [(no, old, new)]} 다른 마켓의 변경 계획
        self.extra_src = {}          # {몰ID: {no: 상품}} 백업/표시용 원본
        self.view_items = []         # 미리보기 순회용 [(몰ID, no, old, new, 상품명)]
        self.sec_items = []          # 옵틱글래스 영역별 편집 항목
        self.sec_mode = False
        self.plan_rules = None       # 일괄 수정(찾아서 바꾸기)에 쓴 규칙 목록
        self.rule_rows = []
        self.applied = ""            # 마지막으로 실행한 검색어
        self.cat_codes = None        # 선택한 카테고리의 코드 집합 (None = 전체)
        self.cat_tree = []           # 아임웹 카테고리 트리
        self.cat_top = None          # 선택한 상위 카테고리 노드
        self.cat_sub = None          # 선택한 하위 카테고리 코드
        self.split_ratio = 0.5  # 코드 : 화면 비율(기본 5:5, 사용자가 구분선을 옮기면 그 비율을 기억)
        self.views_ready = self.bulk_views_ready = False
        self._tip_key = self._tip_job = self._tip_win = None
        self.last_result = None      # 마지막 일괄 적용 결과(적용 결과 화면용)
        self.list_collapsed = False  # 상품 목록 접힘 여부
        self.history_win = None
        self._build()
        self.after(30, self._pump)
        self.after(60, self.startup)

    def report_callback_exception(self, exc, val, tb):
        try:
            ERROR_LOG.write_text(f"[{datetime.now():%Y-%m-%d %H:%M:%S}]\n" + "".join(traceback.format_exception(exc, val, tb)), encoding="utf-8")
        except OSError:
            pass
        self.show_banner("err", "예상치 못한 오류가 발생했어요. 오류로그.txt 파일을 개발 담당자에게 전달해 주세요.")

    # ================= 레이아웃 =================
    def _build(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self.main_pw = tk.PanedWindow(self, orient="horizontal", sashwidth=8, sashrelief="flat", bd=0, bg=C["bg"], opaqueresize=False)
        self.main_pw.grid(row=1, column=0, columnspan=2, sticky="nsew", padx=16, pady=16)
        self._build_header()
        self._build_list()
        self._build_workspace()
        self._build_footer()
        self.bind_all("<Control-s>", lambda e: self.primary_action())
        self.bind_all("<Control-b>", lambda e: self.toggle_list())       # 목록 접기/펼치기 (VS Code의 사이드바 단축키와 같음)
        self.bind_all("<Alt-z>", lambda e: self.toggle_wrap())           # 긴 줄 자동 줄바꿈 켜기/끄기 (VS Code와 같음)
        self.show_view("empty")

    def _make_flag_tabs(self, parent):
        """아임웹 관리자처럼 국기 탭으로 마켓(언어 버전)을 고른다. 누르면 같은 상품을 그 마켓 화면으로 연다."""
        seg = tk.Frame(parent, bg=C["surface"])
        for sh in self.shops:
            sid = sh["id"]
            tab = tk.Frame(seg, bg=C["surface"], cursor="hand2", padx=10, pady=5)
            tab.pack(side="left", padx=(0, 6))
            lab = tk.Label(tab, text=sh["name"], font=F_BOLD, bg=C["surface"], fg=C["text"])
            lab.pack(side="left")
            bar = tk.Frame(tab, bg=C["surface"], height=3)  # 선택한 탭 밑줄
            bar.place(relx=0, rely=1.0, relwidth=1.0, anchor="sw", height=3)
            for w in (tab, lab):
                w.bind("<Button-1>", lambda e, sid=sid: self.switch_shop(sid))
            self.shop_btns.setdefault(sid, []).append(lab)
            self.shop_tips.setdefault(sid, []).append(Tip(tab, ""))
            self.flag_tabs.append((sid, bar))
        self._paint_flag_tabs()
        return seg

    def _flag_bar(self, parent):
        """‘수정 화면’ 라벨 + 마켓 탭. 어느 마켓의 화면을 보고 수정할지 고른다(상품 상세 설명·썸네일 이미지 두 탭에 같이 둔다)."""
        fr = tk.Frame(parent, bg=C["surface"])
        tk.Label(fr, text="수정 화면", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(side="left", padx=(0, 14))
        self._make_flag_tabs(fr).pack(side="left")
        return fr

    def _paint_flag_tabs(self):
        for sid, bar in self.flag_tabs:
            bar.config(bg=C["primary"] if sid == self.shop["id"] else C["surface"])

    def _make_shop_segment(self, parent, font=None, padx=14, pady=5):
        """한국 | 미국 | 일본 선택(아임웹 관리자의 국기 탭처럼). 헤더와 수정 화면에 같은 선택값을 공유해서 둔다."""
        seg = tk.Frame(parent, bg=C["btn2"], padx=3, pady=3)
        for sh in self.shops:
            b = tk.Radiobutton(seg, text=sh["name"], value=sh["id"], variable=self.shop_var, indicatoron=False, font=font or F_BOLD, padx=padx, pady=pady,
                               **seg_kw(),
                               command=lambda sid=sh["id"]: self.switch_shop(sid))
            b.pack(side="left")
            self.shop_btns.setdefault(sh["id"], []).append(b)
            self.shop_tips.setdefault(sh["id"], []).append(Tip(b, ""))
        return seg

    def _build_header(self):
        h = tk.Frame(self, bg=C["surface"], height=56, highlightthickness=0)
        h.grid(row=0, column=0, columnspan=2, sticky="ew")
        h.pack_propagate(False)
        tk.Label(h, text="상세페이지 수정기", font=F_H1, bg=C["surface"], fg=C["text"]).pack(side="left", padx=(24, 16))
        self.shop_var = tk.StringVar(value=self.shop["id"])
        self.shop_btns, self.shop_tips = {}, {}
        self.hdr_seg = self._make_shop_segment(h)
        self.hdr_seg.pack(side="left", padx=(0, 16))
        self.dot = tk.Label(h, text="●", font=F_SMALL, bg=C["surface"], fg=C["disabled"])
        self.dot.pack(side="left")
        self.sync = tk.Label(h, text="시작하는 중…", font=F_SMALL, bg=C["surface"], fg=C["text2"])
        self.sync.pack(side="left", padx=(4, 0))
        self._build_dark_switch(h)
        # 오른쪽: 자주 쓰는 순서대로 [새로고침] [작업 내역] · 몰 설정(가끔 쓰는 설정은 링크로 비중을 낮춘다)
        cfg = ttk.Button(h, text="몰 설정…", style="Link.TButton", command=lambda: self.open_shop_settings())
        cfg.pack(side="right", padx=(0, 8))
        Tip(cfg, "미국·일본 등 몰별 API 키와 상품 페이지 주소를 등록해요")
        man = ttk.Button(h, text="사용방법", style="Small.TButton", command=self.open_manual)
        man.pack(side="right", padx=(0, 8))
        Tip(man, "화면 캡처가 들어 있는 사용방법을 팝업으로 열어요. 창을 옆에 두고 보면서 따라 할 수 있어요")
        hist = ttk.Button(h, text="작업 내역·되돌리기", style="Small.TButton", command=self.open_history)
        hist.pack(side="right", padx=(0, 8))
        Tip(hist, "적용한 작업과 결과를 보고, 작업 단위로 되돌려요")
        self.btn_refresh = ttk.Button(h, text="새로고침", style="Small.TButton", command=self.refresh)
        self.btn_refresh.pack(side="right", padx=(0, 8))
        Tip(self.btn_refresh, "아임웹의 최신 상품 정보를 다시 불러와요 (약 25초)")
        xl = ttk.Button(h, text="엑셀로 썸네일 교체", style="Small.TButton", command=self.open_thumbs_excel)
        xl.pack(side="right", padx=(0, 8))
        Tip(xl, "상품을 체크하지 않아도 돼요. 엑셀(상품번호 · 썸네일 이미지명)과 이미지 폴더만 고르면 엑셀에 적힌 상품의 썸네일을 한꺼번에 바꿔요")
        tk.Frame(self, bg=C["line"], height=1).grid(row=0, column=0, columnspan=2, sticky="sew")

    # ---- 야간 모드 ----
    def _build_dark_switch(self, h):
        self.dark = C["bg"] == DARK["bg"]
        box = tk.Frame(h, bg=C["surface"], cursor="hand2")
        box.pack(side="right", padx=(0, 20))
        self.dark_lbl = tk.Label(box, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"], cursor="hand2")
        self.dark_lbl.pack(side="left", padx=(0, 8))
        self.dark_sw = tk.Canvas(box, width=44, height=24, bg=C["surface"], highlightthickness=1, highlightbackground=C["surface"],
                                 highlightcolor=C["focus"], cursor="hand2", takefocus=True)
        self.dark_sw.pack(side="left")
        for w in (box, self.dark_lbl, self.dark_sw):
            w.bind("<Button-1>", lambda e: self.set_dark(not self.dark))
        for k in ("<space>", "<Return>"):
            self.dark_sw.bind(k, lambda e: self.set_dark(not self.dark))
        Tip(self.dark_sw, "화면을 어두운 색으로 바꿔요 (다음에 열어도 유지돼요)")
        self._draw_switch()

    def _draw_switch(self):
        c, on = self.dark_sw, self.dark
        c.delete("all")
        col = C["primary"] if on else C["disabled"]
        c.create_oval(2, 2, 22, 22, fill=col, outline=col)
        c.create_oval(22, 2, 42, 22, fill=col, outline=col)
        c.create_rectangle(12, 2, 32, 22, fill=col, outline=col)
        x = 32 if on else 12
        c.create_oval(x - 8, 4, x + 8, 20, fill="#FFFFFF", outline="#FFFFFF")
        self.dark_lbl.config(text="야간 모드 켜짐" if on else "야간 모드 꺼짐")

    def set_dark(self, on):
        """화면 색을 야간/주간으로 바꾼다. 이미 만들어진 화면 부품의 색을 옛 색 → 새 색으로 한 번에 바꿔 칠한다."""
        if on == self.dark:
            return
        old, new = dict(C), (DARK if on else LIGHT)
        C.update(new)
        HL_COLORS.update({"h_cmt": C["hl_cmt"], "h_tag": C["hl_tag"], "h_attr": C["hl_attr"], "h_str": C["hl_str"]})
        self.dark = on
        save_dark(on)
        cmap = {}
        for k, v in old.items():  # 같은 옛 색이 여러 이름이면 앞의 이름(bg, primary…)을 따른다
            cmap.setdefault(v.lower(), new[k])
        fg_extra = {"#000000": C["text"]} if on else {}
        bg_extra = {"#f0f0f0": C["bg"]} if on else {}
        keep = [getattr(self, n) for n in IMG_ATTRS if hasattr(self, n)]  # 바꾸는 동안 옛 그림이 지워지지 않게 붙잡아 둔다
        imgmap = self._rebuild_images()
        setup_style(self)
        self.update_idletasks()
        self._recolor(self, cmap, fg_extra, bg_extra, imgmap)
        for n in ("tree",):
            try:
                self.paint_rows(list(getattr(self, n).get_children()))
            except (tk.TclError, AttributeError):
                pass
        self._draw_switch()
        del keep

    def _rebuild_images(self):
        imgmap = {}
        makers = {"img_on": lambda: make_checkbox(True, 20), "img_off": lambda: make_checkbox(False, 20),
                  "img_on24": lambda: make_checkbox(True), "img_off24": lambda: make_checkbox(False),
                  "img_rb_on": lambda: make_radio(True), "img_rb_off": lambda: make_radio(False),
                  "img_search": lambda: make_magnifier(C["text2"]), "img_search_on": lambda: make_magnifier(C["link"]),
                  "img_filter": lambda: make_funnel(C["text2"]), "img_filter_on": lambda: make_funnel(C["link"])}
        for n, mk in makers.items():
            if hasattr(self, n):
                img = mk()
                imgmap[str(getattr(self, n))] = img
                setattr(self, n, img)
        return imgmap

    def _recolor(self, w, cmap, fg_extra, bg_extra, imgmap):
        name = type(w).__name__
        if "Html" in name or "tkinterweb" in type(w).__module__:
            return  # 상품 상세페이지 화면은 실제 쇼핑몰처럼 원래 색 그대로 보여 준다
        def conv(opt_v, extra, allow_white):
            try:
                r, g, b = w.winfo_rgb(opt_v)
            except tk.TclError:
                return None
            h = "#%02x%02x%02x" % (r >> 8, g >> 8, b >> 8)
            if h == "#ffffff" and not allow_white:
                return None
            return extra.get(h) or cmap.get(h)
        if not isinstance(w, ttk.Widget):
            for opt, extra, white in (("background", bg_extra, True), ("highlightbackground", bg_extra, True), ("highlightcolor", bg_extra, True),
                                      ("selectbackground", bg_extra, True), ("activebackground", bg_extra, True), ("troughcolor", bg_extra, True),
                                      ("readonlybackground", bg_extra, True), ("selectcolor", bg_extra, True), ("foreground", fg_extra, False), ("insertbackground", fg_extra, False),
                                      ("selectforeground", fg_extra, False), ("activeforeground", fg_extra, False), ("disabledforeground", fg_extra, False)):
                try:
                    v = str(w.cget(opt))
                except tk.TclError:
                    continue
                if v and (t := conv(v, extra, white)):
                    try:
                        w.configure(**{opt: t})
                    except tk.TclError:
                        pass
            if isinstance(w, tk.Text):
                for tag in w.tag_names():
                    for opt, extra, white in (("background", bg_extra, True), ("foreground", fg_extra, False)):
                        v = w.tag_cget(tag, opt)
                        if v and (t := conv(v, extra, white)):
                            w.tag_configure(tag, **{opt: t})
            elif isinstance(w, tk.Canvas) and w is not getattr(self, "dark_sw", None):
                for i in w.find_all():
                    for opt in ("fill", "outline"):
                        try:
                            v = w.itemcget(i, opt)
                        except tk.TclError:
                            continue
                        if v and (t := conv(v, bg_extra, False)):
                            w.itemconfigure(i, **{opt: t})
        if isinstance(w, ttk.Treeview):
            for tag in ("chk", "cur", "kb", "del", "none", "applied", "skipped", "failed", "pending", "ok", "warn", "err", "done"):
                for opt, extra, white in (("background", bg_extra, True), ("foreground", fg_extra, False)):
                    v = str(w.tag_configure(tag, opt) or "")
                    if v and (t := conv(v, extra, white)):
                        w.tag_configure(tag, **{opt: t})
        try:
            img = str(w.cget("image"))
            if img in imgmap:
                w.configure(image=imgmap[img])
        except tk.TclError:
            pass
        for ch in w.winfo_children():
            self._recolor(ch, cmap, fg_extra, bg_extra, imgmap)

    def _build_list(self):
        left = tk.Frame(self.main_pw, bg=C["surface"], width=LEFT_W, highlightthickness=1, highlightbackground=C["line"])
        left.pack_propagate(False)
        self.main_pw.add(left, width=LEFT_W, minsize=340, stretch="never")
        self.left_panel = left
        # 접힌 목록 막대(32px): 편집 공간이 더 필요할 때 목록을 접는다. 막대 어디를 눌러도 다시 펼친다.
        self.rail = tk.Frame(self.main_pw, bg=C["surface"], width=32, highlightthickness=1, highlightbackground=C["line"], cursor="hand2")
        self.rail.pack_propagate(False)
        tk.Label(self.rail, text="»", font=F_H1, bg=C["surface"], fg=C["primary"]).pack(pady=(12, 8))
        tk.Label(self.rail, text="상\n품\n목\n록", font=F_SMALL, bg=C["surface"], fg=C["text"]).pack()
        self.rail_count = tk.Label(self.rail, text="", font=F_SMALL, bg=C["surface"], fg=C["primary"], justify="center")
        self.rail_count.pack(pady=(12, 0))
        for w in (self.rail, *self.rail.winfo_children()):
            w.bind("<Button-1>", lambda ev: self.toggle_list())
        Tip(self.rail, "상품 목록 펼치기 (Ctrl+B)")
        title = ttk.Frame(left, style="Surface.TFrame")
        title.pack(fill="x", padx=16, pady=(12, 0))
        tk.Label(title, text="상품 목록", font=F_BOLD, bg=C["surface"], fg=C["text"]).pack(side="left")
        fold = ttk.Button(title, text="« 목록 접기", style="Link.TButton", command=self.toggle_list)
        fold.pack(side="right")
        Tip(fold, "목록을 접어 코드와 화면을 넓게 봐요 (Ctrl+B)")
        # 선택 버튼 줄은 폭이 꽉 차서(최소 폭 340px) 카테고리 선택은 제목 줄에 둔다
        b_cat = ttk.Button(title, text="카테고리로 선택", style="Link.TButton", command=self.pick_by_category)
        b_cat.pack(side="right", padx=(0, 4))
        Tip(b_cat, "카테고리(상위·하위)를 체크해 그 안의 상품을 한꺼번에 선택해요")
        sb_ = ttk.Frame(left, style="Surface.TFrame")
        sb_.pack(fill="x", padx=16, pady=(4, 8))
        self.search = tk.StringVar()
        e = ttk.Entry(sb_, textvariable=self.search, style="Search.TEntry")
        e.pack(side="left", fill="x", expand=True)
        self.search_entry = e
        self.search_hint = tk.Label(e, text="상품명 또는 번호 입력 후 Enter", font=F_BODY, bg=C["surface"], fg=C["text2"], cursor="xterm")
        self.search_hint.place(x=10, rely=0.5, anchor="w")
        self.search_hint.bind("<Button-1>", lambda ev: e.focus_set())
        e.bind("<FocusIn>", lambda ev: self.search_hint.place_forget())
        e.bind("<FocusOut>", lambda ev: None if self.search.get() else self.search_hint.place(x=10, rely=0.5, anchor="w"))
        e.bind("<Return>", lambda ev: self.run_search())
        # 검색창 안쪽 오른쪽: [✕(입력이 있을 때만)] [돋보기]
        self.img_search = make_magnifier(C["text2"])
        self.img_search_on = make_magnifier(C["link"])
        go = tk.Label(e, image=self.img_search, bg=C["surface"], cursor="hand2")
        go.place(relx=1.0, x=-10, rely=0.5, anchor="e")
        go.bind("<Button-1>", lambda ev: self.run_search())
        go.bind("<Enter>", lambda ev: go.config(image=self.img_search_on))
        go.bind("<Leave>", lambda ev: go.config(image=self.img_search))
        Tip(go, "검색 (Enter)")
        self.clear_btn = tk.Label(e, text="✕", font=F_BODY, bg=C["surface"], fg=C["text2"], cursor="hand2")
        self.clear_btn.bind("<Button-1>", lambda ev: self.clear_search())
        self.clear_btn.bind("<Enter>", lambda ev: self.clear_btn.config(fg=C["text"]))
        self.clear_btn.bind("<Leave>", lambda ev: self.clear_btn.config(fg=C["text2"]))
        Tip(self.clear_btn, "검색어 지우기")
        self.search.trace_add("write", lambda *_: self._toggle_clear())  # 아이콘 표시만 바꿈(검색은 Enter/돋보기 때만)
        # 선택 버튼 줄(전체 선택 / 전체 해제 / N개 선택됨) — 필터 패널과 칩은 이 줄 위에 끼워 넣는다
        self.btn_row = ttk.Frame(left, style="Surface.TFrame")
        self.btn_row.pack(fill="x", padx=16, pady=(0, 8))
        b_all = ttk.Button(self.btn_row, text="전체 선택", style="Small.TButton", command=lambda: self.select_visible(True))
        b_all.pack(side="left")
        Tip(b_all, "검색·필터 결과에 보이는 상품을 모두 일괄 수정 대상으로 선택해요")
        b_none = ttk.Button(self.btn_row, text="선택 해제", style="Small.TButton", command=self.uncheck_all)
        b_none.pack(side="left", padx=8)
        Tip(b_none, "체크한 상품을 모두 해제해요 (열려 있는 상품은 그대로예요)")
        self.sel_label = tk.Label(self.btn_row, text="0개 선택됨", font=F_BOLD, bg=C["surface"], fg=C["text"])
        self.sel_label.pack(side="right")

        # 검색창 안의 필터 아이콘 → 필터 패널(카테고리 상위/하위)
        self.img_filter = make_funnel(C["text2"])
        self.img_filter_on = make_funnel(C["link"])
        self.filter_btn = tk.Label(e, image=self.img_filter, bg=C["surface"], cursor="hand2")
        self.filter_btn.place(relx=1.0, x=-38, rely=0.5, anchor="e")
        self.filter_btn.bind("<Button-1>", lambda ev: self.toggle_filter_panel())
        Tip(self.filter_btn, "필터 (카테고리)")
        e.bind("<Escape>", lambda ev: self.close_filter_panel())
        self.filter_panel = tk.Frame(left, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        inner = tk.Frame(self.filter_panel, bg=C["surface"])
        inner.pack(fill="x", padx=12, pady=12)
        head = tk.Frame(inner, bg=C["surface"])
        head.pack(fill="x")
        tk.Label(head, text="필터", font=F_BOLD, bg=C["surface"], fg=C["text"]).pack(side="left")
        ttk.Button(head, text="초기화", style="Link.TButton", command=self.reset_category).pack(side="right")  # 카테고리와 이미지 필터를 함께 초기화
        tk.Label(inner, text="카테고리", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(anchor="w", pady=(6, 4))
        cb = tk.Frame(inner, bg=C["surface"])
        cb.pack(fill="x")
        cb.columnconfigure(0, weight=3, minsize=110)
        cb.columnconfigure(1, weight=2, minsize=90)
        self.cat_top_box = ttk.Combobox(cb, state="readonly", font=F_BODY, height=14, width=1, values=["전체 카테고리"])
        self.cat_top_box.set("전체 카테고리")
        self.cat_top_box.grid(row=0, column=0, sticky="ew")
        self.cat_sub_var = tk.StringVar(value="하위 카테고리")
        self.cat_sub_box = ttk.Combobox(cb, textvariable=self.cat_sub_var, state="disabled", font=F_BODY, height=14, width=1, values=[])
        self.cat_sub_box.grid(row=0, column=1, sticky="ew", padx=(6, 0))
        for box, handler in ((self.cat_top_box, self.on_cat_top), (self.cat_sub_box, self.on_cat_sub)):
            box.bind("<<ComboboxSelected>>", handler)
            box.bind("<MouseWheel>", lambda ev: "break")  # 스크롤하다가 카테고리가 바뀌는 사고 방지
        Tip(self.cat_top_box, "상위 카테고리를 고르면 그 안에서만 검색해요")
        Tip(self.cat_sub_box, "상위 카테고리를 고른 뒤 하위 카테고리를 고를 수 있어요")
        tk.Label(inner, text="상위 카테고리를 고르면 하위 카테고리를 고를 수 있어요.", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(anchor="w", pady=(6, 0))
        tk.Label(inner, text="이미지(썸네일)", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(anchor="w", pady=(10, 4))
        self.img_box = ttk.Combobox(inner, state="readonly", font=F_BODY, height=8, width=1, values=[t for _k, t in IMG_FILTERS])
        self.img_box.current(0)
        self.img_box.pack(fill="x")
        self.img_box.bind("<<ComboboxSelected>>", self.on_img_filter)
        self.img_box.bind("<MouseWheel>", lambda ev: "break")
        Tip(self.img_box, "이미지가 2장 이상인 상품, 이 프로그램으로 썸네일을 교체한 적 있는/없는 상품, 매칭표 대상 중 아직 안 올린 상품만 보여요")
        # 적용 중인 필터 요약(패널이 닫혀 있을 때만 표시)
        self.chip_row = tk.Frame(left, bg=C["surface"])
        self.chip = tk.Frame(self.chip_row, bg=C["open"])
        self.chip.pack(side="left")
        self.chip_text = tk.Label(self.chip, text="", font=F_SMALL, bg=C["open"], fg=C["text"], padx=8, pady=4, cursor="hand2")
        self.chip_text.pack(side="left")
        self.chip_text.bind("<Button-1>", lambda ev: self.toggle_filter_panel())
        chip_x = tk.Label(self.chip, text="✕", font=F_SMALL, bg=C["open"], fg=C["text2"], padx=6, cursor="hand2")
        chip_x.pack(side="left")
        chip_x.bind("<Button-1>", lambda ev: self.reset_category())
        Tip(chip_x, "이 필터 지우기")
        wrap = ttk.Frame(left, style="Surface.TFrame")
        wrap.pack(fill="both", expand=True, pady=(0, 0))
        self.img_on, self.img_off = make_checkbox(True, 20), make_checkbox(False, 20)   # 목록용(행 36px)
        self.img_on24, self.img_off24 = make_checkbox(True), make_checkbox(False)       # 화면 안 선택용
        self.img_rb_on, self.img_rb_off = make_radio(True), make_radio(False)  # 하나만 고르는 곳은 동그라미
        self.tree = ttk.Treeview(wrap, columns=("no", "name"), show="tree headings", selectmode="none", height=5)
        self.tree.heading("#0", text="선택", command=self.toggle_visible)
        self.tree.heading("no", text="번호")
        self.tree.heading("name", text="상품명 — 누르면 열려요", anchor="w")
        self.tree.column("#0", width=56, anchor="center", stretch=False)
        self.tree.column("no", width=72, anchor="center", stretch=False)
        self.tree.column("name", width=200, anchor="w")
        self.tree.tag_configure("chk", background=C["checked"])  # 일괄 수정 대상으로 체크됨
        self.tree.tag_configure("cur", background=C["open"], font=F_BOLD)  # 지금 열려 있는 상품
        self.tree.tag_configure("kb", background=C["kb"])  # 키보드로 가리키는 행
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        self.tree.bind("<Button-1>", self.on_tree_click)
        self.tree.bind("<Up>", lambda e: self._tree_move(-1))
        self.tree.bind("<Down>", lambda e: self._tree_move(1))
        self.tree.bind("<space>", lambda e: self._tree_key_check())
        self.tree.bind("<Return>", lambda e: self._tree_key_open())
        self.tree.bind("<FocusOut>", lambda e: self._set_kb(None), add="+")
        self.tree.bind("<Motion>", self._tree_hover)
        self.tree.bind("<Leave>", self._hide_name_tip)
        self.tree.bind("<ButtonPress>", self._hide_name_tip, add="+")
        self.tree.bind("<MouseWheel>", self._hide_name_tip, add="+")
        foot = ttk.Frame(left, style="Surface.TFrame")
        foot.pack(side="bottom", fill="x", padx=16, pady=8, before=wrap)  # 목록보다 먼저 자리를 잡아 필터를 펼쳐도 사라지지 않게
        self.list_foot = ttk.Label(foot, style="Muted.TLabel", text="")
        self.list_foot.pack(side="left")
        self.btn_reset = ttk.Button(foot, text="검색 조건 지우기", style="Link.TButton", command=self.reset_filters)
        # 체크한 상품이 있을 때만 보이는 선택 바: 일괄 수정으로 들어가는 유일한 입구
        self.sel_bar = tk.Frame(left, bg=C["surface"])
        self.btn_bulk = ttk.Button(self.sel_bar, text="", style="Primary.TButton", command=self.start_bulk)
        self.btn_bulk.pack(fill="x")
        self.btn_bulk_thumb = ttk.Button(self.sel_bar, text="", style="Secondary.TButton", command=self.open_thumbs)  # 체크한 상품의 썸네일을 한꺼번에 교체
        self.btn_bulk_thumb.pack(fill="x", pady=(6, 0))
        self.sel_bar_foot = foot
        self.empty_list = tk.Label(wrap, text="검색 결과가 없어요.\n상품명 일부나 번호만 입력해 보세요.", font=F_BODY, fg=C["text2"], bg=C["surface"], justify="center")

    def _build_workspace(self):
        ws = ttk.Frame(self.main_pw)
        self.main_pw.add(ws, minsize=560, stretch="always")
        ws.columnconfigure(0, weight=1)
        ws.rowconfigure(2, weight=1)
        self.ws = ws
        self.banner = tk.Frame(ws)  # 필요할 때만 grid
        # 아임웹 상품 수정 화면처럼: 테두리 없는 흰 작업면 카드. 섹션 메뉴(탭·단계)는 작업면 맨 위 줄에 둔다
        main = tk.Frame(ws, bg=C["bg"])
        main.grid(row=2, column=0, sticky="nsew")
        main.columnconfigure(0, weight=1)
        main.rowconfigure(0, weight=1)
        body = tk.Frame(main, bg=C["surface"], highlightthickness=0)
        body.grid(row=0, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        # 상품 1개를 열었을 때만 보이는 작업 탭: [상세페이지] [썸네일] — 탭을 오가도 각 탭에 입력한 내용은 그대로 남는다
        self.tabbar = tk.Frame(body, bg=C["surface"])
        self.tab_lbl, self.tab_bar = {}, {}
        for key, txt in (("detail", "상세페이지"), ("thumb", "썸네일")):
            box = tk.Frame(self.tabbar, bg=C["surface"])
            box.pack(side="left", padx=(8 if key == "detail" else 0, 0))
            t = tk.Label(box, text=txt, font=F_BOLD, bg=C["surface"], fg=C["text2"], padx=14, pady=9, cursor="hand2")
            t.pack()
            self.tab_bar[key] = tk.Frame(box, bg=C["surface"], height=2)
            self.tab_bar[key].pack(fill="x", padx=10)
            t.bind("<Button-1>", lambda e, k=key: self.go_tab(k))
            self.tab_lbl[key] = t
        # 일괄(상세·썸네일)일 때 같은 자리에 보이는 단계 줄: ① › ② › ③ … 대상 개수
        self.stepbar = tk.Frame(body, bg=C["surface"])
        self.step_top = []
        for i in range(3):
            if i:
                tk.Label(self.stepbar, text="›", font=F_BODY, bg=C["surface"], fg=C["text2"]).pack(side="left", padx=8)
            num = tk.Label(self.stepbar, text=str(i + 1), font=F_BOLD, width=2, bg=C["btn2"], fg=C["text2"])
            num.pack(side="left", pady=10, padx=(24 if i == 0 else 0, 0))
            lab = tk.Label(self.stepbar, text="", font=F_BODY, bg=C["surface"], fg=C["text2"])
            lab.pack(side="left", padx=(6, 0))
            self.step_top.append((num, lab))
        self.step_info = tk.Label(self.stepbar, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"])
        self.step_info.pack(side="right", padx=24)
        self.f_empty = tk.Frame(body, bg=C["surface"])
        self.f_single = tk.Frame(body, bg=C["surface"])
        self.f_bulk = tk.Frame(body, bg=C["surface"])
        self.f_thumb = tk.Frame(body, bg=C["surface"])
        for f in (self.f_empty, self.f_single, self.f_bulk, self.f_thumb):
            f.grid(row=1, column=0, sticky="nsew")
        self.tabbar.grid(row=0, column=0, sticky="ew")
        self.tabbar.grid_remove()
        self.stepbar.grid(row=0, column=0, sticky="ew")
        self.stepbar.grid_remove()
        self._build_empty()
        self._build_single()
        self._build_bulk()
        self._build_thumb()
        # 액션 막대: 아임웹 상품 수정 화면의 오른쪽 위 ‘저장’처럼 작업면 위에 둔다(상태 안내 왼쪽 · 버튼 오른쪽)
        act = tk.Frame(ws, bg=C["surface"], height=60, highlightthickness=0)
        act.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        act.pack_propagate(False)
        # 버튼 묶음을 먼저 배치해 창이 좁아도 주 버튼이 잘리지 않게 한다(안내 문구가 먼저 줄어듦)
        self.act_right = tk.Frame(act, bg=C["surface"])
        self.act_right.pack(side="right", padx=16)
        # 마켓 선택(한국·미국·일본): 상세 화면은 보고 수정할 마켓 전환, 썸네일 화면은 적용할 마켓 체크(여러 개) — 적용 버튼 바로 옆에 둔다
        self.act_market = tk.Frame(act, bg=C["surface"])
        self.act_market.pack(side="right", padx=(0, 8))
        self.act_chips = tk.Frame(self.act_market, bg=C["surface"])
        self.act_info = tk.Label(act, text="", font=F_BODY, bg=C["surface"], fg=C["text2"], anchor="w", justify="left", wraplength=300)
        self.act_info.pack(side="left", padx=24, fill="x", expand=True)

        def _fit_info(e):  # 창이 좁아도 안내 글이 잘리지 않고 줄바꿈되게(3px 이내 변화는 무시해 크기 되먹임을 막는다)
            w = max(e.width - 4, 140)
            if abs(int(float(self.act_info.cget("wraplength"))) - w) > 3:
                self.act_info.config(wraplength=w)
        self.act_info.bind("<Configure>", _fit_info)
        self.btn_sec = ttk.Button(self.act_right, text="", style="Secondary.TButton")
        self.btn_back = ttk.Button(self.act_right, text="이전", style="Secondary.TButton")
        self.btn_pri = ttk.Button(self.act_right, text="", style="Primary.TButton")
        self.progress = ttk.Progressbar(act, length=280)
        self.btn_stop = ttk.Button(act, text="중단", style="Secondary.TButton", command=lambda: self.cancel.set())
        self.act_bar = act

    def _update_nav(self):
        """작업면 맨 위 줄을 지금 화면에 맞게 바꾼다(왼쪽 메뉴를 위로 올림).
        상품 1개: [상품 상세 설명] [썸네일 이미지] 탭(적용 전 입력이 있으면 ●) · 일괄(상세·썸네일): 1·2·3 단계(지금 단계 강조, 지난 단계 ✓)와 대상 개수 · 그 밖: 숨김."""
        prod = self.in_product()
        bulk = self.view == "bulk"
        tbulk = self.view == "thumb" and self.thumb_mode == "bulk"
        self.tabbar.grid_remove()
        self.stepbar.grid_remove()
        if prod:
            self.tabbar.grid()
            cur = "thumb" if self.view == "thumb" else "detail"
            dirty = {"detail": self.is_dirty(), "thumb": bool(self.t_text.get("1.0", "end").strip())}
            for k, name in (("detail", "상품 상세 설명"), ("thumb", "썸네일 이미지")):
                on = k == cur
                self.tab_lbl[k].config(text=name + (" ●" if dirty[k] else ""), bg=C["surface"], fg=C["text"] if on else C["text2"], font=F_BOLD if on else F_BODY)
                self.tab_bar[k].config(bg=C["primary"] if on else C["surface"])
        elif bulk or tbulk:
            self.stepbar.grid()
            if tbulk:
                labels, n = ("매칭표", "이미지 폴더", "확인하고 적용"), self._thumb_step()
                done = {1: self.thumb_map is not None or self.gen_table is not None, 2: bool(self.thumb_rows), 3: False}
                tn = len({no for no, _ in self.thumb_rows})
                info = f"{self.shop['name']} 몰 · " + (f"적용 대상 {tn:,}개" if tn else (f"체크한 {len(self.checked):,}개" if self.checked else "대상 없음"))
            else:
                n = self.step_no
                labels = STEPS
                done = {i: i < n or (n == 4 and i == 3) for i in (1, 2, 3)}
                info = f"대상 {len(self.checked):,}개 · {self.shop['name']} 몰"
            for i, (num, lab) in enumerate(self.step_top, 1):
                on = i == n or (not tbulk and n == 4 and i == 3)
                text = "적용 완료" if (not tbulk and n == 4 and i == 3) else labels[i - 1]
                lab.config(text=text, fg=C["text"] if (on or done[i]) else C["text2"], font=F_BOLD if on else F_BODY)
                num.config(text="✓" if done[i] and not on else str(i), bg=C["primary"] if on else (C["ok_bg"] if done[i] else C["btn2"]),
                           fg="#FFFFFF" if on else (C["ok"] if done[i] else C["text2"]))
            self.step_info.config(text=info)

    def _build_empty(self):
        box = tk.Frame(self.f_empty, bg=C["surface"])
        box.place(relx=0.5, rely=0.4, anchor="center")
        tk.Label(box, text="수정할 상품을 골라 주세요", font=F_H2, bg=C["surface"], fg=C["text"], anchor="w").pack(anchor="w")
        guide = tk.Frame(box, bg=C["surface"])
        guide.pack(anchor="w", pady=(16, 0))
        for i, (head, body) in enumerate((
                ("상품 1개 수정", "왼쪽 목록에서 상품명을 누르면 열려요. 위쪽의 [상품 상세 설명] [썸네일 이미지] 탭으로 할 작업을 골라요."),
                ("여러 상품 일괄 수정", "앞의 체크박스로 상품을 고른 뒤 ‘상세페이지 일괄 수정’이나 ‘썸네일 교체’를 눌러요."),
                ("엑셀로 썸네일 교체", "상품을 체크하지 않아도 돼요. 엑셀(상품번호 · 썸네일 이미지명)과 이미지 폴더를 고르면 엑셀에 적힌 상품만 바뀌어요."),
                ("되돌리기", "적용한 작업은 오른쪽 위 ‘작업 내역·되돌리기’에서 작업 단위로 되돌릴 수 있어요."))):
            tk.Label(guide, text=f"{i + 1}", font=F_BOLD, bg=C["open"], fg=C["primary"], width=2).grid(row=i, column=0, sticky="nw", pady=4)
            tk.Label(guide, text=head, font=F_BOLD, bg=C["surface"], fg=C["text"], anchor="w").grid(row=i, column=1, sticky="nw", padx=(12, 16), pady=4)
            tk.Label(guide, text=body, font=F_BODY, bg=C["surface"], fg=C["text2"], anchor="w").grid(row=i, column=2, sticky="nw", pady=4)
            if head == "엑셀로 썸네일 교체":
                ttk.Button(guide, text="시작하기", style="Link.TButton", command=self.open_thumbs_excel).grid(row=i, column=3, sticky="nw", padx=(12, 0), pady=2)
        # 최근 작업(작업 내역 앞 3건): 적용 결과 배너를 놓쳐도 여기서 다시 찾고 되돌릴 수 있다
        self.recent_box = tk.Frame(box, bg=C["surface"])
        self.recent_box.pack(anchor="w", fill="x", pady=(32, 0))

    def refresh_recent(self):
        f = self.recent_box
        for w in f.winfo_children():
            w.destroy()
        jobs = load_jobs()[:3]
        if not jobs:
            return
        top = tk.Frame(f, bg=C["surface"])
        top.pack(fill="x")
        tk.Label(top, text="최근 작업", font=F_BOLD, bg=C["surface"], fg=C["text"]).pack(side="left")
        ttk.Button(top, text="작업 내역 모두 보기", style="Link.TButton", command=self.open_history).pack(side="right")
        tk.Frame(f, bg=C["line"], height=1).pack(fill="x", pady=(4, 0))
        for j in jobs:
            row = tk.Frame(f, bg=C["surface"])
            row.pack(fill="x")
            tk.Label(row, text=job_time(j), font=F_SMALL, bg=C["surface"], fg=C["text2"], width=12, anchor="w").pack(side="left", pady=6)
            tk.Label(row, text=job_title(j), font=F_BODY, bg=C["surface"], fg=C["text"], anchor="w").pack(side="left", padx=(8, 16))
            tk.Label(row, text=job_result_text(j), font=F_SMALL, bg=C["surface"], fg=job_color(j), anchor="w").pack(side="left")
            tk.Frame(f, bg=C["line"], height=1).pack(fill="x")

    def _build_single(self):
        f = self.f_single
        f.columnconfigure(0, weight=1)
        f.rowconfigure(3, weight=1)
        # 1줄: 상품명(길면 최대 2줄로 줄바꿈) + 상태 뱃지
        head = tk.Frame(f, bg=C["surface"])
        head.grid(row=0, column=0, sticky="ew", padx=24, pady=(20, 0))
        head.columnconfigure(0, weight=1)
        self.flag_seg = self._flag_bar(head)  # ‘수정 화면’ 마켓(한국·미국·일본) 탭: 같은 상품을 그 마켓 화면으로 열어 확인·수정한다(상품 제목 위)
        self.flag_seg.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
        self.s_title = tk.Label(head, text="", font=F_H2, bg=C["surface"], fg=C["text"], anchor="w", justify="left", wraplength=700)
        self.s_title.grid(row=1, column=0, sticky="w")
        self.badge = tk.Label(head, text="", font=F_SMALL, padx=8, pady=2)
        self.badge.grid(row=1, column=1, sticky="ne", padx=(12, 0), pady=(4, 0))
        head.bind("<Configure>", lambda e: self.s_title.config(wraplength=max(e.width - 120, 300)))
        # 2줄: 어느 몰의 어느 상품인지 + 언어 버전 전환(상품명이 길어도 밀려나지 않도록 상품명과 다른 줄에 둔다)
        sub = tk.Frame(f, bg=C["surface"])
        sub.grid(row=1, column=0, sticky="ew", padx=24, pady=(4, 0))
        self.s_sub = tk.Label(sub, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"])
        self.s_sub.pack(side="left")
        ttk.Button(sub, text="쇼핑몰에서 보기 ↗", style="Link.TButton", command=self.open_shop).pack(side="left", padx=8)
        # 3줄: 보기 도구 — 보기 전환(왼쪽) · 코드 보기 옵션(오른쪽)
        tool = tk.Frame(f, bg=C["surface"])
        tool.grid(row=2, column=0, sticky="ew", padx=24, pady=(12, 8))
        seg = tk.Frame(tool, bg=C["btn2"], padx=3, pady=3)
        seg.pack(side="left")
        self.view_mode = tk.StringVar(value="both")
        for val, txt in (("both", "코드 + 화면"), ("code", "코드만"), ("preview", "화면만"), ("diff", "변경 전후 비교")):
            tk.Radiobutton(seg, text=txt, value=val, variable=self.view_mode, indicatoron=False, font=F_SMALL, padx=12, pady=4,
                           **seg_kw(),
                           command=self.apply_view_mode).pack(side="left")
        pretty = ttk.Button(tool, text="태그마다 줄 나누기", style="Link.TButton", command=self.pretty_single)
        pretty.pack(side="right")
        self.pretty_btn = pretty
        Tip(pretty, "화면은 그대로 두고, 코드만 <p>·<img> 같은 태그 앞에서 줄을 나눠 읽기 쉽게 해요")
        self.wrap_var = tk.BooleanVar(value=True)
        self.wrap_chk = tk.Label(tool, text="", font=F_SMALL, bg=C["surface"], fg=C["text"], cursor="hand2", compound="left", padx=4)
        self.wrap_chk.pack(side="right", padx=(0, 16))
        self.wrap_chk.bind("<Button-1>", lambda e: self.toggle_wrap())
        Tip(self.wrap_chk, "끄면 긴 줄이 접히지 않고 가로로 스크롤돼요 (Alt+Z)")
        self.pw = tk.PanedWindow(f, orient="horizontal", sashwidth=8, sashrelief="flat", bd=0, bg=C["surface"], opaqueresize=False)
        self.pw.grid(row=3, column=0, sticky="nsew", padx=24, pady=(0, 24))
        self.single_diff = DiffView(f, empty_text="아직 바꾼 내용이 없어요. ‘코드 + 화면’이나 ‘코드만’에서 코드를 고치면 바뀐 부분이 여기에 표시돼요.")
        self.single_diff.grid(row=3, column=0, sticky="nsew", padx=24, pady=(0, 24))
        self.single_diff.grid_remove()
        self.code_box = tk.Frame(self.pw, bg=C["surface"], highlightthickness=1, highlightbackground=C["border"])
        self.prev_box = tk.Frame(self.pw, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        self.plain_wrap = tk.Frame(self.code_box, bg=C["surface"])
        self.plain_wrap.pack(fill="both", expand=True)
        self.sec_wrap = tk.Frame(self.code_box, bg=C["surface"])  # 옵틱글래스 상품에서만 표시
        self._hl_jobs = {}
        self.editor = tk.Text(self.plain_wrap, wrap="word", undo=True, font=F_CODE, bd=0, padx=12, pady=12, width=40, height=10,
                              bg=C["surface"], fg=C["text"], insertbackground=C["text"], selectbackground=C["open"], selectforeground=C["text"])
        es = ttk.Scrollbar(self.plain_wrap, orient="vertical", command=self.editor.yview)
        self.editor_hs = ttk.Scrollbar(self.plain_wrap, orient="horizontal", command=self.editor.xview)  # 줄바꿈을 끈 경우에만 표시
        self.editor.configure(yscrollcommand=es.set, xscrollcommand=self.editor_hs.set)
        setup_hl_tags(self.editor)
        self.plain_wrap.columnconfigure(0, weight=1)
        self.plain_wrap.rowconfigure(0, weight=1)
        self.editor.grid(row=0, column=0, sticky="nsew")
        es.grid(row=0, column=1, sticky="ns")
        self.editor.bind("<<Modified>>", self.on_modified)
        self.editor.bind("<Control-Return>", lambda e: (self.render_single(), "break")[1])
        self.editor.bind("<FocusIn>", lambda e: self.code_box.config(highlightbackground=C["focus"], highlightthickness=2))
        self.editor.bind("<FocusOut>", lambda e: self.code_box.config(highlightbackground=C["border"], highlightthickness=1))
        self._build_section_panel()
        self.prev_ph = tk.Label(self.prev_box, text="화면을 준비하는 중…", bg=C["surface"], fg=C["text2"], font=F_BODY)
        self.prev_ph.pack(padx=16, pady=16)
        self.pw.bind("<ButtonRelease-1>", lambda e: self.after_idle(self._remember_split))
        self._apply_wrap()
        self.apply_view_mode()

    # ================= 썸네일(상품 이미지) 교체 화면 =================
    def _build_thumb(self):
        """상세페이지 수정 화면과 같은 구성: 제목·상태 뱃지 / 안내 줄 / 보기 전환 / 입력(왼쪽) + 결과 화면(오른쪽) / 하단 액션 바."""
        f = self.f_thumb
        f.columnconfigure(0, weight=1)
        f.rowconfigure(3, weight=1)
        head = tk.Frame(f, bg=C["surface"])
        head.grid(row=0, column=0, sticky="ew", padx=24, pady=(20, 0))
        head.columnconfigure(0, weight=1)
        self.t_flag = self._flag_bar(head)
        self.t_flag.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
        self.t_title = tk.Label(head, text="썸네일(상품 이미지) 교체", font=F_H2, bg=C["surface"], fg=C["text"], anchor="w", justify="left", wraplength=700)
        self.t_title.grid(row=1, column=0, sticky="w")
        head.bind("<Configure>", lambda e: self.t_title.config(wraplength=max(e.width - 120, 300)))
        self.t_badge = tk.Label(head, text="", font=F_SMALL, padx=8, pady=2)
        self.t_badge.grid(row=1, column=1, sticky="ne", padx=(12, 0), pady=(4, 0))
        sub = tk.Frame(f, bg=C["surface"])
        sub.grid(row=1, column=0, sticky="ew", padx=24, pady=(4, 0))
        self.t_sub = tk.Label(sub, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"])
        self.t_sub.pack(side="left")
        self.t_note = tk.Label(sub, text="", font=F_SMALL, bg=C["warn_bg"], fg=C["warn"], padx=8, pady=2)  # 체크한 상품과 실제 적용 대상이 다를 때만 보이는 경고 칩
        self.t_guide_btn = ttk.Button(sub, text="안내 접기 ▲", style="Link.TButton", command=self.toggle_thumb_guide)
        self.t_guide_btn.pack(side="right")
        Tip(self.t_guide_btn, "1·2·3 순서 안내 카드를 접어 미리보기 공간을 넓혀요(적용할 줄이 생기면 자동으로 한 번 접혀요)")
        self.t_mode = tk.StringVar(value="preview")  # 기본은 ‘지금 / 바뀐 후’ 미리보기만. 이미지 주소·경로가 적힌 입력칸은 [입력 내용 보기]로 펼친다
        self.t_edit_btn = ttk.Button(sub, text="입력 내용 보기 ▾", style="Link.TButton", command=self.toggle_thumb_input)
        self.t_edit_btn.pack(side="right", padx=(0, 12))
        Tip(self.t_edit_btn, "새 이미지의 주소·파일 경로가 적힌 입력칸을 펼쳐요. 직접 주소를 붙여 넣거나, ‘#’ 줄(확인 필요)을 고를 때 써요")
        # 진행 순서 안내 카드(번호 순서대로 하면 됨): 상품 1개 탭 / 여러 상품 일괄에 따라 하나만 보인다
        self.t_guides = tk.Frame(f, bg=C["surface"])
        self.t_guides.grid(row=2, column=0, sticky="ew", padx=24, pady=(12, 10))
        self.t_guides.columnconfigure(0, weight=1)
        self.t_guide_prod = tk.Frame(self.t_guides, bg=C["surface"])
        self._step_card(self.t_guide_prod, 0, 1, "새 이미지 고르기", "PC에 있는 새 이미지 파일을 고르세요. 여러 장을 고르면 첫 번째가 썸네일이에요.",
                        "PC에서 이미지 파일 고르기…", self.pick_thumb_files, True)
        self._step_card(self.t_guide_prod, 1, 2, "미리보기 확인", "아래에서 ‘지금’ 썸네일과 ‘바뀐 후’ 썸네일을 비교해 보세요. 이 상품의 이미지 전체가 새 이미지로 바뀌어요.")
        self._step_card(self.t_guide_prod, 2, 3, "쇼핑몰에 적용", "아래 [쇼핑몰에 이미지 적용]을 누르면 바뀌어요. 적용 전 원본은 자동 백업되고 ‘작업 내역·되돌리기’로 되돌릴 수 있어요.")
        self.t_guide_bulk = tk.Frame(self.t_guides, bg=C["surface"])
        self.t_map_desc, self.t_btn_make = self._step_card(self.t_guide_bulk, 0, 1, "매칭표 (권장)", "", "매칭표 갱신…", self.make_thumb_table)
        Tip(self.t_btn_make, "새 차종이 나왔을 때: 갱신한 브랜드 엑셀(‘버전2 내차종찾기 -○○.xlsx’) 폴더를 고르면 그 부분만 읽어 기준 매칭표에 합쳐요(처음이면 새로 만들어요)")
        pk = ttk.Button(self.t_btn_make.master, text="다른 매칭표 선택…", style="Link.TButton", command=self.pick_thumb_map)
        pk.pack(anchor="w", padx=8, pady=(2, 0), after=self.t_btn_make)
        Tip(pk, "기준 엑셀 말고 다른 엑셀(예: 대량 등록 양식에 적은 파일)을 이번에 쓰거나, 그 표를 기준으로 바꿔요")
        tpl = ttk.Button(self.t_btn_make.master, text="엑셀 양식(예시) 받기…", style="Link.TButton", command=self.save_thumb_template)
        tpl.pack(anchor="w", padx=8, pady=(0, 0), after=pk)
        Tip(tpl, "썸네일 기준 엑셀(상품 썸네일 매칭.xlsx)과 같은 구조의 빈 양식을 저장해요. 예시 줄을 보고 상품번호 · 썸네일 이미지명을 적은 뒤 [다른 매칭표 선택…]으로 고르면 돼요")
        _d, b_dir = self._step_card(self.t_guide_bulk, 1, 2, "이미지 선택", "이미지 파일이나 폴더(하위 폴더 포함)를 고르면 체크한 상품의 제목과 이미지 이름을 비교해 자동으로 연결해요. 결과는 아래 미리보기에 나와요.",
                                    "PC 폴더에서 이미지 찾기…", self.find_thumb_images, True)
        b_files = ttk.Button(b_dir.master, text="이미지 파일 고르기…", style="Link.TButton", command=self.find_thumb_files)
        b_files.pack(anchor="w", padx=8, pady=(2, 0), after=b_dir)
        Tip(b_files, "폴더 대신 이미지 파일을 여러 개 골라요(Ctrl·Shift로 여러 개 선택). 파일 이름의 차종(예: ‘3시리즈_7세대…’의 ‘3시리즈’)으로 상품을 찾아요")
        self._step_card(self.t_guide_bulk, 2, 3, "확인하고 적용", "아래 미리보기에서 ‘지금’과 ‘바뀐 후’를 확인하세요. 확인 필요한 항목은 제외돼 있어요([입력 내용 보기]에서 고를 수 있어요). 맞으면 위의 [적용]을 누르세요.")
        self.t_pw = tk.PanedWindow(f, orient="horizontal", sashwidth=8, sashrelief="flat", bd=0, bg=C["surface"], opaqueresize=False)
        self.t_pw.grid(row=3, column=0, sticky="nsew", padx=24, pady=(0, 24))
        self.t_in_box = tk.Frame(self.t_pw, bg=C["surface"], highlightthickness=1, highlightbackground=C["border"])
        self.t_prev_box = tk.Frame(self.t_pw, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        self.t_in_box.rowconfigure(1, weight=1)
        self.t_in_box.columnconfigure(0, weight=1)
        hh = tk.Frame(self.t_in_box, bg=C["surface"])
        hh.grid(row=0, column=0, columnspan=2, sticky="ew", padx=12, pady=(10, 4))
        self.t_hint = tk.Label(hh, justify="left", anchor="w", font=F_SMALL, bg=C["surface"], fg=C["text2"], wraplength=330)
        self.t_hint.pack(side="left", fill="x", expand=True)
        hh.bind("<Configure>", lambda e: self.t_hint.config(wraplength=max(e.width - 90, 200)))
        ttk.Button(hh, text="입력 지우기", style="Link.TButton", command=self.clear_thumb_input).pack(side="right")
        self.t_text = tk.Text(self.t_in_box, wrap="none", undo=True, font=F_CODE, bd=0, padx=12, pady=8, width=40, height=10,
                              bg=C["surface"], fg=C["text"], insertbackground=C["text"], selectbackground=C["open"], selectforeground=C["text"])
        ts = ttk.Scrollbar(self.t_in_box, orient="vertical", command=self.t_text.yview)
        self.t_text.configure(yscrollcommand=ts.set)
        self.t_text.grid(row=1, column=0, sticky="nsew")
        ts.grid(row=1, column=1, sticky="ns")
        self.t_err = tk.Label(self.t_in_box, text="", justify="left", anchor="w", font=F_SMALL, bg=C["surface"], fg=C["err"], wraplength=360)
        self.t_err.grid(row=2, column=0, columnspan=2, sticky="ew", padx=12, pady=(0, 8))
        self.t_text.bind("<<Modified>>", self._on_thumb_modified)
        self.t_text.bind("<FocusIn>", lambda e: self.t_in_box.config(highlightbackground=C["focus"], highlightthickness=2))
        self.t_text.bind("<FocusOut>", lambda e: self.t_in_box.config(highlightbackground=C["border"], highlightthickness=1))
        self.t_prev_ph = tk.Label(self.t_prev_box, text="화면을 준비하는 중…", bg=C["surface"], fg=C["text2"], font=F_BODY)
        self.t_prev_ph.pack(padx=16, pady=16)
        self.apply_thumb_mode()

    def apply_thumb_mode(self):
        for p in (self.t_in_box, self.t_prev_box):
            try:
                self.t_pw.forget(p)
            except tk.TclError:
                pass
        m = self.t_mode.get()
        if m in ("both", "input"):
            self.t_pw.add(self.t_in_box, minsize=240, stretch="always")
        if m in ("both", "preview"):
            self.t_pw.add(self.t_prev_box, minsize=240, stretch="always")
        if m == "both":
            self.after_idle(lambda: self._balance_thumb())

    def _balance_thumb(self, tries=0):
        if self.t_mode.get() != "both":
            return
        w = self.t_pw.winfo_width()
        if w < 200 and tries < 30:
            self.after(30, lambda: self._balance_thumb(tries + 1))
            return
        try:
            self.t_pw.sash_place(0, int(w * 0.42), 0)
        except tk.TclError:
            pass

    def in_product(self):
        """상품 1개를 열어 둔 상태인지(상세페이지 탭이거나 그 상품의 썸네일 탭)."""
        return self.cur_no is not None and (self.view == "single" or (self.view == "thumb" and self.thumb_mode == "product"))

    def thumb_dirty(self):
        """썸네일 입력칸에 입력해 둔 내용이 있는지(다른 상품·화면으로 넘어가면 사라진다)."""
        on = self.view == "thumb" or (self.view == "single" and self.thumb_mode == "product")
        return on and bool(self.t_text.get("1.0", "end").strip())

    def thumb_targets(self):
        if self.thumb_mode == "product":  # 상품 탭: 체크와 상관없이 열어 둔 그 상품만
            return [self.thumb_cur] if self.thumb_cur in self.by_no else []
        if self.thumb_all:  # 엑셀로 썸네일 교체: 체크한 상품은 대상이 아니다(‘상품번호 ⇥ 이미지’ 줄만 적용)
            return []
        sel = set(self.checked) or ({self.thumb_cur} if self.thumb_cur else set())
        return [str(p["no"]) for p in self.products if str(p["no"]) in sel]

    def go_tab(self, key):
        """상품 작업 탭 전환: 각 탭에 입력해 둔 내용(상세 코드 수정, 새 이미지 입력)은 그대로 남는다."""
        if self.busy or not self.in_product():
            return
        if key == "detail":
            if self.view != "single":
                self.show_view("single")
                self.after_idle(self._balance_single)
        else:
            self.open_product_thumbs()

    def open_product_thumbs(self):
        """열어 둔 상품의 썸네일 탭(상세페이지 수정 내용은 건드리지 않는다)."""
        if self.view == "thumb" or self.cur_no is None:
            return
        self.hide_banner()
        self.t_guide_open, self._t_auto = True, False
        if not self.t_markets:
            self.t_markets = {self.shop["id"]}
        self.thumb_mode, self.thumb_cur, self.thumb_all = "product", self.cur_no, False
        self.show_view("thumb")
        self.update_idletasks()
        self._ensure_thumb_view()
        self._thumb_update()
        self.t_text.focus_set()

    def _step_card(self, parent, col, num, title, desc, btn_text=None, cmd=None, primary=False):
        """진행 순서 안내 카드 1장: 번호 + 제목 + 설명 + (있으면) 버튼. 돌려주는 값: (설명 라벨, 버튼)."""
        parent.columnconfigure(col, weight=1, uniform="step")
        card = tk.Frame(parent, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        card.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 8, 0))
        top = tk.Frame(card, bg=C["surface"])
        top.pack(fill="x", padx=12, pady=(10, 0))
        tk.Label(top, text=str(num), font=F_BOLD, bg=C["open"], fg=C["primary"], width=2).pack(side="left")
        tk.Label(top, text=title, font=F_BOLD, bg=C["surface"], fg=C["text"]).pack(side="left", padx=8)
        d = tk.Label(card, text=desc, font=F_SMALL, bg=C["surface"], fg=C["text2"], justify="left", anchor="w", wraplength=240)
        d.pack(fill="x", padx=12, pady=(4, 0))
        def fit(e, d=d):  # 글자 폭을 카드 폭에 맞춘다. 카드 요청 폭이 다시 카드 폭을 바꾸는 되먹임(1px씩 계속 흔들림)을 막으려고 여유를 두고 3px 이내 차이는 무시
            w = max(e.width - 40, 120)
            if abs(int(float(d.cget("wraplength"))) - w) > 3:
                d.config(wraplength=w)
        card.bind("<Configure>", fit)
        b = None
        if btn_text:
            b = ttk.Button(card, text=btn_text, style="Primary.TButton" if primary else "Small.TButton", command=cmd)
            b.pack(anchor="w", padx=12, pady=(8, 0))
            self.t_card_btns = getattr(self, "t_card_btns", []) + [(parent, num, b)]  # 지금 단계의 버튼만 검정(주 버튼)으로 강조하려고 기억해 둔다
        tk.Frame(card, height=10, bg=C["surface"]).pack()
        return d, b

    def toggle_thumb_guide(self):
        self.t_guide_open = not self.t_guide_open
        self._thumb_chrome()

    def _thumb_step(self):
        """썸네일 화면의 지금 단계(1~3). 상품 1개: 입력 전 1 → 입력 후 3. 일괄: 매칭표 없음 1 → 폴더 찾기 전 2 → 적용할 줄이 생기면 3."""
        if self.thumb_rows:
            return 3
        if self.thumb_mode == "product":
            return 1
        return 1 if self.thumb_map is None and self.gen_table is None else 2

    def _thumb_chrome(self):
        """상품 탭이면 그 상품 이름·상품용 순서 안내, 일괄이면 제목·매칭표/폴더 순서 안내를 보여 준다."""
        prod = self.thumb_mode == "product"
        for g_ in (self.t_guide_prod, self.t_guide_bulk):
            g_.grid_remove()
        cur_guide = self.t_guide_prod if prod else self.t_guide_bulk
        if self.t_guide_open:
            self.t_guides.grid()
            cur_guide.grid(row=0, column=0, sticky="ew")
        else:
            self.t_guides.grid_remove()  # 안의 카드만 숨기면 빈 틀이 높이를 그대로 차지하므로 틀째 숨긴다
        self.t_guide_btn.config(text="안내 접기 ▲" if self.t_guide_open else "안내 펼치기 ▼")
        step = self._thumb_step()
        for parent, num, b in getattr(self, "t_card_btns", []):
            if parent is cur_guide:
                b.config(style="Primary.TButton" if num == step else "Small.TButton")  # 한 번에 주 버튼은 하나(지금 할 일)
        if prod:  # 상품 1개 썸네일 탭에서만 ‘수정 화면’ 마켓 탭을 보여 준다(일괄은 헤더의 마켓 전환 사용)
            self.t_flag.grid()
        else:
            self.t_flag.grid_remove()
        p = self.by_no.get(self.thumb_cur) if prod else None
        self.t_title.config(text=p["name"] if p else "썸네일(상품 이미지) 교체")
        self.t_edit_btn.config(text="입력 내용 숨기기 ▴" if self.t_mode.get() == "both" else "입력 내용 보기 ▾")
        self.t_hint.config(text="이미지 주소(URL)나 PC 파일 경로를 한 줄에 하나씩 적어요. 첫 번째가 썸네일이에요." if prod else
                           "연결 결과가 여기에 나와요. 직접 적을 때는 한 줄에 상품 하나: ‘상품번호  이미지 주소(또는 C:\\폴더\\사진.jpg)’. ‘#’ 줄은 적용되지 않아요.")
        tm = self.thumb_map
        self.t_btn_make.config(text="매칭표 갱신…" if TABLE_FILE.exists() else "매칭표 만들기…")
        if tm and tm.get("master"):
            ids = tm["info"]["ids"]
            missing = [p_ for p_ in self.products if "[No." in p_.get("name", "") and str(p_["no"]) not in ids]
            new = sum(1 for p_ in missing if int(p_.get("add_time") or 0) > tm["mtime"])  # 표를 갱신한 뒤에 등록된 상품만 ‘새 상품’으로 센다
            old = len(missing) - new  # 브랜드 엑셀에 원래 없던 기존 상품(표의 5번 시트): 경고하지 않는다
            st_ = tm["info"].get("state") or {}
            by_ = {str(p_["no"]): p_ for p_ in self.products}
            need = sum(1 for no, (stt, bh) in st_.items() if no in by_ and stt not in ("파일명 미지정", "쇼핑몰에 없음") and (not bh or thumb_hash(by_[no]) == bh))
            gone = sum(1 for no, (stt, bh) in st_.items() if no in by_ and stt not in ("파일명 미지정", "쇼핑몰에 없음") and bh and thumb_hash(by_[no]) != bh)
            txt = (f"✓ 기준 매칭표 · 상품 {tm['info']['products']:,}개 · {datetime.fromtimestamp(tm['mtime']):%Y-%m-%d} 갱신\n"
                   + (f"교체 필요 {need:,}개 · 이미 교체됨 {gone:,}개\n" if st_ else "")
                   + (f"표 갱신 뒤 등록된 새 상품 {new:,}개 → [매칭표 갱신…]으로 추가하세요" if new else "표 갱신 뒤 새로 등록된 상품은 없어요")
                   + (f"\n(표에 원래 없던 기존 상품 {old:,}개는 5번 시트 참고)" if old else ""))
            color = C["warn"] if new else C["ok"]
        elif tm:
            txt, color = f"✓ {Path(tm['path']).name}\n이번에만 쓰는 표예요(기준 매칭표 아님). 상품 {tm['info']['products']:,}개", C["ok"]
        elif self.shop["id"] != "KR":
            txt, color = f"기준 매칭표는 한국 몰 전용이에요. {self.shop['name']} 몰은 엑셀(상품번호 · 썸네일 이미지명 열)을 고르거나, 이미지 파일 이름이 상품번호로 시작하면 자동으로 연결해요.", C["text2"]
        elif TABLE_FILE.exists():
            txt, color = "기준 매칭표를 불러오는 중…", C["text2"]
        elif GEN_FILE.exists():
            txt, color = f"썸네일 기준 엑셀({GEN_FILE.name})을 불러오는 중…", C["text2"]
        else:
            txt, color = (f"썸네일 기준 엑셀이 아직 없어요(‘{TABLE_DIR.name}\\{GEN_FILE.name}’). [엑셀 양식(예시) 받기…]로 양식을 받아 상품번호 · 썸네일 이미지명을 적고 "
                          "[다른 매칭표 선택…]으로 고르세요. 없이도 진행은 되지만 정확도가 떨어져요."), C["text2"]
        gt = self.gen_table
        if gt:  # 썸네일 기준 엑셀(세대·연식·이미지명): 매칭표와 함께 쓰거나 매칭표 없이 쓸 수 있다
            line = f"✓ {'썸네일 기준 엑셀(' + GEN_FILE.name + ')' if gt.get('master') else Path(gt['path']).name + '(이번에만)'} · 상품 {len(set(gt['gen']) | {n for v in (gt.get('map') or {}).values() for n in v}):,}개" \
                   + (f" · 이미지명 {gt['n_img']:,}개" if gt.get("n_img") else "")
            if tm:
                txt += "\n" + line
            else:
                txt, color = line + "\n상품 제목(차종) + 세대·연식으로 이미지를 찾아요", C["ok"]
        self.t_map_desc.config(text=txt, fg=color)

    def pick_thumb_files(self):
        """이 상품에 쓸 이미지 파일을 PC에서 골라 입력칸에 한 줄씩 넣는다."""
        if self.busy or self.view != "thumb":
            return
        paths = filedialog.askopenfilenames(title="이미지 파일 선택", filetypes=[("이미지", "*.jpg *.jpeg *.png *.gif *.webp")], parent=self)
        if not paths:
            return
        add = "\n".join(sorted(paths, key=lambda s: natural_key(os.path.basename(s))))
        self.t_text.delete("1.0", "end")  # 다시 고르면 새로 고른 것으로 바뀐다
        self.t_text.insert("1.0", add + "\n")

    def clear_thumb_input(self):
        self.t_text.delete("1.0", "end")

    def toggle_thumb_input(self):
        """이미지 주소·경로 입력칸을 펼치거나 접는다(기본은 접힘: 미리보기만)."""
        self.t_mode.set("both" if self.t_mode.get() == "preview" else "preview")
        self.apply_thumb_mode()
        self.t_edit_btn.config(text="입력 내용 숨기기 ▴" if self.t_mode.get() == "both" else "입력 내용 보기 ▾")

    def open_thumbs(self):
        """썸네일 교체 시작. 상품 1개만 열려 있고 체크한 상품이 없으면 그 상품의 썸네일 탭, 그 밖에는 체크한 상품 일괄."""
        if self.busy:
            return self.show_banner("warn", "다른 작업이 진행 중이에요. 끝난 뒤 다시 시도해 주세요.", auto=5000)
        if not self.products:
            return self.show_banner("warn", "상품 목록을 불러온 뒤에 사용할 수 있어요.", auto=5000)
        if self.view == "single" and self.cur_no and not self.checked:
            return self.open_product_thumbs()
        if self.view == "thumb" and (self.thumb_mode == "bulk" or not self.checked):
            if self.thumb_all and self.checked:  # 엑셀 모드에서 체크한 상품 교체로 바꾼다
                self.thumb_all = False
                self._thumb_update()
            return self.t_text.focus_set()
        self.thumb_all = False
        if self.in_product() and (self.is_dirty() or self.thumb_dirty()) and not self.ask(
                "수정한 내용이 아직 적용되지 않았어요", "체크한 상품의 썸네일 교체로 넘어가면 지금까지 수정·입력한 내용이 사라져요.", ok="버리고 이동", cancel="계속 수정하기", primary_is_ok=False):
            return
        if self.view == "bulk" and self.step_no != 4 and not self.ask(
                "일괄 수정을 하고 있어요", "썸네일 교체로 넘어가면 지금까지 입력한 일괄 수정 내용이 사라져요.", ok="버리고 이동", cancel="계속 수정하기", primary_is_ok=False):
            return
        self.hide_banner()
        self.t_guide_open, self._t_auto = True, False
        self.t_markets = {self.shop["id"]}
        self.thumb_mode = "bulk"
        self.thumb_cur = self.cur_no  # 열려 있던 상품: 체크한 상품이 없을 때의 대상
        self.close_product()
        self._clear_plans()
        self.last_result = None
        self.t_text.delete("1.0", "end")
        self.show_view("thumb")
        self.update_idletasks()
        self._ensure_thumb_view()
        self._thumb_update()
        self.t_text.focus_set()
        if self.thumb_map is None:
            self.load_master_table()  # 저장해 둔 기준 매칭표가 있으면 자동으로 불러온다
        if self.gen_table is None:
            self.load_gen_master()

    def open_thumbs_excel(self):
        """[엑셀로 썸네일 교체]: 상품을 체크하지 않고 썸네일 일괄 화면을 연다. 엑셀(상품번호 · 썸네일 이미지명)의 상품만 대상이 된다.
        체크해 둔 상품이 있어도 무시하고 전체 상품에서 찾는다(체크는 그대로 둔다). 엑셀이 아직 없으면 바로 고르게 한다."""
        if self.busy:
            return self.show_banner("warn", "다른 작업이 진행 중이에요. 끝난 뒤 다시 시도해 주세요.", auto=5000)
        if not self.products:
            return self.show_banner("warn", "상품 목록을 불러온 뒤에 사용할 수 있어요.", auto=5000)
        if not (self.view == "thumb" and self.thumb_mode == "bulk"):
            if self.in_product() and (self.is_dirty() or self.thumb_dirty()) and not self.ask(
                    "수정한 내용이 아직 적용되지 않았어요", "엑셀로 썸네일 교체로 넘어가면 지금까지 수정·입력한 내용이 사라져요.", ok="버리고 이동", cancel="계속 수정하기", primary_is_ok=False):
                return
            if self.view == "bulk" and self.step_no != 4 and not self.ask(
                    "일괄 수정을 하고 있어요", "썸네일 교체로 넘어가면 지금까지 입력한 일괄 수정 내용이 사라져요.", ok="버리고 이동", cancel="계속 수정하기", primary_is_ok=False):
                return
            self.hide_banner()
            self.t_guide_open, self._t_auto = True, False
            self.t_markets = {self.shop["id"]}
            self.thumb_mode, self.thumb_cur = "bulk", None  # 열려 있던 상품도 대상에 넣지 않는다(엑셀이 대상을 정함)
            self.close_product()
            self._clear_plans()
            self.last_result = None
            self.t_text.delete("1.0", "end")
            self.show_view("thumb")
            self.update_idletasks()
            self._ensure_thumb_view()
        self.thumb_all = True
        self._thumb_update()
        if self.thumb_map is None:
            self.load_master_table()
        has_xl = bool((self.gen_table or {}).get("map")) or (self.gen_table is None and GEN_FILE.exists() and self.shop["id"] == "KR")
        if self.gen_table is None and GEN_FILE.exists():
            self.load_gen_master(then=lambda: self._excel_ready_banner())
        if not has_xl:  # 이미지명이 적힌 엑셀이 없으면 바로 고르게 한다
            self.show_banner("ok", "1번에서 엑셀(상품번호 · 썸네일 이미지명 열)을 고르세요. 그다음 2번에서 이미지 폴더를 고르면 돼요. 엑셀이 없으면 [양식 받기]로 예시 파일을 받아 적으세요.",
                             actions=[("양식 받기", self.save_thumb_template)], auto=15000)
            self.after(150, self.pick_thumb_map)
        elif self.gen_table is not None:
            self._excel_ready_banner()

    def _excel_ready_banner(self):
        gt = self.gen_table or {}
        if not self.thumb_all or self.view != "thumb":
            return
        if gt.get("n_img"):
            self.show_banner("ok", f"엑셀 {Path(gt['path']).name if not gt.get('master') else '(썸네일 기준 엑셀)'}의 이미지명 {gt['n_img']:,}개를 쓸게요. "
                             "2번에서 이미지 폴더를 고르면 엑셀에 적힌 상품에 연결돼요. 대량 등록 엑셀을 쓰려면 1번 [다른 매칭표 선택…]",
                             actions=[("양식 받기", self.save_thumb_template)], auto=12000)
        else:
            self.show_banner("warn", "불러온 표에 ‘썸네일 이미지명’ 열이 없어요. 1번 [다른 매칭표 선택…]에서 이미지명을 적은 엑셀을 골라 주세요.",
                             actions=[("양식 받기", self.save_thumb_template)], auto=12000)

    def load_gen_master(self, then=None):
        """썸네일 기준 엑셀(썸네일 매칭 폴더의 상품 썸네일 매칭.xlsx)을 읽어 둔다(한국 몰만)."""
        if self.shop["id"] != "KR" or not GEN_FILE.exists():
            return
        gen, products = self.shop_gen, list(self.products)

        def done(res):
            if gen != self.shop_gen:
                return
            gens, (imap, n_img) = res
            self.gen_table = {"path": str(GEN_FILE), "gen": gens, "map": imap, "n_img": n_img, "master": True}
            self._thumb_update() if self.view == "thumb" else self._thumb_chrome()
            if then:
                then()

        self.spawn(lambda: (load_gen_table(GEN_FILE), load_image_names(GEN_FILE, products)), done,
                   lambda e: self.show_banner("err", f"썸네일 기준 엑셀을 읽지 못했어요: {e}"))

    def load_master_table(self, then=None):
        """저장해 둔 기준 매칭표를 읽어 둔다(한국 몰만). 썸네일 일괄 화면을 열 때, 그리고 갱신한 뒤에 부른다."""
        if self.shop["id"] != "KR" or not TABLE_FILE.exists():
            return
        products, gen, mt = list(self.products), self.shop_gen, TABLE_FILE.stat().st_mtime

        def done(r):
            if gen != self.shop_gen:
                return
            tmap, info = r
            self.thumb_map = {"path": str(TABLE_FILE), "map": tmap, "info": info, "master": True, "mtime": mt}
            self._thumb_chrome()
            if then:
                then()

        self.spawn(lambda: load_thumb_map(TABLE_FILE, products), done, lambda e: self.show_banner("err", f"기준 매칭표를 읽지 못했어요: {e}"))

    def pick_thumb_map(self):
        """다른 매칭표(엑셀)를 불러온다: 아임웹 ID ↔ 썸네일 파일명. 기준 매칭표로 저장할 수도 있다."""
        if self.busy or self.view != "thumb":
            return
        path = filedialog.askopenfilename(title="매칭표(엑셀) 선택", filetypes=[("엑셀 파일", "*.xlsx")], parent=self)
        if not path:
            return
        products = list(self.products)
        self.t_err.config(text="매칭표를 읽는 중…", fg=C["text2"])

        def done(res):
            self.t_err.config(fg=C["err"], text="")
            tmap, info, gens, (imap, n_img) = res
            if not tmap and (gens or imap):  # ‘상품번호 · 상품명 · 세대 · 연식 [· 썸네일 이미지명]’ 표
                return self._use_gen_table(path, gens, imap, n_img)
            if not tmap:
                return self.show_banner("warn", "이 엑셀에서 ‘아임웹 ID’와 ‘썸네일 파일명 (N열)’(또는 ‘수정할 파일명 (추천)’) 열이나 ‘상품번호’와 ‘세대’·‘썸네일 이미지명’ 열을 찾지 못했어요.", auto=10000)
            extra = f" 쇼핑몰에 없는 상품번호 {len(info['absent']):,}개는 건너뛰었어요({', '.join(info['absent'][:5])}{'…' if len(info['absent']) > 5 else ''})." if info["absent"] else ""
            if Path(path).resolve() != TABLE_FILE.resolve() and self.shop["id"] == "KR" and self.ask(
                    "이 표를 기준 매칭표로 저장할까요?",
                    f"{Path(path).name} (상품 {info['products']:,}개)\n\n기준 매칭표는 프로그램 폴더의 ‘썸네일 매칭’ 폴더에 보관되고, 다음부터 썸네일 화면을 열면 자동으로 불러와요. "
                    "새 차종이 나오면 [매칭표 갱신…]으로 추가분만 합쳐요." + ("\n현재 기준 표가 있으면 ‘이전판’ 폴더에 보관해요." if TABLE_FILE.exists() else ""),
                    ok="기준으로 저장", cancel="이번만 사용"):
                try:
                    TABLE_DIR.mkdir(parents=True, exist_ok=True)
                    backup_master_table()
                    shutil.copy2(path, TABLE_FILE)
                except OSError as e:
                    return self.show_banner("err", f"기준 매칭표로 저장하지 못했어요(엑셀에서 열려 있으면 닫고 다시 시도하세요): {e}")
                self.load_master_table(then=lambda: self.show_banner("ok", f"기준 매칭표로 저장했어요 · 상품 {info['products']:,}개.{extra} 다음은 2번 [PC 폴더에서 이미지 찾기]예요.", auto=15000))
                return
            self.thumb_map = {"path": path, "map": tmap, "info": info}
            self._thumb_chrome()
            self.show_banner("ok", f"매칭표 {Path(path).name}을 이번에만 사용해요: 상품 {info['products']:,}개 · 썸네일 파일 {info['files']:,}개.{extra} 다음은 2번 [PC 폴더에서 이미지 찾기]예요.", auto=15000)

        self.spawn(lambda: (*load_thumb_map(path, products), load_gen_table(path), load_image_names(path, products)), done,
                   lambda e: (self.t_err.config(text="", fg=C["err"]), self.show_banner("err", e)))

    def _use_gen_table(self, path, gens, imap=None, n_img=0):
        """썸네일 엑셀(상품번호 · 세대 · 연식 · 썸네일 이미지명)을 쓴다. 한국 몰이면 썸네일 기준 엑셀로 둘지 묻는다(다음부터 자동으로 불러옴).
        기준 엑셀이 이미 있으면 기본 선택은 ‘이번만 사용’ — 대량 등록용 엑셀(새 상품 몇 개)로 기준(전체 상품)을 덮어쓰지 않도록."""
        by_no = {str(p["no"]) for p in self.products}
        n_in = len({no for no in gens if no in by_no} | {n for v in (imap or {}).values() for n in v})
        msg = f"엑셀 {Path(path).name} · 상품 {n_in:,}개"
        if n_img:
            msg += f" · 이미지명이 적힌 상품 {n_img:,}개. 2번에서 이미지를 고르면 엑셀의 이미지명과 같은 파일을 그 상품에 바로 연결하고, 나머지는 상품 제목(차종)과 세대·연식으로 찾아요."
        else:
            msg += ". 2번에서 이미지를 고르면 상품 제목(차종)과 세대·연식을 함께 비교해 연결해요."
        ask_master = False
        if Path(path).resolve() != GEN_FILE.resolve() and self.shop["id"] == "KR":
            if GEN_FILE.exists():
                cur = self.gen_table if (self.gen_table or {}).get("master") else None
                cur_n = f" (상품 {len(set(cur['gen']) | {n for v in (cur.get('map') or {}).values() for n in v}):,}개)" if cur else ""
                ask_master = self.ask(
                    "썸네일 기준 엑셀을 이 파일로 바꿀까요?",
                    f"지금 기준: {TABLE_DIR.name}\\{GEN_FILE.name}{cur_n}\n고른 파일: {Path(path).name} (상품 {n_in:,}개)\n\n"
                    "새 상품 몇 개를 적은 대량 등록 엑셀이면 [이번만 사용]을 고르세요(기준 엑셀은 그대로).\n"
                    "[기준으로 바꾸기]를 고르면 지금 기준 엑셀은 ‘이전판’ 폴더에 보관하고, 고른 파일이 새 기준이 돼요.",
                    ok="기준으로 바꾸기", cancel="이번만 사용", primary_is_ok=False)
            else:
                ask_master = self.ask(
                    "이 파일을 썸네일 기준 엑셀로 저장할까요?",
                    f"{Path(path).name} (상품 {n_in:,}개)\n\n프로그램 폴더의 ‘{TABLE_DIR.name}\\{GEN_FILE.name}’로 저장되고, 다음부터 썸네일 화면을 열면 자동으로 불러와요.",
                    ok="기준으로 저장", cancel="이번만 사용")
        if ask_master:
            try:
                TABLE_DIR.mkdir(parents=True, exist_ok=True)
                if GEN_FILE.exists():
                    TABLE_OLD.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(GEN_FILE, TABLE_OLD / f"{GEN_FILE.stem}_{datetime.fromtimestamp(GEN_FILE.stat().st_mtime):%Y%m%d_%H%M%S}.xlsx")
                shutil.copy2(path, GEN_FILE)
            except OSError as e:
                return self.show_banner("err", f"썸네일 기준 엑셀로 저장하지 못했어요(엑셀에서 열려 있으면 닫고 다시 시도하세요): {e}")
            self.gen_table = {"path": str(GEN_FILE), "gen": gens, "map": imap or {}, "n_img": n_img, "master": True}
            msg = "기준 " + msg
        else:
            self.gen_table = {"path": path, "gen": gens, "map": imap or {}, "n_img": n_img, "master": False}
        self._thumb_update() if self.view == "thumb" else self._thumb_chrome()
        self.show_banner("ok", msg, auto=12000)

    def save_thumb_template(self):
        """썸네일 대량 등록 양식(예시 파일)을 저장한다 — 썸네일 기준 엑셀과 같은 열(상품번호 · 상품명 · 세대 · 연식 · 썸네일 이미지명)."""
        start = TABLE_DIR if TABLE_DIR.exists() else ROOT
        path = filedialog.asksaveasfilename(title="썸네일 대량 등록 양식 저장", initialdir=str(start), initialfile="상품 썸네일 매칭_대량등록양식.xlsx",
                                            defaultextension=".xlsx", filetypes=[("엑셀 파일", "*.xlsx")], parent=self)
        if not path:
            return
        if Path(path).resolve() == GEN_FILE.resolve():
            return self.show_banner("warn", f"썸네일 기준 엑셀({GEN_FILE.name})과 같은 이름이라 덮어쓸 수 없어요. 다른 이름으로 저장해 주세요.", auto=10000)
        try:
            write_thumb_template(path)
        except OSError as e:
            return self.show_banner("err", f"양식을 저장하지 못했어요(같은 파일이 엑셀에서 열려 있으면 닫고 다시 시도하세요): {e}")
        self.show_banner("ok", f"양식을 저장했어요 · {Path(path).name}. 회색 ‘예시)’ 줄을 보고 상품번호 · 썸네일 이미지명을 적은 뒤 1번 [다른 매칭표 선택…]으로 고르세요.",
                         actions=[("파일 열기", lambda: os.startfile(path)), ("폴더 열기", lambda: os.startfile(str(Path(path).parent)))], auto=20000)

    def make_thumb_table(self):
        """기준 매칭표 만들기/갱신. 갱신할 브랜드 엑셀 폴더를 고르면 그 브랜드 부분만 새로 읽어 합치고, 바뀐 내용(추가·변경·삭제)을 확인한 뒤 반영한다.
        쇼핑몰은 읽기만 한다. 갱신 전 표는 ‘매칭표/이전판’에 보관하고 변경 내역은 표의 6번 시트에 쌓는다."""
        if self.busy or self.view != "thumb":
            return
        if self.shop["id"] != "KR":
            return self.show_banner("warn", "매칭표는 한국 몰 상품 기준이에요. 위에서 ‘한국’ 몰로 바꾼 뒤 만들어 주세요.", auto=8000)
        exists = TABLE_FILE.exists()
        if not self.ask("매칭표를 갱신할까요?" if exists else "기준 매칭표를 만들까요?",
                        ("새 차종을 추가했을 때 쓰는 기능이에요. 갱신한 브랜드 엑셀(‘버전2 내차종찾기 -○○.xlsx’)이 들어 있는 폴더를 고르면, 그 브랜드 부분만 새로 읽어 기준 표에 합쳐요. "
                         "고르지 않은 브랜드는 그대로 두고, 갱신 전 표는 ‘썸네일 매칭\\이전판’에 자동으로 보관해요. 쇼핑몰은 바꾸지 않아요.") if exists else
                        ("브랜드별 상품등록 엑셀(‘버전2 내차종찾기 -○○.xlsx’) 전체가 들어 있는 폴더를 고르면, 각 줄(상품명·대표 이미지 파일명)을 한국 몰 상품번호와 연결해 기준 매칭표를 만들어요. "
                         "한 번 만들어 두면 다음부터는 자동으로 불러오고, 새 차종은 추가분만 갱신하면 돼요. 쇼핑몰은 바꾸지 않아요."),
                        ok="폴더 고르기", cancel="취소"):
            return
        last = getattr(self, "_table_dir", None)
        d = filedialog.askdirectory(title="브랜드 엑셀 파일이 들어 있는 폴더 선택", mustexist=True, parent=self, **({"initialdir": last} if last else {}))
        if not d:
            return
        self._table_dir = d
        qfile = None
        if self.ask("쇼핑몰 내보내기 엑셀도 읽을까요? (선택)",
                    "아임웹에서 내려받은 ‘상품_전체_…_KR.xlsx’를 고르면 Q열(대표이미지URL)의 이미지 정보를 표에 함께 기록해요(‘Q열 해시’, ‘등록 방식’ 열). "
                    "건너뛰어도 매칭에는 영향이 없어요.", ok="파일 고르기", cancel="건너뛰기", primary_is_ok=False):
            qfile = filedialog.askopenfilename(title="쇼핑몰 내보내기 엑셀 선택", filetypes=[("엑셀 파일", "*.xlsx")], parent=self,
                                               **({"initialdir": str(Path(d).parent)} if d else {})) or None
        products, gen = list(self.products), self.shop_gen
        self.t_err.config(text="브랜드 엑셀을 읽어 상품번호와 연결하는 중…", fg=C["text2"])

        def work():
            new, n_files = scan_brand_excels(d, products)
            old, hist, base, qold = read_table_rows(TABLE_FILE) if exists else ([], [], {}, {})
            merged, ev = merge_table_rows(old, new, {r[0] for r in new})
            if qfile:
                qold = {**qold, **q_hashes(qfile)}  # 새로 읽은 값이 이전 값을 덮어쓴다
            return {"new": new, "n_files": n_files, "old": old, "hist": hist, "base": base, "qold": qold, "merged": merged, "ev": ev}

        def done(res):
            self.t_err.config(fg=C["err"], text="")
            if gen != self.shop_gen or self.view != "thumb":
                return
            ev, new = res["ev"], res["new"]
            cnt = collections.Counter(e[0] for e in ev)
            if exists and not ev and qfile:  # 상품은 그대로이고 내보내기 엑셀(Q열)만 새로 기록하는 경우
                sample, body = "", f"브랜드 엑셀({res['n_files']}개)은 기준 표와 같아요. 선택한 내보내기 엑셀의 Q열 정보만 표에 새로 기록해요.\n\n"
            elif exists and not ev:
                return self.show_banner("ok", f"바뀐 내용이 없어요. 읽은 엑셀 {res['n_files']}개({len({r[0] for r in new})}개 브랜드, {len(new):,}줄)가 기준 표와 같아요.", auto=10000)
            if not (exists and not ev and qfile):
                sample = "\n".join(f"· {e[0]} {e[1]} {clip(e[2], 34)}" + (f" ← {clip(e[3], 24)}" if e[0] == "변경" else "") for e in ev[:6]) + (f"\n· … 외 {len(ev) - 6:,}건" if len(ev) > 6 else "")
                body = (f"읽은 엑셀 {res['n_files']}개 · {len(new):,}줄\n\n추가(새 상품) {cnt['추가']:,}개 · 썸네일 이름 변경 {cnt['변경']:,}개 · 엑셀에서 사라짐 {cnt['삭제']:,}개\n\n{sample}\n\n"
                    if exists else f"읽은 엑셀 {res['n_files']}개 · {len(new):,}줄 → 상품 {len({r[2] for r in new if r[2]}):,}개를 표로 만들어요.\n\n")
            if not self.ask("이 내용으로 기준 매칭표에 반영할까요?", body + ("반영 전 표는 ‘썸네일 매칭\\이전판’에 자동 보관하고, 바뀐 내용은 표의 6번 시트(갱신이력)에 남겨요." if exists else "저장 위치: 프로그램 폴더의 ‘매칭표\\썸네일_매칭표.xlsx’"),
                            ok="표에 반영" if exists else "표 만들기", cancel="취소"):
                return
            stamp = f"{datetime.now():%Y-%m-%d %H:%M}"
            first = [(stamp, "최초 생성", "", f"상품 {len({r[2] for r in new if r[2]}):,}개 · 엑셀 {len(new):,}줄", "", "", "")]  # 처음 만들 때는 줄마다 ‘추가’를 남기지 않고 한 줄로
            out = assemble_table(res["merged"], self.products, res["hist"] + ([(stamp, *e) for e in ev] if exists else first), res["base"], res["qold"])
            try:
                save_master_table(out["sheets"])
            except OSError as e:
                return self.show_banner("err", f"매칭표를 저장하지 못했어요(엑셀에서 같은 파일이 열려 있으면 닫고 다시 시도하세요): {e}")
            self.log(f"기준 매칭표 {'갱신' if exists else '생성'}: 추가 {cnt['추가']} · 변경 {cnt['변경']} · 삭제 {cnt['삭제']}")
            st = out["stats"]["status"]
            need = " · ".join(f"{k} {v:,}" for k, v in st.items() if k != "정상")

            def shown():
                self.show_banner("warn" if (need or out["stats"]["only_shop"]) else "ok",
                                 f"기준 매칭표를 {'갱신' if exists else '만들'}었어요 · 추가 {cnt['추가']:,} · 변경 {cnt['변경']:,} · 삭제 {cnt['삭제']:,} (표 전체: 정상 {st.get('정상', 0):,}" + (f" · {need}" if need else "")
                                 + f"). 확인할 목록은 표의 2번 시트에 있어요. 다음은 2번 [PC 폴더에서 이미지 찾기]예요.",
                                 actions=[("표 열기", lambda: os.startfile(str(TABLE_FILE))), ("이전판 폴더", lambda: os.startfile(str(TABLE_OLD if TABLE_OLD.exists() else TABLE_DIR)))])

            self.load_master_table(then=shown)

        self.spawn(work, done, lambda e: (self.t_err.config(text="", fg=C["err"]), self.show_banner("err", e)))

    def find_thumb_images(self):
        """PC 폴더를 골라 그 안의 이미지를 상품에 자동 연결한다(결과는 입력칸에 글로 채워지므로 확인·수정한 뒤 적용)."""
        if self.busy or self.view != "thumb":
            return
        if self.thumb_dirty() and not self.ask("입력한 내용을 바꿀까요?", "폴더에서 찾은 결과로 입력칸이 새로 채워져요.", ok="바꾸기", cancel="취소", primary_is_ok=False):
            return
        d = filedialog.askdirectory(title="이미지가 들어 있는 폴더 선택", mustexist=True, parent=self)
        if d:
            self._run_image_match(d, None)

    def find_thumb_files(self):
        """이미지 파일을 여러 개 골라 체크한 상품에 자동 연결한다(상품 제목의 차종 ↔ 파일 이름)."""
        if self.busy or self.view != "thumb":
            return
        if self.thumb_dirty() and not self.ask("입력한 내용을 바꿀까요?", "고른 파일로 찾은 결과로 입력칸이 새로 채워져요.", ok="바꾸기", cancel="취소", primary_is_ok=False):
            return
        paths = filedialog.askopenfilenames(title="이미지 파일 선택 (여러 개 가능)", filetypes=[("이미지", "*.jpg *.jpeg *.png *.gif *.webp")], parent=self)
        if paths:
            self._run_image_match(os.path.dirname(paths[0]), list(paths))

    def _run_image_match(self, d, files):
        """폴더(files=None) 또는 고른 파일들을 상품에 연결해 입력칸을 채운다.
        상품을 체크했으면 그 상품들 안에서만 찾는다(카테고리로 선택 → 같은 이름 후보가 줄어 정확해짐). 체크가 없으면 전체 상품."""
        checked = set(self.checked) if self.thumb_mode == "bulk" and not self.thumb_all else set()
        xl_nos = {n for nos in ((self.gen_table or {}).get("map") or {}).values() for n in nos} if self.thumb_all else set()
        if xl_nos:  # 엑셀로 썸네일 교체: 엑셀에 이미지명이 적힌 상품만 대상(체크와 상관없음)
            checked = xl_nos
        products = [p for p in self.products if str(p["no"]) in checked] if checked else list(self.products)
        stop = {k["name"] for t in self.cat_tree for k in (t.get("list") or [])}  # 하위 카테고리 이름(BMW·현대 …)은 브랜드라 차종 비교에서 뺀다
        what = f"고른 이미지 {len(files):,}개" if files is not None else "폴더의 이미지"
        scope = (f"엑셀의 상품 {len(products):,}개" if xl_nos else f"체크한 상품 {len(products):,}개") if checked else "전체 상품"
        self.t_err.config(text=f"{what}를 {scope}와 연결하는 중…", fg=C["text2"])

        def done(res):
            self.t_err.config(text="", fg=C["err"])
            if self.view != "thumb":
                return
            sure, maybe, nomatch, n_files, missing, groups = res
            if not n_files:
                return self.show_banner("warn", "이미지 파일(jpg·png·gif·webp)을 찾지 못했어요.", auto=8000)
            label = f"폴더 {d}" if files is None else f"고른 파일 {n_files:,}개 ({d})"
            self.t_text.delete("1.0", "end")
            self.t_text.insert("1.0", format_matches(label, products, sure, maybe, nomatch, n_files, missing, groups))
            self._thumb_update()
            n_grp = sum(len(fs) for _k, _n, fs in groups)
            tail = f" 매칭표에는 있지만 파일이 없는 상품 {len(missing):,}개." if missing else ""
            grp = f" 이름이 같은 상품이 여러 개라 고르기가 필요한 이미지 {n_grp:,}개," if groups else ""
            unmatched = len(checked - set(sure)) if checked else 0
            self.show_banner("ok" if sure and not (maybe or nomatch or missing or groups) else "warn",
                             f"{scope} 기준 · 이미지 {n_files:,}개 중 상품 {len(sure):,}개에 연결했어요.{grp} 확인 필요 {len(maybe):,}건, 연결 못 함 {len(nomatch):,}개는 적용에서 제외했어요"
                             + (f"({'엑셀' if xl_nos else '체크한'} 상품 중 이미지가 정해지지 않은 상품 {unmatched:,}개)" if unmatched else "")
                             + f". 위의 [입력 내용 보기]에서 확인할 수 있어요.{tail}", auto=15000)

        tmap = merge_thumb_maps((self.thumb_map or {}).get("map"), (self.gen_table or {}).get("map"))  # 세대·연식표의 ‘썸네일 이미지명’ 열이 있으면 그 상품은 그 파일명으로
        gens = (self.gen_table or {}).get("gen")
        self.spawn(lambda: match_images(d, products, thumb_map=tmap, files=files, stop_words=stop, gens=gens), done,
                   lambda e: (self.t_err.config(text="", fg=C["err"]), self.show_banner("err", e)))

    def close_thumbs(self):
        self.thumb_rows = []
        self.show_view("empty")

    def _ensure_thumb_view(self):
        if self.t_view is None and ensure_web():
            self.t_prev_ph.destroy()
            self.t_view = HtmlFrame(self.t_prev_box, messages_enabled=False)
            self.t_view.pack(fill="both", expand=True)

    def _on_thumb_modified(self, _e=None):
        if not self.t_text.edit_modified():
            return
        self.t_text.edit_modified(False)
        if self._t_job:
            self.after_cancel(self._t_job)
        self._t_job = self.after(350, self._thumb_update)  # 입력이 0.35초 멈추면 결과 화면 자동 갱신

    def _set_t_badge(self, kind):
        txt, fg, bg = {"empty": ("입력 전", C["text2"], C["bg"]), "ready": ("적용 전", C["warn"], C["warn_bg"]),
                       "error": ("확인 필요", C["err"], C["err_bg"])}[kind]
        self.t_badge.config(text=txt, fg=fg, bg=bg)

    def _thumb_update(self):
        self._t_job = None
        if self.view != "thumb":
            return
        targets = self.thumb_targets()
        text = self.t_text.get("1.0", "end")
        rows, errors = parse_thumb_input(text, targets, self.by_no) if text.strip() else ([], [])
        self.thumb_rows = [] if errors else rows
        self._t_errors = errors
        if self.thumb_rows and not self._t_auto:  # 적용할 줄이 처음 생기면(1·2단계를 마쳤으면) 안내 카드를 한 번 접어 미리보기를 넓힌다
            self._t_auto, self.t_guide_open = True, False
        elif not self.thumb_rows:
            self._t_auto = False
        self.t_err.config(text="⚠ " + "\n⚠ ".join(errors[:4]) + (f"\n… 외 {len(errors) - 4}건" if len(errors) > 4 else "") if errors else "")
        self._thumb_chrome()
        if self.thumb_mode == "product":
            self.t_sub.config(text=f"{self.shop['name']} 몰 · 상품 {self.thumb_cur} · 이 상품의 이미지 전체가 새 이미지로 바뀌어요")
        else:
            src = "체크한 상품" if self.checked else ("열려 있던 상품" if targets else "")
            applied = {no for no, _ in self.thumb_rows}
            if self.thumb_all:  # 엑셀로 썸네일 교체: 체크와 상관없이 엑셀·입력한 상품번호가 대상
                n_xl = (self.gen_table or {}).get("n_img") or 0
                self.t_sub.config(text=f"{self.shop['name']} 몰 · 엑셀로 썸네일 교체 · " + (f"적용 대상 {len(applied):,}개 (엑셀 기준)" if self.thumb_rows else
                                  f"엑셀의 상품 {n_xl:,}개 · 2번에서 이미지 폴더를 고르세요" if n_xl else "1번에서 이미지명이 적힌 엑셀을 고르세요"))
            elif self.thumb_rows and applied != set(targets):  # 입력한 ‘상품번호 ⇥ 이미지’ 줄(폴더 찾기 결과 포함)이 대상을 정한다 — 체크와 다를 수 있음
                self.t_sub.config(text=f"{self.shop['name']} 몰 · 적용 대상 {len(applied):,}개 (입력한 상품번호 기준)")
            else:
                self.t_sub.config(text=f"{self.shop['name']} 몰 · " + (f"대상 {len(targets):,}개 ({src})" if targets else "대상: 체크한 상품 없음 — ‘상품번호  주소’ 줄로 직접 지정할 수 있어요"))
        extra = applied - set(targets) if self.thumb_mode != "product" and self.checked and self.thumb_rows and not self.thumb_all else set()
        if extra:
            self.t_note.config(text=f"⚠ 체크한 {len(self.checked):,}개 밖의 {len(extra):,}개 상품도 적용돼요")
            self.t_note.pack(side="left", padx=(12, 0))
        else:
            self.t_note.pack_forget()
        self.update_count()  # 목록 아래 버튼의 ‘대상 N개’도 실제 적용 개수로 맞춘다
        self._set_t_badge("error" if errors else "ready" if self.thumb_rows else "empty")
        self._draw_thumb(targets)
        self.refresh_actions()

    def _draw_thumb(self, targets):
        """‘지금 썸네일 → 바뀐 후 썸네일’만 보여 준다(이미지 주소는 보이지 않는다). 상품 1개는 크게, 여러 상품은 카드 목록."""
        if self.t_view is None:
            return
        prod = self.thumb_mode == "product"
        w = 240 if prod else 150
        src = lambda u: html.escape(u if is_url(u) else Path(u).as_uri())

        def imgs(urls):
            if not urls:
                return f"<div style='color:{C['text2']};padding:20px 0'>(이미지 없음)</div>"
            big = f"<img src='{src(urls[0])}' style='width:{w}px;height:auto;border:1px solid {C['line']}'>"
            small = "".join(f"<img src='{src(u)}' style='width:{48 if not prod else 64}px;height:auto;margin:4px 4px 0 0'>" for u in urls[1:8])
            more = f" <span style='color:{C['text2']}'>외 {len(urls) - 8}장</span>" if len(urls) > 8 else ""
            return big + "<br>" + small + more

        rows = self.thumb_rows or [(no, None) for no in targets]
        text = self.t_text.get("1.0", "end")
        maybe = len(re.findall(r"(?m)^#\s*\d+\t", text))  # 폴더 찾기에서 ‘확인 필요’로 꺼 둔 줄
        head = ("‘지금’ 썸네일과 ‘바뀐 후’ 썸네일이에요. 첫 번째 이미지가 썸네일이 돼요." if self.thumb_rows else
                "지금 썸네일이에요. 새 이미지를 고르면 바뀐 모습이 오른쪽에 나와요." if rows else
                "상품을 체크하거나 폴더에서 이미지를 찾으면 바뀔 모습이 여기에 나와요.")
        out = [f"<body style='font-family:Malgun Gothic,sans-serif;margin:12px;color:{C['text']};background:{C['surface']}'>"]
        errs = getattr(self, "_t_errors", [])
        if errs:  # 입력칸이 접혀 있어도 문제는 바로 보이게
            out.append(f"<div style='border:1px solid {C['err']};background:{C['err_bg']};color:{C['err']};padding:8px 10px;margin-bottom:10px;font-size:13px'>"
                       + "<br>".join("⚠ " + html.escape(e) for e in errs[:4]) + (f"<br>… 외 {len(errs) - 4}건" if len(errs) > 4 else "") + "</div>")
        out.append(f"<div style='color:{C['text2']};font-size:13px;margin-bottom:10px'>{html.escape(head)}</div>")
        if maybe:
            out.append(f"<div style='border:1px solid {C['warn']};background:{C['warn_bg']};color:{C['warn']};padding:8px 10px;margin-bottom:10px;font-size:13px'>"
                       f"확인 필요 {maybe:,}건은 아직 제외돼 있어요. 위의 [입력 내용 보기]에서 맞는 줄의 맨 앞 ‘# ’를 지우면 포함돼요.</div>")
        for no, new in rows[:MAX_PREVIEW]:
            p = self.by_no[no]
            now = img_urls(p)
            title = "" if prod else f"<div style='font-weight:bold;margin-bottom:8px'>{html.escape(no)} · {html.escape(str(p.get('name', '')))}</div>"
            if new is not None:
                after = f"<div style='color:{C['ok']};font-size:12px;font-weight:bold;margin-bottom:4px'>바뀐 후 ({len(new)}장)</div>{imgs(new)}"
            else:
                after = (f"<div style='color:{C['text2']};font-size:12px;margin-bottom:4px'>바뀐 후</div>"
                         f"<div style='width:{w}px;height:{int(w * 0.75)}px;border:1px dashed {C['border']};color:{C['text2']};text-align:center;padding-top:{int(w * 0.3)}px;font-size:13px'>새 이미지를 고르면<br>여기에 보여요</div>")
            out.append(f"<div style='border:1px solid {C['line']};padding:10px;margin-bottom:12px'>{title}"
                       f"<table><tr><td valign='top'><div style='color:{C['text2']};font-size:12px;margin-bottom:4px'>지금</div>{imgs(now)}</td>"
                       f"<td valign='middle' style='padding:0 24px;font-size:22px;color:{C['text2']}'>→</td>"
                       f"<td valign='top'>{after}</td></tr></table></div>")
        if len(rows) > MAX_PREVIEW:
            out.append(f"<div style='color:{C['text2']}'>… 그 밖의 {len(rows) - MAX_PREVIEW:,}개 상품은 미리보기를 생략했어요.</div>")
        out.append("</body>")
        self.t_view.load_html("".join(out))

    def toggle_wrap(self):
        self.wrap_var.set(not self.wrap_var.get())
        self._apply_wrap()

    def _apply_wrap(self):
        on = self.wrap_var.get()
        self.wrap_chk.config(image=self.img_on if on else self.img_off, text=" 긴 줄 자동 줄바꿈")
        self.editor.config(wrap="word" if on else "none")  # 영역별 카드(옵틱글래스)는 높이를 내용에 맞추므로 항상 줄바꿈
        if on:
            self.editor_hs.grid_remove()
        else:
            self.editor_hs.grid(row=1, column=0, sticky="ew")

    def toggle_list(self):
        """상품 목록을 32px 막대로 접거나 다시 펼친다. 접어도 검색·선택 상태는 그대로 남는다."""
        panes = [str(p) for p in self.main_pw.panes()]
        ws = self.ws
        if not self.list_collapsed:
            self.main_pw.forget(self.left_panel)
            self.main_pw.add(self.rail, before=ws, width=32, minsize=32, stretch="never")
            self.list_collapsed = True
        else:
            if str(self.rail) in panes:
                self.main_pw.forget(self.rail)
            self.main_pw.add(self.left_panel, before=ws, width=LEFT_W, minsize=340, stretch="never")
            self.list_collapsed = False
            if self.cur_no and self.tree.exists(self.cur_no):
                self.tree.see(self.cur_no)
        self.update_count()
        if self.view == "single" and self.view_mode.get() == "both":
            self.after(60, self._balance_single)

    def _build_section_panel(self):
        """옵틱글래스 전용: 영역(A~D)별 코드 카드 + 영역 체크 칩. 체크한 영역은 미리보기에도 같은 색으로 표시."""
        w = self.sec_wrap
        w.columnconfigure(0, weight=1)
        w.rowconfigure(2, weight=1)
        top = tk.Frame(w, bg=C["surface"])
        top.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 0))
        tk.Label(top, text="영역별 코드", font=F_BOLD, bg=C["surface"], fg=C["text"]).pack(side="left")
        ttk.Button(top, text="모두 숨기기", style="Link.TButton", command=lambda: self.set_all_sections(False)).pack(side="right")
        ttk.Button(top, text="모두 보기", style="Link.TButton", command=lambda: self.set_all_sections(True)).pack(side="right")
        self.chip_frame = tk.Frame(w, bg=C["surface"])
        self.chip_frame.grid(row=1, column=0, sticky="ew", padx=10, pady=(4, 6))
        self.chip_frame.columnconfigure((0, 1), weight=1, uniform="c")
        holder = tk.Frame(w, bg=C["surface"])
        holder.grid(row=2, column=0, sticky="nsew")
        holder.columnconfigure(0, weight=1)
        holder.rowconfigure(0, weight=1)
        self.sec_canvas = tk.Canvas(holder, bg=C["surface"], highlightthickness=0)
        vs = ttk.Scrollbar(holder, orient="vertical", command=self.sec_canvas.yview)
        self.sec_canvas.configure(yscrollcommand=vs.set)
        self.sec_canvas.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        self.sec_inner = tk.Frame(self.sec_canvas, bg=C["surface"])
        self._sec_win = self.sec_canvas.create_window((0, 0), window=self.sec_inner, anchor="nw")
        self.sec_inner.bind("<Configure>", lambda e: self.sec_canvas.configure(scrollregion=self.sec_canvas.bbox("all")))
        self.sec_canvas.bind("<Configure>", lambda e: (self.sec_canvas.itemconfigure(self._sec_win, width=e.width), self.after_idle(self._fit_sections)))
        tk.Label(w, text="회색 코드 = 주석 처리되어 화면에 보이지 않는 부분이에요. 이미지 옆 ‘주석 N개’가 그 개수예요.",
                 font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="w", justify="left", wraplength=360).grid(row=3, column=0, sticky="ew", padx=10, pady=(4, 6))
        wheel = lambda e: self.sec_canvas.yview_scroll(-int(e.delta / 120) * 3, "units")
        for wd in (self.sec_canvas, self.sec_inner):
            wd.bind("<MouseWheel>", wheel)

    def _set_code_mode(self, sectioned):
        self.sec_mode = sectioned
        if sectioned:
            self.plain_wrap.pack_forget()
            self.sec_wrap.pack(fill="both", expand=True)
            self.wrap_chk.pack_forget()  # 영역별 카드는 항상 줄바꿈(카드 높이를 내용에 맞춤)
        else:
            self.sec_wrap.pack_forget()
            self.plain_wrap.pack(fill="both", expand=True)
            self.wrap_chk.pack(side="right", padx=(0, 16), after=self.pretty_btn)

    def _show_sections(self, secs):
        for it in self.sec_items:
            it["card"].destroy()
            it["chip"].destroy()
        self.sec_items = []
        for i, sec in enumerate(secs):
            col = SECTION_COLORS.get(sec["key"], SECTION_COLORS[""])
            label = f"{sec['key']}. {sec['title']}" if sec["key"] else sec["title"]
            chip = tk.Frame(self.chip_frame, bg=C["surface"], cursor="hand2", highlightthickness=1, highlightbackground=col)
            sw = tk.Frame(chip, bg=col, width=8)
            sw.pack(side="left", fill="y")
            lab = tk.Label(chip, text=label, font=F_SMALL, bg=C["surface"], fg=C["text"])
            lab.pack(side="left", padx=(8, 4), pady=3)
            img = tk.Label(chip, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"])  # 화면 표시 여부를 글자로도 알려 준다
            img.pack(side="right", padx=(0, 8))
            chip.grid(row=i // 2, column=i % 2, sticky="ew", padx=(0, 6), pady=3)
            for wd in (chip, sw, img, lab):
                wd.bind("<Button-1>", lambda e, i=i: self.toggle_section(i))
            card = tk.Frame(self.sec_inner, bg=C["surface"], highlightthickness=2, highlightbackground=col)
            hdr = tk.Frame(card, bg=col)
            hdr.pack(fill="x")
            tk.Label(hdr, text=label, font=F_BOLD, bg=col, fg="#FFFFFF", padx=8, pady=4).pack(side="left")
            meta = tk.Label(hdr, text="", font=F_SMALL, bg=col, fg="#FFFFFF", padx=8)
            meta.pack(side="right")
            t = tk.Text(card, height=6, wrap="word", undo=True, font=F_CODE, bd=0, padx=8, pady=6, bg=C["surface"], fg=C["text"],
                        insertbackground=C["text"], selectbackground=C["open"], selectforeground=C["text"])
            t.pack(fill="x")
            t.insert("1.0", sec["text"])
            t.edit_reset()
            t.edit_modified(False)
            setup_hl_tags(t)
            highlight_widget(t)
            t.tag_configure("off", foreground=C["text2"], background=C["off_bg"])
            t.bind("<<Modified>>", self.on_modified)
            t.bind("<Control-Return>", lambda e: (self.render_single(), "break")[1])
            t.bind("<MouseWheel>", lambda e: (self.sec_canvas.yview_scroll(-int(e.delta / 120) * 3, "units"), "break")[1])
            t.bind("<FocusIn>", lambda e: self.code_box.config(highlightbackground=C["focus"], highlightthickness=2))
            t.bind("<FocusOut>", lambda e: self.code_box.config(highlightbackground=C["border"], highlightthickness=1))
            hdr.bind("<MouseWheel>", lambda e: self.sec_canvas.yview_scroll(-int(e.delta / 120) * 3, "units"))
            self.sec_items.append({"sec": sec, "chip": chip, "sw": sw, "img": img, "card": card, "text": t, "meta": meta, "shown": True})
        self._set_code_mode(True)
        self._layout_cards()
        self.sec_canvas.yview_moveto(0)
        self.after(60, self._refresh_sections)

    def _layout_cards(self):
        for it in self.sec_items:
            it["card"].pack_forget()
        for it in self.sec_items:
            if it["shown"]:
                it["card"].pack(fill="x", padx=8, pady=6)
        for it in self.sec_items:
            on = it["shown"]
            it["img"].config(text="표시 중" if on else "숨김", fg=C["text"] if on else C["text2"])
            it["chip"].config(bg=C["open"] if on else C["surface"])
            for w in it["chip"].winfo_children():
                if w.winfo_class() == "Label":
                    w.config(bg=C["open"] if on else C["surface"])
            it["sw"].config(bg=SECTION_COLORS.get(it["sec"]["key"], SECTION_COLORS[""]))

    def _refresh_sections(self):
        """주석 처리된 블록 표시, 이미지 개수, 코드 칸 높이를 갱신."""
        for it in self.sec_items:
            t = it["text"]
            t.tag_remove("off", "1.0", "end")
            src = t.get("1.0", "end-1c")
            for m in DISABLED_RE.finditer(src):
                t.tag_add("off", f"1.0+{m.start()}c", f"1.0+{m.end()}c")
            shown_n, off_n = section_meta(src)
            it["meta"].config(text=f"이미지 {shown_n}개" + (f" · 주석 {off_n}개" if off_n else ""))
        self._fit_sections()

    def _fit_sections(self):
        for it in self.sec_items:
            if not it["shown"]:
                continue
            t = it["text"]
            try:
                n = t.tk.call(t._w, "count", "-displaylines", "1.0", "end")
                n = int(n[0] if isinstance(n, (tuple, list)) else n)
            except Exception:
                n = 6
            t.config(height=max(3, min(n, 30)))

    def toggle_section(self, i):
        it = self.sec_items[i]
        it["shown"] = not it["shown"]
        self._layout_cards()
        self.render_single(placeholder=False, delay=0)
        if it["shown"]:
            self.after(400, lambda: self._jump_section(i))

    def set_all_sections(self, on):
        for it in self.sec_items:
            it["shown"] = on
        self._layout_cards()
        self.render_single(placeholder=False, delay=0)

    def _jump_section(self, i):
        """체크한 영역으로 코드 칸과 미리보기를 함께 이동."""
        if i >= len(self.sec_items) or not self.sec_items[i]["shown"]:
            return
        self.sec_inner.update_idletasks()
        total = max(self.sec_inner.winfo_height(), 1)
        self.sec_canvas.yview_moveto(max(self.sec_items[i]["card"].winfo_y() - 4, 0) / total)
        try:
            self.single_view.document.getElementById(f"sec{i}").scrollIntoView()
        except Exception:
            pass

    def apply_view_mode(self):
        for p in (self.code_box, self.prev_box):
            try:
                self.pw.forget(p)
            except tk.TclError:
                pass
        m = self.view_mode.get()
        if m == "diff":  # 변경점: 열어 둔 원본과 지금 코드를 나란히 비교(여기서는 코드를 고치지 않는다)
            self.pw.grid_remove()
            self.single_diff.grid()
            self._draw_single_diff()
            return
        self.single_diff.grid_remove()
        self.pw.grid()
        if self.cur_no:
            self.render_single(placeholder=False, delay=0)
        if m in ("both", "code"):
            self.pw.add(self.code_box, minsize=240, stretch="always")
        if m in ("both", "preview"):
            self.pw.add(self.prev_box, minsize=240, stretch="always")
        if m == "both":
            self.after_idle(self._balance_single)

    def _balance_single(self, tries=0):
        """나란히 보기로 돌아올 때 코드:화면 = 5:5로 맞춘다(창이 그려진 뒤에야 위치 지정이 가능해 재시도)."""
        if self.view_mode.get() != "both":
            return
        w = self.pw.winfo_width()
        if w < 200 and tries < 30:
            self.after(30, lambda: self._balance_single(tries + 1))
            return
        try:
            self.pw.sash_place(0, int(w * self.split_ratio), 0)
        except tk.TclError:
            pass

    def _remember_split(self, _e=None):
        if self.view_mode.get() == "both" and len(self.pw.panes()) == 2:
            w = self.pw.winfo_width()
            if w > 200:
                self.split_ratio = min(max(self.pw.sash_coord(0)[0] / w, 0.2), 0.8)

    def _build_bulk(self):
        f = self.f_bulk
        f.columnconfigure(0, weight=1)
        f.rowconfigure(3, weight=1)
        self.bulk_title = tk.Label(f, text="선택한 상품 일괄 수정", font=F_H2, bg=C["surface"], fg=C["text"], anchor="w")
        self.bulk_title.grid(row=0, column=0, sticky="w", padx=24, pady=(24, 0))
        self.bulk_target = tk.Label(f, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="w", justify="left", wraplength=800)
        self.bulk_target.grid(row=1, column=0, sticky="ew", padx=24, pady=(2, 8))
        steps = tk.Frame(f, bg=C["surface"])  # 단계 표시는 왼쪽 섹션 메뉴(_update_nav)로 옮겨 화면에는 올리지 않는다
        tk.Frame(f, bg=C["surface"], height=12).grid(row=2, column=0)
        self.step_labels = []
        for i, t in enumerate(STEPS):
            if i:
                tk.Label(steps, text="→", font=F_STEP_B, bg=C["surface"], fg=C["text2"]).pack(side="left", padx=(0, 14))
            lb = tk.Label(steps, text=f"{i + 1}  {t}", font=F_STEP, bg=C["surface"], fg=C["text2"])
            lb.pack(side="left", padx=(0, 14))
            self.step_labels.append(lb)
        stack = tk.Frame(f, bg=C["surface"])
        stack.grid(row=3, column=0, sticky="nsew", padx=24, pady=(0, 24))
        stack.columnconfigure(0, weight=1)
        stack.rowconfigure(0, weight=1)
        self.b1, self.b2, self.b3 = (tk.Frame(stack, bg=C["surface"]) for _ in range(3))
        for b in (self.b1, self.b2, self.b3):
            b.grid(row=0, column=0, sticky="nsew")
        # 단계 1
        self.b1.columnconfigure(0, weight=1)
        self.mode_var = tk.StringVar(value="replace")
        mf = tk.Frame(self.b1, bg=C["surface"])
        mf.grid(row=0, column=0, sticky="w")
        self.mode_img = {}
        for i, (key, txt, *_) in enumerate(MODES):  # 하나만 고르므로 24px 동그라미(라디오), 문구까지 눌러도 선택(클릭 영역 확대) · 2×2 배치
            row = tk.Frame(mf, bg=C["surface"], cursor="hand2", padx=8, pady=3)
            row.grid(row=i // 2, column=i % 2, sticky="ew")
            img = tk.Label(row, image=self.img_rb_off, bg=C["surface"])
            img.pack(side="left")
            lab = tk.Label(row, text=txt, font=F_BODY, bg=C["surface"], fg=C["text"])
            lab.pack(side="left", padx=(12, 24))
            for w in (row, img, lab):
                w.bind("<Button-1>", lambda e, k=key: self.pick_mode(k))
                w.bind("<Enter>", lambda e, r=row: self._row_bg(r, C["hover"]))
                w.bind("<Leave>", lambda e, r=row: self._row_bg(r, C["surface"]))
            self.mode_img[key] = img
        self.in_a_box = tk.Frame(self.b1, bg=C["surface"])
        self.in_b_box = tk.Frame(self.b1, bg=C["surface"])
        self.sec_box = tk.Frame(self.b1, bg=C["surface"])  # 영역별 바꾸기 선택 패널(row 1)
        self.sec_box.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        self.in_a_box.grid(row=2, column=0, sticky="new", pady=(16, 0))
        self.in_b_box.grid(row=5, column=0, sticky="ew", pady=(16, 0))
        self.lb_a = tk.Label(self.in_a_box, font=F_BOLD, bg=C["surface"], fg=C["text"])
        self.lb_b = tk.Label(self.in_b_box, font=F_BOLD, bg=C["surface"], fg=C["text"])
        self.lb_a.pack(anchor="w")
        self.lb_b.pack(anchor="w")
        self.t1 = tk.Text(self.in_a_box, height=5, font=F_CODE, wrap="char", bd=1, relief="solid", padx=8, pady=8, highlightthickness=0)
        self.t2 = tk.Text(self.in_b_box, height=5, font=F_CODE, wrap="char", bd=1, relief="solid", padx=8, pady=8, highlightthickness=0)
        self.t1.pack(fill="x", pady=(4, 0))
        self.t2.pack(fill="x", pady=(4, 0))
        for t in (self.t1, self.t2):
            t.bind("<FocusIn>", lambda e, t=t: t.config(highlightthickness=2, highlightbackground=C["focus"], highlightcolor=C["focus"]))
            t.bind("<FocusOut>", lambda e, t=t: t.config(highlightthickness=0))
        tk.Label(self.in_a_box, text="HTML 코드도 그대로 붙여 넣을 수 있어요. 여러 줄도 가능해요.", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(anchor="w", pady=(4, 0))
        self.b1_err = tk.Label(self.b1, text="", font=F_BODY, bg=C["surface"], fg=C["err"], anchor="w", justify="left", wraplength=700)
        self.b1_err.grid(row=4, column=0, sticky="w", pady=(16, 0))
        self.b1.rowconfigure(2, weight=1)
        self._build_rules_panel()
        self._build_market_panel()
        # 단계 2
        # 2단계 = [영향 요약(규칙별 상품 수·변경 곳·삭제)] 위, [바뀌는 상품 목록 | 변경 전/후] 아래
        self.b2.columnconfigure(0, weight=1)
        self.b2.rowconfigure(1, weight=1)
        top2 = tk.Frame(self.b2, bg=C["surface"])
        top2.grid(row=0, column=0, sticky="ew")
        top2.columnconfigure(0, weight=1)
        self.sum2 = tk.Label(top2, text="", font=F_BOLD, bg=C["surface"], fg=C["text"], anchor="w", justify="left", wraplength=900)
        self.sum2.grid(row=0, column=0, sticky="w")
        top2.bind("<Configure>", lambda e: self.sum2.config(wraplength=max(e.width - 8, 300)))
        self.rule_tbl_box = tk.Frame(top2, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        self.rule_tbl = ttk.Treeview(self.rule_tbl_box, columns=("n", "find", "repl", "prods", "places", "state"), show="headings",
                                     style="Compact.Treeview", height=3, selectmode="none")
        for col, txt, w, anc, st in (("n", "규칙", 48, "center", False), ("find", "찾을 내용", 150, "w", True), ("repl", "바꿀 내용", 150, "w", True),
                                     ("prods", "상품", 96, "center", False), ("places", "변경 곳", 88, "center", False), ("state", "결과", 130, "w", False)):
            self.rule_tbl.heading(col, text=txt, anchor=anc)
            self.rule_tbl.column(col, width=w, anchor=anc, stretch=st)
        self.rule_tbl.tag_configure("del", foreground=C["del_tag"])
        self.rule_tbl.tag_configure("none", foreground=C["warn"], background=C["warn_bg"])
        self.rule_tbl.pack(fill="x")
        self.sum2_note = tk.Label(top2, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="w", justify="left")
        self.sum2_note.grid(row=2, column=0, sticky="w", pady=(4, 0))
        cmp_area = tk.Frame(self.b2, bg=C["surface"])
        cmp_area.grid(row=1, column=0, sticky="nsew", pady=(12, 0))
        cmp_area.columnconfigure(1, weight=1)
        cmp_area.rowconfigure(0, weight=1)
        # 바뀌는 상품 목록: ◀▶로 하나씩 넘기지 않고 원하는 상품을 바로 골라 확인
        lst = tk.Frame(cmp_area, bg=C["surface"], width=264, highlightthickness=1, highlightbackground=C["line"])
        lst.grid(row=0, column=0, sticky="nsw", padx=(0, 16))
        lst.grid_propagate(False)
        lst.pack_propagate(False)
        self.chg_head = tk.Label(lst, text="바뀌는 상품", font=F_SMALL, bg=C["bg"], fg=C["text2"], anchor="w", padx=8, pady=6)
        self.chg_head.pack(fill="x")
        self.chg_list = ttk.Treeview(lst, columns=("name", "cnt"), show="", style="Compact.Treeview", selectmode="browse")
        self.chg_list.column("#0", width=0, stretch=False)
        self.chg_list.column("name", width=190, anchor="w", stretch=True)
        self.chg_list.column("cnt", width=56, anchor="e", stretch=False)
        cvs = ttk.Scrollbar(lst, orient="vertical", command=self.chg_list.yview)
        self.chg_list.configure(yscrollcommand=cvs.set)
        cvs.pack(side="right", fill="y")
        self.chg_list.pack(fill="both", expand=True)
        self.chg_list.bind("<<TreeviewSelect>>", self._on_chg_pick)
        right2 = tk.Frame(cmp_area, bg=C["surface"])
        right2.grid(row=0, column=1, sticky="nsew")
        right2.columnconfigure((0, 1), weight=1, uniform="p")
        right2.rowconfigure(2, weight=1)
        self.b2_right = right2
        nav = tk.Frame(right2, bg=C["surface"])
        nav.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        line1 = tk.Frame(nav, bg=C["surface"])
        line1.pack(fill="x")
        prev_b = ttk.Button(line1, text="◀", width=3, style="Small.TButton", command=lambda: self.step_item(-1))
        prev_b.pack(side="left")
        next_b = ttk.Button(line1, text="▶", width=3, style="Small.TButton", command=lambda: self.step_item(1))
        next_b.pack(side="left", padx=4)
        Tip(prev_b, "이전 상품")
        Tip(next_b, "다음 상품")
        self.pv_info = tk.Label(line1, text="", font=F_BODY, bg=C["surface"], fg=C["text2"])
        self.pv_info.pack(side="left", padx=12)
        ttk.Button(line1, text="브라우저로 크게 보기", style="Link.TButton", command=self.browser_bulk).pack(side="right")
        seg = tk.Frame(line1, bg=C["btn2"], padx=3, pady=3)
        seg.pack(side="right", padx=8)
        self.cmp_mode = tk.StringVar(value="preview")
        for val, txt in (("preview", "화면 비교"), ("code", "코드 차이")):
            tk.Radiobutton(seg, text=txt, value=val, variable=self.cmp_mode, indicatoron=False, font=F_SMALL, padx=12, pady=4,
                           **seg_kw(),
                           command=self.apply_cmp_mode).pack(side="left")
        self.pv_name = tk.Label(nav, text="", font=F_H1, bg=C["surface"], fg=C["text"], anchor="w", justify="left", wraplength=700)
        self.pv_name.pack(fill="x", pady=(8, 0))  # 상품명 전체(길면 줄바꿈)
        nav.bind("<Configure>", lambda e: self.pv_name.config(wraplength=max(e.width - 8, 200)))
        self.pane_l = tk.Frame(right2, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        self.pane_r = tk.Frame(right2, bg=C["surface"], highlightthickness=2, highlightbackground=C["link"])
        tk.Label(self.pane_l, text="변경 전", font=F_CAP, bg=C["hover"], fg=C["text"], anchor="center", pady=6).pack(fill="x")
        tk.Label(self.pane_r, text="변경 후", font=F_CAP, bg=C["open"], fg=C["link"], anchor="center", pady=6).pack(fill="x")
        self.pane_l.grid(row=2, column=0, sticky="nsew", padx=(0, 8))
        self.pane_r.grid(row=2, column=1, sticky="nsew", padx=(8, 0))
        self.bulk_diff = DiffView(right2, empty_text="이 상품은 바뀌는 내용이 없어요.")
        self.bulk_diff.grid(row=2, column=0, columnspan=2, sticky="nsew")
        self.bulk_diff.grid_remove()
        # 단계 3: 적용 전 최종 확인 — 무엇이(대상·방식) 어떻게(시간·안전장치) 바뀌고 무엇은 바뀌지 않는지
        self.b3.columnconfigure(0, weight=1)
        self.sum3_head = tk.Label(self.b3, text="", font=F_H1, bg=C["surface"], fg=C["text"], anchor="w", justify="left")
        self.sum3_head.grid(row=0, column=0, sticky="w")
        self.sum3_grid = tk.Frame(self.b3, bg=C["surface"])
        self.sum3_grid.grid(row=2, column=0, sticky="ew", pady=(12, 0))  # 삭제 경고(1행)를 먼저 보여 준다 — 창이 낮아도 잘리지 않게
        self.warn3 = tk.Label(self.b3, text="", font=F_BODY, bg=C["warn_bg"], fg=C["warn"], justify="left", anchor="nw", wraplength=740,
                              padx=16, pady=12, highlightthickness=1, highlightbackground=C["warn"])
        self.b3.bind("<Configure>", lambda e: self.warn3.config(wraplength=max(e.width - 40, 300)))
        # 적용 결과(3단계 완료 후): 완료·건너뜀·실패·미적용을 상품 단위로 남기고 되돌리기·다시 선택을 제공
        self.b4 = tk.Frame(stack, bg=C["surface"])
        self.b4.grid(row=0, column=0, sticky="nsew")
        self.b4.columnconfigure(0, weight=1)
        self.b4.rowconfigure(3, weight=1)
        self.res_head = tk.Label(self.b4, text="", font=F_H1, bg=C["surface"], fg=C["text"], anchor="w")
        self.res_head.grid(row=0, column=0, sticky="w")
        self.res_counts = tk.Frame(self.b4, bg=C["surface"])
        self.res_counts.grid(row=1, column=0, sticky="w", pady=(12, 0))
        self.res_note = tk.Label(self.b4, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="w", justify="left")
        self.res_note.grid(row=2, column=0, sticky="w", pady=(8, 8))
        rbox = tk.Frame(self.b4, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        rbox.grid(row=3, column=0, sticky="nsew")
        self.res_tree = ttk.Treeview(rbox, columns=("state", "shop", "no", "name", "why"), show="headings", style="Compact.Treeview", selectmode="none")
        for col, txt, w, anc, st in (("state", "결과", 80, "w", False), ("shop", "몰", 56, "center", False), ("no", "번호", 64, "e", False),
                                     ("name", "상품명", 360, "w", True), ("why", "내용", 300, "w", True)):
            self.res_tree.heading(col, text=txt, anchor=anc)
            self.res_tree.column(col, width=w, anchor=anc, stretch=st)
        for tag, fg in (("applied", C["ok"]), ("skipped", C["warn"]), ("failed", C["err"]), ("pending", C["text2"])):
            self.res_tree.tag_configure(tag, foreground=fg)
        rvs = ttk.Scrollbar(rbox, orient="vertical", command=self.res_tree.yview)
        self.res_tree.configure(yscrollcommand=rvs.set)
        rvs.pack(side="right", fill="y")
        self.res_tree.pack(fill="both", expand=True)
        self.on_mode()

    def _build_rules_panel(self):
        """'찾아서 바꾸기' 전용: 여러 개의 (찾을 내용 -> 바꿀 내용) 규칙을 한 번에 입력."""
        self.rules_box = tk.Frame(self.b1, bg=C["surface"])
        self.rules_box.grid(row=2, column=0, sticky="nsew", pady=(16, 0))
        self.rules_box.columnconfigure(0, weight=1)
        self.rules_box.rowconfigure(2, weight=1)
        top = tk.Frame(self.rules_box, bg=C["surface"])
        top.grid(row=0, column=0, sticky="ew")
        tk.Label(top, text="바꿀 내용 목록", font=F_BOLD, bg=C["surface"], fg=C["text"]).pack(side="left")
        ttk.Button(top, text="모두 지우기", style="Link.TButton", command=self.clear_rules).pack(side="right")
        ttk.Button(top, text="+ 규칙 추가", style="Small.TButton", command=lambda: self.add_rule()).pack(side="right", padx=(0, 8))
        self.rules_help = tk.Label(self.rules_box, text="여러 개를 한 번에 바꿀 수 있어요. 위에서부터 차례로 적용되고, 상품마다 한 번만 저장돼서 빨라요. HTML 코드도 그대로 붙여 넣을 수 있어요.",
                                   font=F_SMALL, bg=C["surface"], fg=C["text2"], justify="left", wraplength=720, anchor="w")
        self.rules_help.grid(row=1, column=0, sticky="w", pady=(4, 0))
        holder = tk.Frame(self.rules_box, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        holder.grid(row=2, column=0, sticky="nsew", pady=(12, 0))  # 위 버튼 줄과 표 사이 여백(설명 문구가 접혀도 유지)
        holder.columnconfigure(0, weight=1)
        holder.rowconfigure(1, weight=1)
        head = tk.Frame(holder, bg=C["bg"])
        head.grid(row=0, column=0, columnspan=2, sticky="ew")
        head.columnconfigure(1, weight=1, uniform="r")
        head.columnconfigure(3, weight=1, uniform="r")
        tk.Label(head, text="", width=3, bg=C["bg"]).grid(row=0, column=0)
        tk.Label(head, text="찾을 내용", font=F_SMALL, bg=C["bg"], fg=C["text2"], anchor="w").grid(row=0, column=1, sticky="w", pady=6)
        tk.Label(head, text="", width=3, bg=C["bg"]).grid(row=0, column=2)
        tk.Label(head, text="바꿀 내용 (비우면 삭제)", font=F_SMALL, bg=C["bg"], fg=C["text2"], anchor="w").grid(row=0, column=3, sticky="w", pady=6)
        tk.Label(head, text="", width=4, bg=C["bg"]).grid(row=0, column=4)
        self.rules_canvas = tk.Canvas(holder, bg=C["surface"], highlightthickness=0, height=140)
        vs = ttk.Scrollbar(holder, orient="vertical", command=self.rules_canvas.yview)
        self.rules_canvas.configure(yscrollcommand=vs.set)
        self.rules_canvas.grid(row=1, column=0, sticky="nsew")
        vs.grid(row=1, column=1, sticky="ns")
        self.rules_inner = tk.Frame(self.rules_canvas, bg=C["surface"])
        self._rules_win = self.rules_canvas.create_window((0, 0), window=self.rules_inner, anchor="nw")
        self.rules_inner.bind("<Configure>", lambda e: self.rules_canvas.configure(scrollregion=self.rules_canvas.bbox("all")))
        self.rules_canvas.bind("<Configure>", lambda e: self.rules_canvas.itemconfigure(self._rules_win, width=e.width))
        for w in (self.rules_canvas, self.rules_inner):
            w.bind("<MouseWheel>", lambda e: self.rules_canvas.yview_scroll(-int(e.delta / 120) * 2, "units"))
        for _ in range(3):
            self.add_rule(focus=False)

    def add_rule(self, find="", repl="", focus=True):
        row = tk.Frame(self.rules_inner, bg=C["surface"])
        row.pack(fill="x", padx=8, pady=4)
        row.columnconfigure(1, weight=1, uniform="r")
        row.columnconfigure(3, weight=1, uniform="r")
        num = tk.Label(row, text="", width=3, font=F_SMALL, bg=C["surface"], fg=C["text2"])
        num.grid(row=0, column=0, sticky="n", pady=6)
        num.bind("<MouseWheel>", lambda e: self.rules_canvas.yview_scroll(-int(e.delta / 120) * 2, "units"))
        boxes = []
        for col, text in ((1, find), (3, repl)):
            # 포커스 표시 테두리는 두께를 고정하고 색만 바꾼다(두께가 바뀌면 포커스를 옮길 때마다 아래 줄이 흔들린다)
            t = tk.Text(row, height=2, width=10, font=F_CODE, wrap="char", bd=1, relief="solid", padx=6, pady=4, undo=True,
                        highlightthickness=2, highlightbackground=C["surface"], highlightcolor=C["focus"])
            t.grid(row=0, column=col, sticky="ew")
            t.insert("1.0", text)
            boxes.append(t)
        tk.Label(row, text="→", font=F_BODY, bg=C["surface"], fg=C["text2"], width=3).grid(row=0, column=2, sticky="n", pady=6)
        rm = tk.Label(row, text="✕", font=F_BODY, bg=C["surface"], fg=C["text2"], cursor="hand2", width=4)
        rm.grid(row=0, column=4, sticky="n", pady=6)
        # 찾을 내용을 입력하는 동안 바꿀 내용 칸은 아무 반응도 하지 않는다(글자·테두리·안내 모두 없음).
        # ‘바꿀 내용이 비어 있으면 삭제’는 열 제목, 2단계 표의 ‘삭제’ 줄, 3단계 경고에서 알려 준다.
        item = {"frame": row, "num": num, "find": boxes[0], "repl": boxes[1]}
        rm.bind("<Button-1>", lambda e, it=item: self.remove_rule(it))
        rm.bind("<Enter>", lambda e: rm.config(fg=C["err"]))
        rm.bind("<Leave>", lambda e: rm.config(fg=C["text2"]))
        Tip(rm, "이 규칙 지우기")
        self.rule_rows.append(item)
        self._renumber_rules()
        if focus:
            boxes[0].focus_set()
            self.after(60, lambda: self.rules_canvas.yview_moveto(1.0))
        return item

    def remove_rule(self, item):
        if item in self.rule_rows:
            self.rule_rows.remove(item)
            item["frame"].destroy()
        if not self.rule_rows:
            self.add_rule(focus=False)
        self._renumber_rules()

    def _renumber_rules(self):
        for i, it in enumerate(self.rule_rows, 1):
            it["num"].config(text=str(i))

    def clear_rules(self):
        for it in list(self.rule_rows):
            it["frame"].destroy()
        self.rule_rows = []
        for _ in range(3):
            self.add_rule(focus=False)
        self.b1_err.config(text="")

    def get_rules(self):
        """입력된 규칙 목록과 오류 문구를 돌려준다. 완전히 빈 행은 무시."""
        rules = []
        for i, it in enumerate(self.rule_rows, 1):
            f, r = it["find"].get("1.0", "end-1c"), it["repl"].get("1.0", "end-1c")
            if not f and not r:
                continue
            if not f:
                return None, f"⚠ {i}번 규칙의 ‘찾을 내용’이 비어 있어요."
            rules.append((f, r))
        if not rules:
            return None, "⚠ 찾을 내용을 한 개 이상 입력해 주세요."
        return rules, ""

    # ---- 여러 마켓(몰)에 동시에 적용: 1단계의 "적용할 마켓" ----
    def _build_market_panel(self):
        self.market_frame = tk.Frame(self.b1, bg=C["surface"])
        self.market_frame.grid(row=3, column=0, sticky="ew", pady=(14, 0))

    def _shop_name(self, sid):
        return next((x["name"] for x in self.shops if x["id"] == sid), sid)

    def _same_group(self, sh):
        """‘같은 상품번호로 같이 적용’할 수 있는 마켓인지: 지금 보는 몰과 sh가 모두 같은 상품의 언어 버전(한국·미국·일본)일 때만 True.
        B2B처럼 별도 몰(linked=False)은 상품번호가 달라서 다른 상품에 잘못 적용될 수 있으므로 같이 적용하지 않는다."""
        return sh["id"] == self.shop["id"] or (self.shop.get("linked", True) and sh.get("linked", True))

    def _cache_time(self, sh):
        f = self.shop_dir(sh) / "products.json"
        return datetime.fromtimestamp(f.stat().st_mtime) if f.exists() else None

    def _load_shop_products(self, sh):
        try:
            return json.loads((self.shop_dir(sh) / "products.json").read_text(encoding="utf-8")).get("products", [])
        except (OSError, ValueError):
            return []

    def _market_chip(self, parent, text, checked, enabled, cmd=None, side="left", radio=False):
        fr = tk.Frame(parent, bg=C["surface"], cursor="hand2" if (enabled and cmd) else "", padx=4, pady=4)
        fr.pack(side=side, padx=(0, 16))
        on, off = (self.img_rb_on, self.img_rb_off) if radio else (self.img_on24, self.img_off24)
        img = tk.Label(fr, image=on if checked else off, bg=C["surface"])
        img.pack(side="left")
        lab = tk.Label(fr, text=text, font=F_BODY, bg=C["surface"], fg=C["text"] if enabled else C["text2"])
        lab.pack(side="left", padx=(8, 0))
        if enabled and cmd:
            for w in (fr, img, lab):
                w.bind("<Button-1>", lambda e: cmd())

    def _refresh_market_panel(self):
        f = self.market_frame
        for w in f.winfo_children():
            w.destroy()
        if len(self.shops) < 2:
            return
        mode = self.mode_var.get()
        cur = self.shop["id"]
        tk.Label(f, text="수정사항 적용 마켓", font=F_BOLD, bg=C["surface"], fg=C["text"]).pack(anchor="w")
        note = ("한국·미국·일본 중 원하는 마켓을 고르세요(여러 개 가능). 같은 상품번호의 상품에 적용돼요. 체크한 상품은 지금 보는 마켓 기준이에요."
                if self.shop.get("linked", True) else
                f"{self.shop['name']} 몰은 한국·미국·일본과 상품번호가 달라서 이 몰에만 적용돼요(다른 몰에 같이 적용하지 않아요).")
        tk.Label(f, text=note, font=F_SMALL, bg=C["surface"], fg=C["text2"], wraplength=720, justify="left").pack(anchor="w", pady=(2, 4))
        row = tk.Frame(f, bg=C["surface"])
        row.pack(anchor="w")
        for sh in self.shops:  # 헤더와 같은 순서: 한국 · 미국 · 일본
            sid = sh["id"]
            if not self._same_group(sh):
                continue  # 별도 몰(B2B)은 상품번호가 달라 같이 적용하지 않는다
            if sid == cur:
                self._market_chip(row, f"{sh['name']} · 지금 보는 마켓", self.include_cur, True, self._toggle_cur)
            elif not self.shop_ready(sh):
                self._market_chip(row, f"{sh['name']} · {'미연결' if sh.get('kind') == 'unit' else '미등록'}", False, False)
            elif sh.get("kind") != "unit":
                ts = self._cache_time(sh)  # v2 마켓은 저장해 둔 상품 정보에서 같은 상품번호를 찾는다
                if ts is None:
                    self._market_chip(row, f"{sh['name']} · 저장본 없음 (그 마켓을 한 번 열어 주세요)", False, False)
                else:
                    self._market_chip(row, f"{sh['name']} · 저장본 {ts:%m/%d} 기준", sid in self.target_sel, True, lambda sid=sid: self._toggle_target(sid))
            else:
                self._market_chip(row, sh["name"], sid in self.target_sel, True, lambda sid=sid: self._toggle_target(sid))
        others = [sh for sh in self.shops if sh["id"] != cur and self._same_group(sh)]
        picked = [sh for sh in others if sh["id"] in self.target_sel]
        if not self.include_cur and not picked:
            tk.Label(f, text="⚠ 적용할 마켓을 한 개 이상 골라 주세요.", font=F_SMALL, bg=C["surface"], fg=C["err"]).pack(anchor="w", pady=(2, 0))
        if picked and mode == "replace":
            can_match = all(sh.get("kind") != "unit" for sh in picked)  # 미국·일본(OpenAPI)은 목록에 상세 설명이 없어 전체 검색 불가
            if not can_match and self.other_scope == "match":
                self.other_scope = "same_no"
            sc = tk.Frame(f, bg=C["surface"])
            sc.pack(anchor="w", pady=(4, 0))
            tk.Label(sc, text="다른 마켓의 대상 상품", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(side="left", padx=(4, 12))
            self._market_chip(sc, "체크한 상품과 같은 상품번호", self.other_scope == "same_no", True, lambda: self._set_scope("same_no"), radio=True)
            self._market_chip(sc, "찾을 내용이 들어 있는 모든 상품" + ("" if can_match else " · 언어 버전(OpenAPI) 불가"), self.other_scope == "match", can_match, lambda: self._set_scope("match"), radio=True)

    def _toggle_cur(self):
        self.include_cur = not self.include_cur
        self._refresh_market_panel()

    def _toggle_target(self, sid):
        self.target_sel ^= {sid}
        self._refresh_market_panel()

    def _set_scope(self, v):
        self.other_scope = v
        self._refresh_market_panel()

    def _patch_cache(self, sh, updates):
        """다른 몰의 저장본에 적용 결과(상품번호 -> 새 상세페이지)를 반영(뒤에서 처리)."""
        def w():
            try:
                items = json.loads((self.shop_dir(sh) / "products.json").read_text(encoding="utf-8")).get("products", [])
            except (OSError, ValueError):
                return
            for pr in items:
                c = updates.get(str(pr["no"]))
                if c is not None:
                    pr["content"] = c
                    pr.pop("_local", None)
            self.write_cache(items, sh)
        threading.Thread(target=w, daemon=True).start()

    def _build_footer(self):
        self.log_frame = tk.Frame(self, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"], height=160)
        self.log_frame.pack_propagate(False)
        self.log_box = tk.Text(self.log_frame, state="disabled", font=F_SMALL, bg=C["surface"], fg=C["text2"], bd=0, padx=16, pady=8)
        self.log_box.pack(fill="both", expand=True)
        self.status = tk.Frame(self, bg=C["bg"], height=32)
        self.status.grid(row=3, column=0, columnspan=2, sticky="ew", padx=16)
        self.status.pack_propagate(False)
        self.log_toggle = tk.Label(self.status, text="▸ 작업 기록", font=F_SMALL, bg=C["bg"], fg=C["link"], cursor="hand2")
        self.log_toggle.pack(side="left")
        self.log_toggle.bind("<Button-1>", lambda e: self.toggle_log())
        self.last_msg = tk.Label(self.status, text="", font=F_SMALL, bg=C["bg"], fg=C["text2"])
        self.last_msg.pack(side="left", padx=16)

    def toggle_log(self):
        if self.log_frame.winfo_ismapped():
            self.log_frame.grid_forget()
            self.log_toggle.config(text="▸ 작업 기록")
        else:
            self.log_frame.grid(row=2, column=0, columnspan=2, sticky="ew", padx=16)
            self.log_toggle.config(text="▾ 작업 기록")

    # ================= 공통 =================
    def ui(self, fn, *a):
        self.q.put((fn, a))

    def _pump(self):
        try:
            while True:
                fn, a = self.q.get_nowait()
                fn(*a)
        except queue.Empty:
            pass
        self.after(50, self._pump)

    def log(self, msg):
        line = f"[{datetime.now():%H:%M:%S}] {msg}"
        self.log_box.config(state="normal")
        self.log_box.insert("end", line + "\n")
        self.log_box.see("end")
        self.log_box.config(state="disabled")
        self.last_msg.config(text=msg.split("\n", 1)[0])  # 상태 바는 한 줄(32px)만 — 전체 내용은 작업 기록에

    def set_sync(self, kind, text):
        self.dot.config(fg={"loading": C["link"], "ok": C["ok"], "error": C["err"]}.get(kind, C["disabled"]))
        self.sync.config(text=text)

    def show_banner(self, kind, text, actions=(), auto=0):
        for w in self.banner.winfo_children():
            w.destroy()
        fg, bg = {"ok": (C["ok"], C["ok_bg"]), "warn": (C["warn"], C["warn_bg"]), "err": (C["err"], C["err_bg"])}[kind]
        self.banner.config(bg=bg, highlightthickness=1, highlightbackground=fg)
        mark = {"ok": "✓", "warn": "!", "err": "⚠"}[kind]
        # 오른쪽 버튼(✕·되돌리기 등)을 먼저 자리 잡고, 안내 글은 남은 폭에 맞춰 줄바꿈한다(긴 안내가 버튼을 밀어내 잘리지 않게)
        x = tk.Label(self.banner, text="✕", font=F_BODY, bg=bg, fg=fg, cursor="hand2")
        x.pack(side="right", padx=16)
        x.bind("<Button-1>", lambda e: self.hide_banner())
        for label, cmd in reversed(actions):
            b = tk.Label(self.banner, text=label, font=F_BOLD, bg=bg, fg=fg, cursor="hand2")
            b.pack(side="right", padx=8)
            b.bind("<Button-1>", lambda e, c=cmd: (self.hide_banner(), c()))
        tk.Label(self.banner, text=mark, font=F_BOLD, bg=bg, fg=fg).pack(side="left", padx=(16, 8), pady=12)
        msg = tk.Label(self.banner, text=text, font=F_BODY, bg=bg, fg=fg, justify="left", wraplength=360, anchor="w")
        msg.pack(side="left", fill="x", expand=True, pady=12)

        def fit(e, m=msg):  # 안내 글 폭 = 남은 폭(3px 이내 변화는 무시해 크기 되먹임을 막는다)
            w = max(e.width - 12, 200)
            if abs(int(float(m.cget("wraplength"))) - w) > 3:
                m.config(wraplength=w)
        msg.bind("<Configure>", fit)
        self.banner.grid(row=0, column=0, sticky="ew", pady=(0, 8), in_=self.ws)
        if self._banner_job:
            self.after_cancel(self._banner_job)
        self._banner_job = self.after(auto, self.hide_banner) if auto else None

    def hide_banner(self):
        self.banner.grid_forget()

    def ask(self, title, body, ok, cancel="취소", primary_is_ok=True):
        return Dialog(self, title, body, ok, cancel, primary_is_ok).result

    # ---- 몰(국가별 쇼핑몰) 관련 ----
    def key_path(self, shop):
        p = Path(shop["key_file"])
        return p if p.is_absolute() else ROOT / p

    def shop_ready(self, shop):
        if shop.get("kind") == "unit":
            return self.openapi.connected and bool(shop.get("unit_code"))
        return self.key_path(shop).exists()

    def guess_site_code(self):
        """저장된 한국 상품의 이미지 주소(cdn.imweb.me/upload/S…/)에서 사이트 코드를 짐작한다."""
        pat = re.compile(r"(?<![A-Za-z0-9])(S\d{8}[0-9A-Za-z]{8,20})/")
        for pr in self.products[:120]:
            m = pat.search(json.dumps(pr.get("image_url") or {}) + (pr.get("content") or "")[:4000])
            if m:
                return m.group(1)
        return ""

    def shop_dir(self, shop=None):
        return CACHE_DIR / (shop or self.shop)["id"]

    def shop_url(self, no):
        tmpl = self.shop.get("shop_url") or ""
        return tmpl.replace("{}", str(no)) if "{}" in tmpl else ""

    def _sub(self, no, note):
        return f"{self.shop['name']} 몰 · 상품번호 {no} · {note}"

    def get_client(self, shop=None):
        shop = shop or self.shop
        with self.client_lock:
            c = self.clients.get(shop["id"])
            if c is None:
                if shop.get("kind") == "unit":
                    if not self.shop_ready(shop):
                        raise ImwebError(f"{shop['name']} 언어 버전이 아직 연결되지 않았어요. 상단 ‘몰 설정’에서 연결해 주세요.")
                    c = UnitClient(self.openapi, shop["unit_code"])
                else:
                    path = self.key_path(shop)
                    if not path.exists():
                        raise ImwebError(f"{shop['name']} 몰의 API 키가 아직 등록되지 않았어요. 상단 ‘몰 설정’에서 등록해 주세요.")
                    c = ImwebClient(path)
                c.connect()
                self.clients[shop["id"]] = c
            return c

    def _update_titles(self):
        self._paint_flag_tabs()
        n = self.shop["name"]
        self.title(f"아임웹 상품 상세페이지 수정기 · {n} 몰")
        self._update_bulk_header()

    def _update_bulk_header(self):
        if self.step_no == 4 and self.last_result:
            job = self.last_result["job"]
            self.bulk_title.config(text=f"일괄 수정 결과 · {' · '.join(g['shop_name'] + ' 몰' for g in job['groups'])}")
            self.bulk_target.config(text=f"{job.get('title', '')} · {job_time(job)}")
            return
        n = len(self.checked)
        self.bulk_title.config(text=f"선택한 {n:,}개 상품 일괄 수정 · {self.shop['name']} 몰")
        names = [clip(str(p["name"]), 22) for p in self.products if str(p["no"]) in self.checked][:3]
        self.bulk_target.config(text="대상: " + " / ".join(names) + (f" 외 {n - 3}개" if n > 3 else ""))

    def _refresh_shop_buttons(self):
        for sh in self.shops:
            ready = self.shop_ready(sh)
            miss = "미연결" if sh.get("kind") == "unit" else "미등록"
            for b in self.shop_btns.get(sh["id"], []):
                b.config(text=sh["name"] if ready else f"{sh['name']} ({miss})", fg=C["text"] if ready else C["text2"])
            for t in self.shop_tips.get(sh["id"], []):
                kind_ = "언어 버전" if sh.get("linked", True) else "몰"
                t.text = f"{sh['name']} {kind_}을 보고 수정해요" if ready else f"{sh['name']} {kind_}이 아직 연결되지 않았어요 (눌러서 연결)"

    def switch_shop(self, sid):
        cur = self.shop
        if sid == cur["id"]:
            return
        target = next((s for s in self.shops if s["id"] == sid), None)
        self.shop_var.set(cur["id"])  # 먼저 원래 몰로 되돌려 두고, 전환에 성공했을 때만 바꾼다
        if target is None:
            return
        if self.busy:
            return self.show_banner("warn", "적용·복원하는 중에는 몰을 바꿀 수 없어요. 작업이 끝난 뒤 다시 시도해 주세요.", auto=5000)
        if not self.shop_ready(target):
            what = "아임웹 OpenAPI 연결" if target.get("kind") == "unit" else "API 키 등록"
            if self.ask(f"{target['name']} 몰이 아직 준비되지 않았어요", f"{target['name']} 몰을 수정하려면 {what}이 필요해요. 지금 설정할까요?", ok="지금 설정", cancel="나중에"):
                self.open_shop_settings(sid)
            return
        if self.in_product() and self.is_dirty() and not self.ask(
                "수정한 내용이 아직 적용되지 않았어요", f"{target['name']} 몰로 바꾸면 지금까지 수정한 내용이 사라져요.", ok="버리고 이동", cancel="계속 수정하기", primary_is_ok=False):
            return
        if self.thumb_dirty() and not self.ask(
                "입력한 이미지 주소가 아직 적용되지 않았어요", f"{target['name']} 몰로 바꾸면 입력한 내용이 사라져요.", ok="버리고 이동", cancel="계속 입력하기", primary_is_ok=False):
            return
        self._enter_shop(target)

    def _enter_shop(self, target):
        self.shop = target
        self.shop_gen += 1
        self.refreshing = False
        self.shop_var.set(target["id"])
        self.btn_refresh.config(state="normal")
        self._pending_checked = set(self.checked)  # 같은 상품(상품번호 동일)을 새 언어 버전에서 이어서 연다
        self._pending_open = self.cur_no
        self._pending_tab = "thumb" if (self.view == "thumb" and self.thumb_mode == "product") else None  # 마켓을 바꿔도 보던 탭(썸네일)을 이어서 연다
        self.fetched = {}
        self.checked, self.plan, self.cur_no = set(), [], None
        self.target_sel = set()
        self.include_cur = True
        self._clear_plans()
        self.search.set("")
        self.applied = ""
        self.cat_top = self.cat_sub = self.cat_codes = None
        self.img_filter_key = "all"
        self.img_box.current(0)
        self.t_markets = set()
        self.thumb_map = None  # 매칭표는 한국 몰 상품 기준
        self.gen_table = None  # 세대·연식표도 한국 몰 상품번호 기준
        self.cat_tree = []
        self.hide_banner()
        self._update_titles()
        self.set_products([])
        self.show_view("empty")
        self.set_sync("loading", f"{target['name']} 몰 상품을 불러오는 중…")
        self.log(f"{target['name']} 몰로 전환했어요.")
        self.load_shop_data()

    def _restore_pending(self):
        """마켓 전환 직후, 이전에 체크했던 상품과 열어 두었던 상품 중 이 언어 버전에도 있는 것을 다시 체크·열어 준다."""
        keep, self._pending_checked = self._pending_checked, set()
        opened, self._pending_open = self._pending_open, None
        keep &= set(self.by_no)
        if keep:
            self.change_checks(keep)
        if opened and opened in self.by_no:
            self.open_product(opened)
            if getattr(self, "_pending_tab", None) == "thumb":
                self.go_tab("thumb")
        self._pending_tab = None

    def open_shop_settings(self, initial_id=None):
        ShopSettings(self, initial_id or self.shop["id"])

    def on_shop_saved(self, sid):
        self.clients.pop(sid, None)  # 키가 바뀌었을 수 있으니 다음에 새로 연결
        self._refresh_shop_buttons()
        sh = next(s for s in self.shops if s["id"] == sid)
        if sid == self.shop["id"]:
            if self.shop_ready(sh):
                self.refreshing = False
                self.refresh()
        elif self.shop_ready(sh):
            self.show_banner("ok", f"{sh['name']} 몰 설정을 저장했어요.", actions=[(f"{sh['name']} 몰로 전환", lambda: self.switch_shop(sid))], auto=10000)

    def spawn(self, work, done=None, fail=None):
        """백그라운드에서 work 실행 후 결과를 화면 스레드에서 done으로 전달."""
        def target():
            try:
                res, err = work(), None
            except ImwebError as e:
                res, err = None, str(e)
            except Exception as e:
                res, err = None, f"예상치 못한 오류: {e}"
            self.ui(self._finish, done, fail, res, err)
        threading.Thread(target=target, daemon=True).start()

    def _finish(self, done, fail, res, err):
        if err:
            self.log("오류: " + err)
            if fail:
                fail(err)
            else:
                self.show_banner("err", err)
        elif done:
            done(res)

    def run_exclusive(self, work, done=None, progress_text=None, total=0, cancellable=False):
        if self.busy:
            return self.show_banner("warn", "다른 작업이 진행 중이에요. 끝난 뒤 다시 시도해 주세요.", auto=5000)
        self.busy = True
        self.cancel.clear()
        self.begin_progress(progress_text or "처리하는 중…", total, cancellable)

        def _done(res):
            self.busy = False
            self.end_progress()
            if done:
                done(res)

        def _fail(err):
            self.busy = False
            self.end_progress()
            self.show_banner("err", err)

        self.spawn(work, _done, _fail)

    def begin_progress(self, text, total, cancellable):
        self.act_bar.grid()  # 빈 화면에서 시작한 작업(되돌리기 등)도 진행 상태가 보이도록
        for b in (self.btn_sec, self.btn_back, self.btn_pri):
            b.pack_forget()
        self.act_right.pack_forget()
        self.act_info.config(text=text)
        self.progress.config(maximum=max(total, 1), value=0, mode="determinate" if total else "indeterminate")
        self.progress.pack(side="right", padx=(0, 16), before=self.act_info)
        if total == 0:
            self.progress.start(15)
        if cancellable:
            self.btn_stop.pack(side="right", padx=(0, 8), before=self.act_info)

    def tick(self, n, text):
        self.progress.config(value=n)
        self.act_info.config(text=text)

    def end_progress(self):
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_stop.pack_forget()
        self.act_right.pack(side="right", padx=16, before=self.act_info)
        self.refresh_actions()

    def ensure_views(self):
        if not ensure_web():
            self.show_banner("err", "화면 표시 부품(tkinterweb)을 설치하지 못했어요. 인터넷에 연결한 뒤 프로그램을 다시 실행해 주세요.")
            return False
        return True

    # ================= 시작: 저장된 목록 즉시 표시 + 뒤에서 갱신 =================
    def startup(self):
        self.migrate_legacy_cache()
        self._update_titles()
        self._refresh_shop_buttons()
        self.load_shop_data(first=True)

    def migrate_legacy_cache(self):
        """예전 위치(cache/products.json)의 한국 몰 캐시를 몰별 폴더(cache/KR)로 옮긴다."""
        try:
            for name in ("products.json", "categories.json"):
                old, new = CACHE_DIR / name, CACHE_DIR / "KR" / name
                if old.exists() and not new.exists():
                    new.parent.mkdir(parents=True, exist_ok=True)
                    shutil.move(str(old), str(new))
        except OSError:
            pass

    def load_shop_data(self, first=False):
        """선택한 몰의 저장된 목록을 즉시 보여 주고, 최신 정보는 뒤에서 갱신한다."""
        shop, gen = self.shop, self.shop_gen

        def load_cache():
            items, cats = [], []
            try:
                d = self.shop_dir(shop)
                if (d / "products.json").exists():
                    items = json.loads((d / "products.json").read_text(encoding="utf-8")).get("products", [])
                if (d / "categories.json").exists():
                    cats = json.loads((d / "categories.json").read_text(encoding="utf-8"))
            except (ValueError, OSError):
                pass
            return items, cats

        def done(res):
            if gen != self.shop_gen:
                return
            items, cats = res
            if not cats and shop.get("kind") == "unit":  # 언어 버전은 한국 몰의 카테고리 목록을 함께 쓴다
                try:
                    cats = json.loads((self.shop_dir(self.shops[0]) / "categories.json").read_text(encoding="utf-8"))
                except (OSError, ValueError):
                    cats = []
            self.cat_tree = cats or []
            self.set_products(items)
            if items:
                self._restore_pending()
            if not self.shop_ready(shop):
                self.set_sync("error", f"{shop['name']} 몰 API 키가 등록되지 않았어요")
                self.show_banner("warn", f"{shop['name']} 몰의 API 키가 아직 등록되지 않았어요. 상단 ‘몰 설정’에서 등록해 주세요.", actions=[("몰 설정", lambda: self.open_shop_settings(shop["id"]))])
            elif items:
                self.set_sync("loading", f"{shop['name']} · 저장된 상품 {len(items):,}개 · 최신 정보 확인 중…")
            else:
                self.set_sync("loading", f"{shop['name']} 몰 상품을 처음 불러오는 중이에요. 이번 한 번만 오래 걸려요.")
            if first:
                self.after(50, self.init_views)
            if self.shop_ready(shop):
                self.refresh()

        self.spawn(load_cache, done, lambda e: (self.after(50, self.init_views) if first else None, self.refresh()))

    def init_views(self):
        if self.views_ready or not self.ensure_views():
            return
        self.prev_ph.destroy()
        self.single_view = HtmlFrame(self.prev_box, messages_enabled=False)
        self.single_view.pack(fill="both", expand=True)
        self.views_ready = True
        self.render_single()
        self.after(400, self.ensure_bulk_views)  # 일괄 수정용 화면 부품도 한가할 때 미리 만들어 2단계 진입 지연을 없앤다

    def refresh(self):
        if self.refreshing:
            return
        shop, gen = self.shop, self.shop_gen
        self.refreshing = True
        self.btn_refresh.config(state="disabled")
        had_cache = bool(self.products)

        def alive():
            return gen == self.shop_gen  # 그 사이 다른 몰로 바뀌었으면 화면은 건드리지 않는다

        def work():
            c = self.get_client(shop)
            try:  # 카테고리는 몇 번 안 걸리므로 먼저 받아 드롭다운을 바로 채운다(실패해도 상품 갱신은 계속)
                cats = c.list_categories()
                d = self.shop_dir(shop)
                d.mkdir(parents=True, exist_ok=True)
                (d / "categories.json").write_text(json.dumps(cats, ensure_ascii=False), encoding="utf-8")
                self.ui(self.apply_categories, cats, gen)
            except ImwebError:
                pass
            items = c.list_products(lambda n, t: alive() and self.ui(self.set_sync, "loading", f"{shop['name']} · 최신 정보 확인 중… {n:,}/{t:,}" + ("" if had_cache else " (처음 한 번만)")))
            self.merge_and_save(items, shop, gen)
            return len(items)

        def done(n):
            if not alive():
                return
            self.refreshing = False
            self.btn_refresh.config(state="normal")
            self.set_products(self.merged)
            self._restore_pending()
            self.set_sync("ok", f"{shop['name']} · 최신 상태 · 상품 {n:,}개 · {datetime.now():%H:%M} 갱신")
            self.log(f"{shop['name']} 몰 상품 {n:,}개 최신 정보 반영")

        def fail(err):
            if not alive():
                return
            self.refreshing = False
            self.btn_refresh.config(state="normal")
            self.set_sync("error", "연결 안 됨 · 저장된 정보로 작업 중" if self.products else "연결 안 됨")
            msg = err if ("몰 설정" in err or "등록되지" in err) else "아임웹에 연결하지 못했어요. 인터넷 연결과 API 키를 확인한 뒤 다시 시도해 주세요." + (" 저장된 상품 정보로는 계속 작업할 수 있어요." if self.products else "")
            self.show_banner("err", msg, actions=[("몰 설정", lambda: self.open_shop_settings(shop["id"])), ("다시 시도", self.refresh)])

        self.spawn(work, done, fail)

    def write_cache(self, items, shop=None):
        d = self.shop_dir(shop)
        d.mkdir(parents=True, exist_ok=True)
        f = d / "products.json"
        tmp = f.with_suffix(".tmp")
        tmp.write_text(json.dumps({"saved": datetime.now().isoformat(), "products": items}, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
        os.replace(tmp, f)

    def merge_and_save(self, items, shop, gen):
        """이 프로그램이 방금 수정한 상품(_local)이 오래된 응답에 덮이지 않게 병합(같은 몰일 때만)."""
        same = gen == self.shop_gen
        out = []
        for p in items:
            o = self.by_no.get(str(p["no"])) if same else None
            if p.get("content") is None and o and o.get("content") is not None:
                # 목록에 상세 설명이 없는 언어 버전: 수정 시각이 같으면 이미 받아 둔 내용을 유지
                p = dict(p, content=o["content"] if str(o.get("edit_time")) == str(p.get("edit_time")) else None)
            if o and p.get("content") is not None and o.get("_local") and o.get("content") != p.get("content") and to_int(o.get("edit_time")) >= to_int(p.get("edit_time")):
                out.append(o)
            else:
                out.append(p)
        if same:
            self.merged = out
        self.write_cache(out, shop)

    def save_cache_async(self):
        items, shop = list(self.products), self.shop
        threading.Thread(target=lambda: self.write_cache(items, shop), daemon=True).start()

    def set_products(self, items):
        self.products = items
        self.by_no = {str(p["no"]): p for p in items}
        before = set(self.checked)
        self.checked &= set(self.by_no)
        self.rebuild_category_options()
        self.refresh_list()
        if self.checked != before:
            self.sync_mode()

    # ================= 목록 / 체크박스 =================
    def run_search(self):
        """Enter / 돋보기 버튼 / 카테고리 선택 시에만 검색을 실행한다(입력 중에는 목록을 흔들지 않음)."""
        self.applied = self.search.get().strip()
        self.refresh_list()

    def _toggle_clear(self):
        if self.search.get():
            self.clear_btn.place(relx=1.0, x=-66, rely=0.5, anchor="e")
        else:
            self.clear_btn.place_forget()

    def clear_search(self):
        self.search.set("")
        self.run_search()
        self.search_entry.focus_set()

    def reset_filters(self):
        self.search.set("")
        self.reset_category()

    def reset_category(self):
        self.cat_top = self.cat_sub = None
        self.cat_top_box.current(0)
        self.img_filter_key = "all"
        self.img_box.current(0)
        self._fill_sub_box()
        self._apply_cat()

    def on_img_filter(self, _e=None):
        self.img_filter_key = IMG_FILTERS[self.img_box.current()][0]
        self.img_box.selection_clear()
        if self.img_filter_key in ("map_todo", "map_new") and not self.thumb_map:
            if TABLE_FILE.exists() and self.shop["id"] == "KR":
                return self.load_master_table(then=self._apply_cat)  # 기준 매칭표를 읽은 뒤 필터 적용
            self.show_banner("warn", "기준 매칭표가 아직 없어요. 상품을 체크하고 [선택한 N개 썸네일 교체]에서 [매칭표 만들기…]로 만든 뒤 다시 골라 주세요.", auto=8000)
        self._apply_cat()

    def _thumb_done_nos(self):
        """이 프로그램으로 썸네일을 교체해서 적용한 상품번호(되돌린 작업은 제외)."""
        done = set()
        for j in load_jobs():
            if j.get("kind") != "thumb" or j.get("undone") or j.get("undo_of"):
                continue
            for g in j.get("groups") or []:
                if g.get("shop") == self.shop["id"]:
                    done |= {str(a["no"]) for a in g.get("applied") or []}
        return done

    def _img_pass(self):
        """이미지 필터를 통과하는지 판정하는 함수(필터가 없으면 None)."""
        k = self.img_filter_key
        if k == "all":
            return None
        if k == "multi":
            return lambda no, p: len(p.get("images") or []) >= 2
        if k == "none":
            return lambda no, p: not (p.get("images") or [])
        done = self._thumb_done_nos()
        if k == "replaced":
            return lambda no, p: no in done
        if k == "unreplaced":
            return lambda no, p: no not in done
        if k == "map_new":  # 매칭표에 없는 새 차종 상품
            ids = ((self.thumb_map or {}).get("info") or {}).get("ids", set())
            return lambda no, p: "[No." in p.get("name", "") and no not in ids
        state = ((self.thumb_map or {}).get("info") or {}).get("state") or {}
        if state:  # 기준 매칭표: 파일명이 정해진 상품 중 지금 이미지가 표를 만든 때와 같으면(어디서든 안 바꿨으면) 교체 필요
            return lambda no, p: no in state and state[no][0] not in ("파일명 미지정", "쇼핑몰에 없음") and (not state[no][1] or thumb_hash(p) == state[no][1])
        todo = {n for ns in ((self.thumb_map or {}).get("map") or {}).values() for n in ns}  # 기준 표가 아니면 작업 내역으로 대신 판단
        return lambda no, p: no in todo and no not in done

    def toggle_filter_panel(self):
        if self.filter_panel.winfo_ismapped():
            self.filter_panel.pack_forget()
        else:
            self.filter_panel.pack(fill="x", padx=16, pady=(0, 8), before=self.btn_row)
        self._update_filter_ui()

    def close_filter_panel(self):
        if self.filter_panel.winfo_ismapped():
            self.filter_panel.pack_forget()
            self._update_filter_ui()

    def _update_filter_ui(self):
        """필터 아이콘 색(열림/적용 중이면 파랑)과 요약 칩 표시를 갱신."""
        active = self.cat_top is not None or self.img_filter_key != "all"
        opened = self.filter_panel.winfo_ismapped()
        self.filter_btn.config(image=self.img_filter_on if (active or opened) else self.img_filter)
        if active and not opened:
            parts = []
            if self.cat_top is not None:
                kids = self.cat_top.get("list") or []
                sub = next((k["name"] for k in kids if k["code"] == self.cat_sub), None)
                parts.append(f"카테고리: {self.cat_top['name']}" + (f" › {sub}" if sub else ""))
            if self.img_filter_key != "all":
                parts.append("이미지: " + dict(IMG_FILTERS)[self.img_filter_key])
            self.chip_text.config(text=" · ".join(parts))
            self.chip_row.pack(fill="x", padx=16, pady=(0, 8), before=self.btn_row)
        else:
            self.chip_row.pack_forget()

    def on_cat_top(self, _e=None):
        i = self.cat_top_box.current()
        self.cat_top = self.cat_tree[i - 1] if 0 < i <= len(self.cat_tree) else None
        self.cat_sub = None
        self.cat_top_box.selection_clear()
        self._fill_sub_box()
        self._apply_cat()

    def on_cat_sub(self, _e=None):
        i = self.cat_sub_box.current()
        kids = (self.cat_top or {}).get("list") or []
        self.cat_sub = kids[i - 1]["code"] if 0 < i <= len(kids) else None
        self.cat_sub_box.selection_clear()
        self._apply_cat()

    def _fill_sub_box(self):
        """상위 카테고리에 하위가 있으면 하위 드롭다운을 켜고, 없으면 끈다."""
        kids = (self.cat_top or {}).get("list") or []
        if kids:
            self.cat_sub_box.config(state="readonly", values=["하위 전체"] + [k["name"] for k in kids])
            self.cat_sub_box.current(0)
        else:
            self.cat_sub_box.config(state="disabled", values=[])
            self.cat_sub_var.set("하위 카테고리" if self.cat_top is None else "하위 없음")

    def _calc_codes(self):
        if self.cat_top is None:
            return None
        if self.cat_sub:
            return {self.cat_sub}
        return {self.cat_top["code"]} | {k["code"] for k in self.cat_top.get("list") or []}

    def _apply_cat(self):
        self.cat_codes = self._calc_codes()
        self._update_filter_ui()
        self.run_search()  # 입력창에 적은 검색어도 함께 적용

    def apply_categories(self, cats, gen=None):
        if gen is not None and gen != self.shop_gen:
            return
        if cats:
            self.cat_tree = cats
            self.rebuild_category_options()

    def rebuild_category_options(self):
        """상위 카테고리 드롭다운을 다시 채우고, 이전 선택(상위/하위)을 유지한다."""
        top_code = self.cat_top["code"] if self.cat_top else None
        sub_code = self.cat_sub
        self.cat_top_box.config(values=["전체 카테고리"] + [t["name"] for t in self.cat_tree])
        self.cat_top = next((t for t in self.cat_tree if t["code"] == top_code), None)
        self.cat_top_box.current(self.cat_tree.index(self.cat_top) + 1 if self.cat_top else 0)
        self._fill_sub_box()
        kids = (self.cat_top or {}).get("list") or []
        idx = next((i for i, k in enumerate(kids) if k["code"] == sub_code), None)
        if idx is not None:
            self.cat_sub = sub_code
            self.cat_sub_box.current(idx + 1)
        else:
            self.cat_sub = None
        self.cat_codes = self._calc_codes()
        self._update_filter_ui()

    def row_values(self, p):
        return (str(p["no"]), p["name"])

    def row_image(self, no):
        return self.img_on if no in self.checked else self.img_off

    def row_tags(self, no):
        """행 배경: 키보드로 가리킴 > 지금 열린 상품 > 일괄 수정 대상으로 체크됨. 체크 여부는 앞의 체크박스 모양으로도 알 수 있다."""
        if no == self._kb_row:
            return ("kb",)
        if no == self.cur_no:
            return ("cur",)
        return ("chk",) if no in self.checked else ()

    def refresh_list(self):
        tokens = self.applied.lower().split()  # 여러 단어는 모두 포함(AND), 번호는 앞자리 일치
        codes = self.cat_codes
        img_pass = self._img_pass()
        self.tree.delete(*self.tree.get_children())
        for p in self.products:
            no = str(p["no"])
            if codes and not (set(p.get("categories") or []) & codes):
                continue
            if img_pass and not img_pass(no, p):
                continue
            if tokens:
                name = str(p["name"]).lower()
                if not all(t in name or no.startswith(t) for t in tokens):
                    continue
            self.tree.insert("", "end", iid=no, values=self.row_values(p), image=self.row_image(no), tags=self.row_tags(no))
        if self.tree.get_children() or not self.products:
            self.empty_list.place_forget()
        else:
            if img_pass:
                msg = "이 이미지 조건에 맞는 상품이 없어요.\n필터의 이미지 항목을 바꿔 보세요."
            elif self.applied and codes:
                msg = f"‘{self.applied}’에 맞는 상품이 이 카테고리에 없어요.\n다른 검색어를 입력하거나 카테고리를 바꿔 보세요."
            elif self.applied:
                msg = f"‘{self.applied}’에 맞는 상품이 없어요.\n상품명 일부나 번호만 입력해 보세요."
            else:
                msg = "이 카테고리에는 상품이 없어요."
            self.empty_list.config(text=msg)
            self.empty_list.place(relx=0.5, rely=0.3, anchor="center")
        self.update_count()

    def _tree_hover(self, e):
        row, col = self.tree.identify_row(e.y), self.tree.identify_column(e.x)
        self.tree.config(cursor="hand2" if row else "")
        if (row, col) != self._tip_key:  # 다른 칸으로 옮겨가면 툴팁 갱신
            self._hide_name_tip()
            self._tip_key = (row, col)
            if row and col in ("#2", "#1"):
                self._tip_job = self.after(400, lambda: self._show_name_tip(row, e.x_root, e.y_root))

    def _show_name_tip(self, row, x, y):
        p = self.by_no.get(row)
        if not p:
            return
        self._tip_win = tk.Toplevel(self)
        self._tip_win.wm_overrideredirect(True)
        self._tip_win.wm_geometry(f"+{x + 12}+{y + 20}")
        tk.Label(self._tip_win, text=f"{row} · {p['name']}", bg=C["text"], fg="#FFFFFF", font=F_BODY, padx=10, pady=6,
                 wraplength=560, justify="left").pack()
        pic = tk.Label(self._tip_win, bg=C["text"], fg="#FFFFFF", font=F_SMALL, padx=10)
        pic.pack(pady=(0, 8))
        self._tip_image(row, pic)

    def _tip_image(self, no, lbl):
        """목록 마우스 오버 툴팁에 지금 썸네일(대표 이미지)을 보여 준다. 처음 한 번만 받아 와 저장해 둔다."""
        urls = img_urls(self.by_no.get(no) or {})
        if not urls:
            return lbl.config(text="(이미지 없음)")
        u = urls[0]
        if u in self._tip_imgs:
            return lbl.config(image=self._tip_imgs[u])
        lbl.config(text="썸네일 불러오는 중…")

        def work():
            import base64
            import io
            import urllib.request
            from PIL import Image
            data = urllib.request.urlopen(urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"}), timeout=10).read()
            im = Image.open(io.BytesIO(data)).convert("RGB")
            im.thumbnail((180, 180))
            buf = io.BytesIO()
            im.save(buf, "PNG")
            return base64.b64encode(buf.getvalue())

        def done(png):
            if len(self._tip_imgs) > 300:
                self._tip_imgs.clear()
            self._tip_imgs[u] = tk.PhotoImage(data=png)
            if lbl.winfo_exists():
                lbl.config(text="", image=self._tip_imgs[u])

        def fail(_e):
            if lbl.winfo_exists():
                lbl.config(text="(썸네일을 불러오지 못했어요)")

        self.spawn(work, done, fail)

    def _hide_name_tip(self, _e=None):
        if self._tip_job:
            self.after_cancel(self._tip_job)
            self._tip_job = None
        if self._tip_win:
            self._tip_win.destroy()
            self._tip_win = None
        self._tip_key = None

    def paint_rows(self, nos):
        for no in nos:
            if self.tree.exists(no):
                self.tree.item(no, image=self.row_image(no), tags=self.row_tags(no))

    def change_checks(self, new):
        """일괄 수정 대상(체크)만 바꾼다. 체크해도 열려 있는 화면은 바뀌지 않고, 일괄 수정은 ‘선택한 N개 일괄 수정’ 버튼으로 시작한다."""
        new = set(new)
        if new == self.checked:
            return False
        if self.busy:
            self.show_banner("warn", "적용하는 중에는 선택을 바꿀 수 없어요. 작업이 끝난 뒤 다시 시도해 주세요.", auto=5000)
            return False
        changed = self.checked ^ new
        self.checked = new
        self.paint_rows(changed)
        self.update_count()
        self.sync_mode()
        return True

    def _clear_plans(self):
        self.plan, self.extra_plans, self.extra_src, self.view_items = [], {}, {}, []
        self.plan_delete, self.plan_mode, self.plan_skipped, self.plan_sec = [], None, [], None

    def _plan_total(self):
        return len(self.plan) + sum(len(v) for v in self.extra_plans.values())

    def sync_mode(self):
        """체크가 바뀐 뒤 처리. 개별 수정·빈 화면은 체크와 무관하고, 일괄 수정·썸네일 교체 중일 때만 대상이 바뀐 것을 반영한다."""
        if self.view == "thumb":
            return self._thumb_update()
        if self.view != "bulk" or self.step_no == 4:  # 적용 결과 화면은 선택이 바뀌어도 그대로 둔다
            return
        if not self.checked:
            return self.cancel_bulk()
        self._update_bulk_header()
        if self.step_no > 1:  # 대상이 바뀌면 이전 변경 결과는 무효
            self._clear_plans()
            self.go_step(1)
            self.show_banner("warn", "선택한 상품이 바뀌어서 변경 결과 확인을 처음부터 다시 해야 해요.", auto=6000)
        else:
            self.refresh_actions()

    def close_product(self):
        old, self.cur_no = self.cur_no, None
        if old:
            self.paint_rows({old})

    def _reveal(self, no):
        """목록에서 그 상품이 화면 밖에 있으면 가운데쯤으로 스크롤한다(이미 보이면 움직이지 않음)."""
        if not self.tree.exists(no):
            return
        if self.tree.bbox(no):
            return
        order = self.tree.get_children()
        i, n = order.index(no), len(order)
        rows = max(self.tree.winfo_height() // ROW_H - 1, 1)
        self.tree.yview_moveto(max(i - rows // 2, 0) / max(n, 1))

    def open_from_list(self, no):
        """목록에서 상품명(행)을 눌렀을 때: 그 상품의 상세페이지를 연다. 체크 상태는 건드리지 않는다."""
        if self.busy:
            return self.show_banner("warn", "적용하는 중에는 다른 상품을 열 수 없어요. 작업이 끝난 뒤 다시 시도해 주세요.", auto=5000)
        if self.in_product() and self.cur_no == no:
            if self.view == "thumb":  # 같은 상품을 다시 누르면 상세페이지 탭으로
                self.go_tab("detail")
            return
        if self.in_product() and self.is_dirty() and not self.ask(
                "수정한 내용이 아직 적용되지 않았어요", "다른 상품을 열면 지금까지 수정한 내용이 사라져요.", ok="버리고 열기", cancel="계속 수정하기", primary_is_ok=False):
            return
        if self.thumb_dirty() and not self.ask(
                "입력한 이미지 주소가 아직 적용되지 않았어요", "다른 상품을 열면 입력한 내용이 사라져요.", ok="버리고 열기", cancel="계속 입력하기", primary_is_ok=False):
            return
        self._clear_plans()
        self.open_product(no)

    def reset_bulk_inputs(self):
        """새 일괄 수정을 시작할 때 이전에 입력한 방식·규칙·영역·적용할 마켓을 모두 처음 상태로 되돌린다."""
        self.mode_var.set("replace")
        self.t1.delete("1.0", "end")
        self.t2.delete("1.0", "end")
        self.clear_rules()
        self.sec_keys, self.sec_action = set(), "replace"
        self.target_sel, self.other_scope = set(), "same_no"
        self.include_cur = True
        self.on_mode()

    def start_bulk(self, keep_inputs=False):
        """‘선택한 N개 일괄 수정’: 체크한 상품을 대상으로 일괄 수정 1단계를 연다.
        입력값은 처음 상태로 비우고 시작한다(‘건너뜀·실패 다시 선택’에서만 keep_inputs=True로 이어서 쓴다)."""
        if self.busy or not self.checked or (self.view == "bulk" and self.step_no != 4):
            return
        if self.in_product() and self.is_dirty() and not self.ask(
                "수정한 내용이 아직 적용되지 않았어요", "일괄 수정으로 넘어가면 지금까지 수정한 내용이 사라져요.", ok="버리고 일괄 수정", cancel="계속 수정하기", primary_is_ok=False):
            return
        if self.thumb_dirty() and not self.ask(
                "입력한 이미지 주소가 아직 적용되지 않았어요", "일괄 수정으로 넘어가면 입력한 내용이 사라져요.", ok="버리고 일괄 수정", cancel="계속 입력하기", primary_is_ok=False):
            return
        self.hide_banner()
        self.close_product()
        self._clear_plans()
        self.step_no, self.last_result = 1, None
        if not keep_inputs:
            self.reset_bulk_inputs()
        self._update_bulk_header()
        self.go_step(1)
        self.show_view("bulk")

    def update_count(self):
        n = len(self.checked)
        if getattr(self, "stepbar", None) is not None and self.view == "bulk":
            self._update_nav()
        self.sel_label.config(text=f"{n:,}개 선택됨")
        self.rail_count.config(text=f"선택\n{n:,}" if n else "")
        if n:
            editing = self.view == "bulk" and self.step_no != 4
            # 일괄 수정 중에는 같은 버튼이 ‘지금 하는 일’을 알려 주고 다시 누를 수 없게 한다(대상은 체크로 계속 바꿀 수 있음)
            self.btn_bulk.config(text=f"일괄 수정 중 · 대상 {n:,}개" if editing else f"선택한 {n:,}개 상세페이지 일괄 수정",
                                 state="disabled" if editing else "normal",
                                 style="Secondary.TButton" if self.view == "thumb" else "Primary.TButton")  # 썸네일 화면에서는 작업 영역의 주 버튼이 눈에 띄도록
            t_on = self.view == "thumb" and self.thumb_mode == "bulk"
            t_n = len({no for no, _ in self.thumb_rows}) or n  # 폴더 찾기·번호 줄을 입력했으면 실제로 적용될 개수
            self.btn_bulk_thumb.config(text=f"썸네일 교체 중 · 적용 대상 {t_n:,}개" if t_on else f"선택한 {n:,}개 썸네일 교체",
                                       state="disabled" if t_on else "normal")
            self.sel_bar.pack(side="bottom", fill="x", padx=16, pady=(8, 0), after=self.sel_bar_foot)
        else:
            self.sel_bar.pack_forget()
        shown, total = len(self.tree.get_children()), len(self.products)
        active = bool(self.applied or self.cat_codes or self.img_filter_key != "all")
        self.list_foot.config(text=f"검색 결과 {shown:,}개 · 전체 {total:,}개" if active else f"전체 {total:,}개")
        if active:
            self.btn_reset.pack(side="right")
        else:
            self.btn_reset.pack_forget()

    def _set_kb(self, no):
        old, self._kb_row = self._kb_row, no
        self.paint_rows({n for n in (old, no) if n})

    def _tree_move(self, d):
        order = self.tree.get_children()
        if order:
            cur = self._kb_row if self._kb_row in order else None
            i = 0 if cur is None else max(0, min(order.index(cur) + d, len(order) - 1))
            self._set_kb(order[i])
            self.tree.see(order[i])
        return "break"

    def _tree_key_check(self):
        if self._kb_row:
            self.change_checks(self.checked ^ {self._kb_row})
        return "break"

    def _tree_key_open(self):
        if self._kb_row:
            self.open_from_list(self._kb_row)
        return "break"

    def on_tree_click(self, e):
        self.tree.focus_set()
        if self.tree.identify_region(e.x, e.y) not in ("tree", "cell"):
            return None
        iid = self.tree.identify_row(e.y)
        if not iid:
            return None
        if self.tree.identify_column(e.x) != "#0":  # 상품명·번호 칸: 그 상품 열기
            self.open_from_list(iid)
            return "break"
        order = self.tree.get_children()
        state = iid not in self.checked
        if (e.state & 0x1) and self.last_click in order:  # Shift: 범위 체크
            i, j = sorted((order.index(self.last_click), order.index(iid)))
            targets = order[i:j + 1]
        else:
            targets = (iid,)
        new = set(self.checked)
        for n in targets:
            (new.add if state else new.discard)(n)
        self.last_click = iid
        self.change_checks(new)
        return "break"

    def select_visible(self, state):
        order = set(self.tree.get_children())
        if order:
            self.change_checks(self.checked | order if state else self.checked - order)

    def toggle_visible(self):
        order = self.tree.get_children()
        self.select_visible(not all(n in self.checked for n in order))

    def uncheck_all(self):
        self.change_checks(set())

    def pick_by_category(self):
        """‘카테고리로 선택…’: 카테고리 트리에서 체크한 카테고리의 상품을 한꺼번에 일괄 수정 대상으로 만든다(검색·필터와 무관하게 전체 상품 기준)."""
        if self.busy:
            return self.show_banner("warn", "적용하는 중에는 선택을 바꿀 수 없어요. 작업이 끝난 뒤 다시 시도해 주세요.", auto=5000)
        if not self.cat_tree:
            return self.show_banner("warn", "카테고리 목록을 아직 받지 못했어요. 상품 목록을 새로고침한 뒤 다시 눌러 주세요.", auto=6000)
        new = CategoryPicker(self, self.cat_tree, self.products, self.checked).result
        if new is None or not self.change_checks(new):
            return
        hidden = len(new - set(self.tree.get_children()))
        if hidden:  # 검색·필터 때문에 목록에 안 보이는 상품까지 선택됐음을 알려 준다
            self.show_banner("ok", f"{len(new):,}개를 선택했어요. 그중 {hidden:,}개는 지금 검색·필터 때문에 목록에 보이지 않아요.",
                             actions=(("검색 조건 지우기", self.reset_filters),), auto=8000)

    # ================= 화면 전환 / 하단 액션 바 =================
    def show_view(self, name):
        self.view = name
        {"empty": self.f_empty, "single": self.f_single, "bulk": self.f_bulk, "thumb": self.f_thumb}[name].tkraise()
        if name == "empty":
            self.refresh_recent()
        self.update_count()
        self.refresh_actions()

    def set_actions(self, info, sec=None, back=None, pri=None):
        self.act_info.config(text=info)
        for b, spec in ((self.btn_sec, sec), (self.btn_back, back), (self.btn_pri, pri)):
            b.pack_forget()
            if spec:
                text, cmd, enabled = spec
                b.config(text=text, command=cmd, state="normal" if enabled else "disabled")
        for b, spec in ((self.btn_sec, sec), (self.btn_back, back), (self.btn_pri, pri)):
            if spec:
                b.pack(side="left", padx=(0, 8) if b is not self.btn_pri else 0)

    def _update_tabs(self):
        """상품 탭·일괄 단계 줄(작업면 맨 위)을 지금 화면에 맞게 갱신한다."""
        self._update_nav()

    def _refresh_act_market(self):
        """적용 막대의 마켓 영역. 상품 상세 설명·썸네일 이미지 화면에서 ‘수정사항 적용 마켓’ 체크(여러 개 가능)가 보인다. 보고 수정할 마켓 전환(한국|미국|일본)은 헤더와 상품 제목 위 ‘수정 화면’에 있다."""
        thumb = self.view in ("thumb", "single")
        sig = (thumb, self.shop["id"], tuple(sorted(self.t_markets)) if thumb else (), C["surface"], tuple(self.shop_ready(sh) for sh in self.shops))
        if sig == self._act_sig:
            return
        self._act_sig = sig
        for w in self.act_chips.winfo_children():
            w.destroy()
        if not thumb:
            self.act_chips.pack_forget()
            return
        self.act_chips.pack(side="left")
        tk.Label(self.act_chips, text="수정사항 적용 마켓", font=F_SMALL, bg=C["surface"], fg=C["text2"]).pack(side="left", padx=(0, 10))
        for sh in self.shops:
            sid = sh["id"]
            if not self._same_group(sh):
                continue  # 상품번호가 다른 별도 몰(B2B)은 같이 적용 대상이 아니다
            if sid == self.shop["id"]:
                self._market_chip(self.act_chips, f"{sh['name']} · 지금 보는 마켓", sid in self.t_markets, True, lambda sid=sid: self._toggle_t_market(sid))
            elif not self.shop_ready(sh):
                self._market_chip(self.act_chips, f"{sh['name']} · {'미연결' if sh.get('kind') == 'unit' else '미등록'}", False, False)
            elif self._cache_time(sh) is None:
                self._market_chip(self.act_chips, f"{sh['name']} · 저장본 없음", False, False)  # 같은 상품번호를 찾으려면 그 마켓을 한 번 열어 상품 정보를 저장해 둬야 한다
            else:
                self._market_chip(self.act_chips, sh["name"], sid in self.t_markets, True, lambda sid=sid: self._toggle_t_market(sid))

    def _toggle_t_market(self, sid):
        self.t_markets ^= {sid}
        self.refresh_actions()

    def refresh_actions(self):
        self._update_tabs()
        self._refresh_act_market()
        if self.busy:
            return
        if self.view == "empty":  # 할 일이 없는 빈 화면에서는 빈 액션 바를 숨겨 시선을 목록으로 돌린다
            self.set_actions("", None, None, None)
            self.act_bar.grid_remove()
            return
        self.act_bar.grid()
        if self.view == "single":
            d = self.is_dirty()
            self.set_actions(("변경 사항이 있어요 · 아직 적용 전이에요" if d else "변경 사항 없음") + self.single_note if self.t_markets else "⚠ 수정사항 적용 마켓을 골라 주세요",
                             sec=("수정 취소", self.reset_single, d), pri=("쇼핑몰에 적용", self.apply_single, d and bool(self.t_markets)))
        elif self.view == "thumb":
            n = len(self.thumb_rows)
            mk = "·".join(sh["name"] for sh in self.shops if sh["id"] in self.t_markets)
            go = n > 0 and bool(self.t_markets)
            where = "아직 적용 전이에요" if mk else "⚠ 적용할 마켓을 골라 주세요"  # 마켓은 옆의 체크 박스에 보이므로 안내 줄은 짧게
            if self.thumb_mode == "product":
                self.set_actions(f"이 상품의 이미지가 바뀌어요 · {where}" if n else "새 이미지 파일을 고르면 바뀔 결과를 미리 보여 드려요",
                                 sec=("새 이미지 지우기", self.clear_thumb_input, self.thumb_dirty()),
                                 pri=("쇼핑몰에 이미지 적용", lambda: self.apply_thumbs(list(self.thumb_rows)), go))
            else:
                self.set_actions(f"{n:,}개 상품의 이미지가 바뀌어요 · {where}" if n else "폴더에서 이미지를 찾으면 바뀔 결과를 미리 보여 드려요",
                                 sec=("썸네일 교체 닫기", self.close_thumbs, True),
                                 pri=(f"쇼핑몰에 {n:,}개 적용" if n else "쇼핑몰에 적용", lambda: self.apply_thumbs(list(self.thumb_rows)), go))
        else:
            n = len(self.checked)
            if self.step_no == 1:
                self.set_actions(f"선택한 {n}개 상품에 적용돼요", sec=("일괄 수정 닫기", self.cancel_bulk, True),
                                 pri=("다음: 변경 결과 확인", self.bulk_preview, n > 0))
            elif self.step_no == 2:
                self.set_actions(f"{self._plan_total():,}개 상품이 바뀌어요 · 아직 쇼핑몰에는 적용 전이에요", sec=("일괄 수정 닫기", self.cancel_bulk, True),
                                 back=("이전", lambda: self.go_step(1), True), pri=("다음: 적용 확인", lambda: self.go_step(3), self._plan_total() > 0))
            elif self.step_no == 3:
                self.set_actions("적용 전 원본은 자동으로 백업돼요", sec=("일괄 수정 닫기", self.cancel_bulk, True),
                                 back=("이전", lambda: self.go_step(2), True), pri=(f"쇼핑몰에 {self._plan_total():,}개 적용", self.apply_bulk, self._plan_total() > 0))
            else:  # 4: 적용 결과
                r = self.last_result or {}
                redo = r.get("redo") or []
                job = r.get("job")
                can_undo = bool(job and job_counts(job)[0] and not job.get("undone"))
                self.set_actions(r.get("info", ""),
                                 sec=("이번 작업 되돌리기", lambda: self.undo_job(job["id"]), can_undo) if job else None,
                                 back=(f"건너뜀·실패 {len(redo)}개 다시 선택", self.reselect_failed, True) if redo else None,
                                 pri=("결과 닫기", self.close_result, True))

    def primary_action(self):
        if self.busy:
            return
        if self.btn_pri.winfo_ismapped() and str(self.btn_pri.cget("state")) == "normal":
            self.btn_pri.invoke()

    # ================= 개별 수정 =================
    single_note = ""

    def get_text(self):
        if self.sec_mode:  # 영역별 편집: 영역 코드를 순서대로 이어 붙이면 전체 상세페이지
            return "".join(it["text"].get("1.0", "end-1c") for it in self.sec_items)
        return self.editor.get("1.0", "end-1c")

    def is_dirty(self):
        return self.cur_no is not None and self.get_text() != self.orig_text

    def set_badge(self, kind):
        txt, fg, bg = {"saved": ("저장됨", C["text2"], C["bg"]), "dirty": ("수정 중", C["warn"], C["warn_bg"]), "done": ("적용 완료", C["ok"], C["ok_bg"])}[kind]
        self.badge.config(text=txt, fg=fg, bg=bg)

    def set_editor(self, text):
        prod = self.by_no.get(self.cur_no) if self.cur_no else None
        secs = split_sections(text) if prod and is_optic(prod) else None  # 옵틱글래스 + 영역 주석이 있을 때만 영역별 편집
        if secs:
            self._show_sections(secs)
            return
        self._set_code_mode(False)
        self.editor.config(state="normal")
        self.editor.delete("1.0", "end")
        self.editor.insert("1.0", text)
        self.editor.edit_reset()
        self.editor.edit_modified(False)
        highlight_widget(self.editor)

    def open_product(self, no):
        self.hide_banner()
        prev, self.cur_no = self.cur_no, no
        self.thumb_mode, self.thumb_cur = "product", no  # 이 상품의 썸네일 탭
        if prev != no:
            self.t_text.delete("1.0", "end")  # 다른 상품의 썸네일 입력은 가져오지 않는다
            self.thumb_rows = []
            self.t_markets = {self.shop["id"]}  # 수정사항 적용 마켓 기본값: 지금 보는 마켓
        self.paint_rows({n for n in (prev, no) if n})
        self._reveal(no)  # 지금 열린 상품이 목록 어디에 있는지 보이게
        p = self.by_no[no]
        self.orig_text = p.get("content") or ""
        self.s_title.config(text=p["name"])
        shop, gen = self.shop, self.shop_gen
        self.s_sub.config(text=self._sub(no, "최신 내용 확인 중…"))
        self.single_note = ""
        self.set_badge("saved")
        self.show_view("single")
        self.update_idletasks()  # 새 화면 틀을 먼저 그린 뒤 무거운 내용을 채운다
        self._balance_single()
        self.set_editor(self.orig_text)
        loading = p.get("content") is None  # 미국·일본: 목록에 상세 설명이 없어 이 상품을 처음 열 때 받아 온다
        if loading:
            self.editor.config(state="disabled")
            self.s_sub.config(text=self._sub(no, "상세 설명을 불러오는 중…"))
        self.render_single()

        def done(fresh):
            if self.cur_no != no or gen != self.shop_gen:
                return
            if loading or (fresh.get("content") or "") != self.orig_text:
                fresh["_local"] = self.by_no[no].get("_local", False)
                self.by_no[no].update(fresh)
                if loading or not self.is_dirty():
                    self.orig_text = fresh.get("content") or ""
                    self.set_editor(self.orig_text)
                    self.render_single()
                    if not loading:
                        self.show_banner("ok", "아임웹의 최신 내용으로 갱신했어요.", auto=5000)
            self.s_sub.config(text=self._sub(no, f"최신 내용 확인됨 ({datetime.now():%H:%M})"))
            self.refresh_actions()

        self.spawn(lambda: self.get_client(shop).get_product(no), done,
                   lambda e: self.s_sub.config(text=self._sub(no, "상세 설명을 불러오지 못했어요 (다시 열어 주세요)" if loading else "최신 확인 실패 (저장된 내용 표시 중)")) if gen == self.shop_gen else None)

    def on_modified(self, e=None):
        w = getattr(e, "widget", None) or self.editor
        if not w.edit_modified():
            return
        w.edit_modified(False)
        job = self._hl_jobs.pop(w, None)
        if job:
            self.after_cancel(job)
        self._hl_jobs[w] = self.after(150, lambda w=w: (self._hl_jobs.pop(w, None), highlight_widget(w)))  # 입력이 잠깐 멈추면 색을 다시 칠한다
        if self.cur_no is None:
            return
        self.set_badge("dirty" if self.is_dirty() else "saved")
        self.refresh_actions()
        if self._render_job:
            self.after_cancel(self._render_job)
        self._render_job = self.after(350, lambda: self.render_single(placeholder=False, delay=0))  # 입력이 0.35초 멈추면 화면 자동 갱신

    def render_single(self, placeholder=True, delay=40):
        """미리보기는 무거워서, 먼저 안내 문구로 화면을 즉시 갱신하고 잠시 뒤 실제 내용을 그린다."""
        if self.view_mode.get() == "diff":
            self._draw_single_diff()
            return
        if not (self.views_ready and self.cur_no):
            return
        if self._draw_job:
            self.after_cancel(self._draw_job)
        if placeholder:
            self.single_view.load_html(PLACEHOLDER.format("화면을 불러오는 중…"))
        self._draw_job = self.after(delay, self._draw_single)

    def _draw_single_diff(self):
        if self.cur_no:
            self.single_diff.show(self.orig_text, self.get_text())

    def _draw_single(self):
        self._draw_job = None
        if not self.cur_no:
            return
        try:
            pos = self.single_view.html.yview()[0]  # 직접 고칠 때 스크롤 위치 유지
        except Exception:
            pos = 0
        if self.sec_mode:
            self._refresh_sections()
            parts = [(it["sec"]["key"], it["sec"]["title"], it["text"].get("1.0", "end-1c")) for it in self.sec_items]
            src = annotate_sections(parts, [it["shown"] for it in self.sec_items])
        else:
            src = self.get_text()
        self.single_view.load_html(FIT_CSS + src)
        if pos:
            self.after(250, lambda: self.single_view.yview_moveto(pos))

    def pretty_single(self):
        if not self.cur_no:
            return
        if self.sec_mode:
            for it in self.sec_items:
                t = it["text"]
                new = pretty_html(t.get("1.0", "end-1c"))
                t.delete("1.0", "end")
                t.insert("1.0", new)
            self._refresh_sections()
            return
        text = pretty_html(self.get_text())
        self.editor.delete("1.0", "end")
        self.editor.insert("1.0", text)

    def reset_single(self):
        if self.cur_no and self.is_dirty():
            self.set_editor(self.orig_text)
            self.set_badge("saved")
            self.refresh_actions()
            self.render_single()

    def open_shop(self):
        if not self.cur_no:
            return
        url = self.shop_url(self.cur_no)
        if url:
            os.startfile(url)
        else:
            self.show_banner("warn", f"{self.shop['name']} 몰의 상품 페이지 주소가 아직 등록되지 않았어요. 상단 ‘몰 설정’에서 등록해 주세요.", auto=6000)

    def apply_single(self):
        """상품 1개의 상세페이지 수정을 적용한다. ‘수정사항 적용 마켓’에 다른 마켓도 체크했다면, 그 마켓의 내용 전체를 덮어쓰지 않고
        내가 고친 부분(바뀐 구간)만 그 마켓 내용에서 찾아 같이 바꾼다(못 찾으면 그 마켓은 건너뜀)."""
        if not self.is_dirty():
            return
        no, old, new = self.cur_no, self.orig_text, self.get_text()
        shop, gen = self.shop, self.shop_gen
        sel = [sh for sh in self.shops if sh["id"] in self.t_markets and self._same_group(sh)]
        if not sel:
            return self.show_banner("warn", "수정사항을 적용할 마켓을 한 곳 이상 골라 주세요(위쪽 ‘수정사항 적용 마켓’).", auto=6000)
        cur_in = any(sh["id"] == shop["id"] for sh in sel)
        others = [sh for sh in sel if sh["id"] != shop["id"]]
        hunks = text_hunks(old, new) if others else []
        plan = {}  # 다른 마켓: 저장해 둔 내용으로 미리 해 본 결과 {마켓ID: (새 내용 또는 None, 못 적용한 이유)}
        for sh in others:
            p = {str(x["no"]): x for x in self._load_shop_products(sh)}.get(no)
            plan[sh["id"]] = (None, "이 마켓에 같은 상품번호의 상품이 없어요") if p is None else apply_hunks(p.get("content") or "", hunks)
        lines = ([f"· {shop['name']}: 지금 수정한 내용 전체"] if cur_in else [])
        for sh in others:
            nc, why = plan[sh["id"]]
            lines.append(f"· {sh['name']}: " + (f"고친 {len(hunks)}곳을 그 마켓의 내용에서 찾아 같이 바꿔요(나머지 내용은 그대로)" if nc is not None else f"⚠ 건너뛰어요 — {why}"))
        if not cur_in and not any(plan[sh["id"]][0] is not None for sh in others):
            return self.show_banner("err", "선택한 마켓 어디에도 이 수정을 적용할 수 없어요: " + " / ".join(f"{sh['name']} {plan[sh['id']][1]}" for sh in others))
        where = "·".join(sh["name"] for sh in sel)
        if not self.ask(f"‘{self.by_no[no]['name']}’의 수정사항을 {where} 몰에 적용할까요?",
                        "\n".join(lines) + "\n\n적용 전 원본은 마켓마다 자동으로 백업돼요. 적용한 뒤에도 ‘되돌리기’로 이전 상태로 복구할 수 있어요.", ok="적용하기", cancel="취소"):
            return
        backup = self.write_backup([self.by_no[no]], f"{no}") if cur_in else None

        def work():
            res, fresh = {}, None
            if cur_in:
                c = self.get_client(shop)
                fresh = c.get_product(no)
                if (fresh.get("content") or "") != old:
                    raise ImwebError("그 사이 아임웹에서 이 상품이 수정됐어요. 덮어쓰지 않도록 중단했어요. 상품을 다시 열어 최신 내용을 확인해 주세요.")
                c.update_product(no, {"content": new})
                res[shop["id"]] = ("applied", new, backup.name, self.by_no[no].get("name", ""))
            for sh in others:  # 다른 마켓은 지금 그 마켓의 최신 내용에서 다시 위치를 찾아 바꾼다(저장본이 오래됐어도 안전)
                sid = sh["id"]
                try:
                    c = self.get_client(sh)
                    fo = c.get_product(no)
                    nc, why = apply_hunks(fo.get("content") or "", hunks)
                    if nc is None:
                        res[sid] = ("skipped", why)
                        continue
                    bk = self.write_backup([fo], f"{no}", shop=sh, log=False)
                    c.update_product(no, {"content": nc})
                    after = c.get_product(no)
                    bad = [k for k in ("name", "price", "images", "categories") if after.get(k) != fo.get(k)]
                    if (after.get("content") or "") != nc or bad:
                        c.update_product(no, {"content": fo.get("content") or ""})
                        res[sid] = ("failed", "결과가 예상과 달라 원래 내용으로 되돌렸어요" + (f"(달라진 항목: {', '.join(bad)})" if bad else ""))
                    else:
                        res[sid] = ("applied", nc, bk.name, fo.get("name", ""))
                except Exception as e:
                    res[sid] = ("failed", str(e) or e.__class__.__name__)
            return res, fresh

        def done(out):  # 체감 속도: 수정이 성공하면 바로 완료로 보여 주고, 결과 재확인은 뒤에서 한다
            res, fresh = out
            cur_ok = cur_in and res.get(shop["id"], ("",))[0] == "applied"
            if cur_ok:
                self.by_no[no]["content"] = new
                self.by_no[no]["_local"] = True
                if self.cur_no == no:
                    self.orig_text = new
                    self.set_badge("done")
                    self.refresh_actions()
                self.log(f"상품 {no} 적용 완료 (백업: {backup.name})")
            groups, parts = [], []
            for sh in sel:
                r = res.get(sh["id"])
                g_ = {"shop": sh["id"], "shop_name": sh["name"], "backup": "", "applied": [], "skipped": [], "failed": [], "pending": []}
                nm = r[3] if r and r[0] == "applied" else self.by_no.get(no, {}).get("name", "")
                if r and r[0] == "applied":
                    g_["backup"] = r[2]
                    g_["applied"].append({"no": no, "name": nm, "h": chash(r[1])})
                    parts.append(f"{sh['name']} ✓")
                    if sh["id"] != shop["id"]:
                        self._patch_cache(sh, {no: r[1]})
                elif r and r[0] == "skipped":
                    g_["skipped"].append({"no": no, "name": nm, "why": r[1]})
                    parts.append(f"{sh['name']} 건너뜀({r[1]})")
                elif r:
                    g_["failed"].append({"no": no, "name": nm, "why": r[1]})
                    parts.append(f"{sh['name']} 실패({r[1]})")
                groups.append(g_)
            multi = len(sel) > 1
            job = {"id": uuid.uuid4().hex, "created": datetime.now().isoformat(timespec="seconds"), "kind": "single",
                   "title": f"개별 수정 · {no} {clip(str(self.by_no[no].get('name', '')), 40)}" + (f" · {'·'.join(sh['name'] for sh in sel)}" if multi else ""),
                   "groups": groups}
            save_job(job)
            undo = ("되돌리기", lambda: self.undo_job(job["id"], confirm=False))  # 방금 한 작업이라 확인 창 없이 바로(되돌리기도 작업 내역에 남음)
            url = self.shop_url(no)
            acts = ([("쇼핑몰에서 확인", lambda: os.startfile(url))] if url and cur_ok else []) + [undo]
            if multi:
                any_bad = any(res.get(sh["id"], ("failed",))[0] != "applied" for sh in sel)
                self.show_banner("warn" if any_bad else "ok", f"상품 {no} · " + " · ".join(parts) + " — 나중에도 ‘작업 내역·되돌리기’에서 되돌릴 수 있어요",
                                 actions=acts + [("작업 내역 보기", self.open_history)], auto=0 if any_bad else 12000)
            else:
                self.show_banner("ok", f"적용했어요 · {shop['name']} 몰 상품 {no} · 나중에도 ‘작업 내역·되돌리기’에서 되돌릴 수 있어요", actions=acts, auto=10000)
            if not cur_ok:
                return

            def verify():
                return self.get_client(shop).get_product(no)

            def verified(after):
                if gen != self.shop_gen:
                    return
                after["_local"] = True
                self.by_no[no].update(after)
                self.save_cache_async()
                bad = [k for k in ("name", "price", "images", "categories") if after.get(k) != fresh.get(k)]
                if bad:
                    self.show_banner("warn", f"적용했지만 {', '.join(bad)} 값이 달라진 것 같아요. 쇼핑몰에서 꼭 확인해 주세요.", actions=[undo])

            self.spawn(verify, verified, lambda e: self.save_cache_async())

        self.run_exclusive(work, done, "적용하는 중…")

    # ================= 일괄 수정 (3단계) =================
    def cancel_bulk(self):
        """일괄 수정을 닫고 빈 화면으로 돌아간다. 체크한 상품은 그대로 두고, 입력한 내용은 다음 일괄 수정을 시작할 때 비워진다."""
        self._clear_plans()
        self.show_view("empty")

    def go_step(self, n):
        """n: 1 변경 방법 / 2 변경 결과 확인 / 3 적용 확인 / 4 적용 결과(3단계를 마친 상태로 표시)"""
        self.step_no = n
        for i, lb in enumerate(self.step_labels, 1):
            done = i < n or (n == 4 and i == 3)
            text = STEPS[i - 1] if not (n == 4 and i == 3) else "적용 완료"
            lb.config(text=f"✓ {text}" if done else f"{i}  {text}",
                      fg=C["primary"] if (i == n or (n == 4 and i == 3)) else C["text2"], font=F_STEP_B if (i == n or (n == 4 and i == 3)) else F_STEP)
        {1: self.b1, 2: self.b2, 3: self.b3, 4: self.b4}[n].tkraise()
        self._update_nav()
        if n == 1:
            self._refresh_market_panel()
        if n == 3:
            self._fill_step3()
        self.update_count()
        self.refresh_actions()

    def _fill_step3(self):
        multi = len(self.extra_plans) > 0
        groups = " · ".join([f"{self.shop['name']} 몰 {len(self.plan):,}개"] + [f"{self._shop_name(sid)} 몰 {len(v):,}개" for sid, v in self.extra_plans.items()])
        self.sum3_head.config(text=f"{groups} 상품의 상세페이지를 변경 결과 확인에서 본 대로 바꿔요")
        g = self.sum3_grid
        for w in g.winfo_children():
            w.destroy()
        mode_txt = next(m[1] for m in MODES if m[0] == (self.plan_mode or "replace"))
        if self.plan_sec:
            keys, act = self.plan_sec
            mode_txt += f" · {', '.join(sorted(keys))} 영역 · " + next(x[1] for x in SEC_ACTIONS if x[0] == act)
        if self.plan_rules:
            mode_txt += f" · 규칙 {len(self.plan_rules)}개를 위에서부터 차례로 적용"
        names = [f"[{self._shop_name(sid)}] {nm}" if multi else nm for sid, no, old, new, nm in self.view_items]
        shown = "\n".join(names[:6]) + (f"\n… 외 {len(names) - 6:,}개 (2단계 ‘바뀌는 상품’ 목록에서 모두 볼 수 있어요)" if len(names) > 6 else "")
        rows = [
            ("대상 상품", shown),
            ("변경 방식", mode_txt),
        ] + ([("건너뛰는 상품", f"{len(self.plan_skipped):,}개 — 바뀔 내용이 없어서 손대지 않아요. 적용 뒤 결과 화면에서 상품별 이유를 볼 수 있어요.")] if self.plan_skipped else []) + [
            ("바뀌지 않는 정보", "상품명 · 가격 · 대표 이미지 · 카테고리 · 옵션은 그대로예요. 상세 설명만 바꿔요."),
            ("예상 소요 시간", f"약 {fmt_eta(self._plan_total())} — 상품마다 아임웹의 최신 내용을 확인한 뒤 저장해요."),
            ("안전장치", ("원본을 마켓마다 따로 자동 백업해요." if multi else "원본을 자동 백업해요.")
             + " 첫 상품을 먼저 적용해 결과를 검증한 뒤 나머지를 진행하고, 그 사이 아임웹에서 수정된 상품은 덮어쓰지 않고 건너뛰어요."),
            ("되돌리기", "적용이 끝나면 결과 화면이나 ‘작업 내역·되돌리기’에서 이번 작업만 골라 되돌릴 수 있어요."),
        ]
        g.columnconfigure(1, weight=1)
        for i, (k, v) in enumerate(rows):
            tk.Label(g, text=k, font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="nw", width=14).grid(row=i, column=0, sticky="nw", pady=(0, 10))
            lb = tk.Label(g, text=v, font=F_BODY, bg=C["surface"], fg=C["text"], anchor="nw", justify="left", wraplength=700)
            lb.grid(row=i, column=1, sticky="nw", pady=(0, 10))
        g.bind("<Configure>", lambda e: [w.config(wraplength=max(e.width - 140, 300)) for w in g.grid_slaves(column=1)])
        warn = self._delete_warnings()
        if warn:
            self.warn3.config(text="⚠ 삭제되는 내용이 있어요 — 적용 전에 한 번 더 확인해 주세요\n" + "\n".join(f"·  {w}" for w in warn))
            self.warn3.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        else:
            self.warn3.grid_remove()

    def _delete_warnings(self):
        """적용 전에 꼭 알려야 하는 ‘내용이 사라지는’ 변경."""
        out = []
        if self.plan_mode == "replace_all":
            out.append("상세페이지 전체를 새 내용으로 교체해요. 기존 내용은 사라지고, 백업에서만 되돌릴 수 있어요.")
        if self.plan_sec and self.plan_sec[1] == "replace_all":
            out.append(f"{', '.join(sorted(self.plan_sec[0]))} 영역 전체를 새 내용으로 교체해요. 그 영역의 기존 내용은 사라지고, 되돌리기나 백업에서만 복구할 수 있어요.")
        for no, shown, places, prods in self.plan_delete:
            out.append(f"{no}번 규칙: ‘{shown}’ 을(를) 지워요 (바꿀 내용이 비어 있어요 · {prods}개 상품 · {places}곳)")
        return out

    def apply_cmp_mode(self):
        if self.cmp_mode.get() == "preview":
            self.bulk_diff.grid_remove()
            self.pane_l.grid()
            self.pane_r.grid()
        else:
            self.pane_l.grid_remove()
            self.pane_r.grid_remove()
            self.bulk_diff.grid()
        if self.view_items:
            self.show_bulk_item()

    def pick_mode(self, key):
        self.mode_var.set(key)
        self.on_mode()

    def _row_bg(self, row, color):
        row.config(bg=color)
        for w in row.winfo_children():
            w.config(bg=color)

    def on_mode(self):
        key = self.mode_var.get()
        for k, img in self.mode_img.items():
            img.config(image=self.img_rb_on if k == key else self.img_rb_off)
        _, _, la, lb = next(m for m in MODES if m[0] == key)
        self.lb_a.config(text=la)
        self.in_b_box.grid_remove()
        self.sec_box.grid_remove()
        if key == "section":
            self.rules_help.grid_remove()  # 영역 선택이 자리를 차지하므로 규칙 목록 설명은 접는다
        else:
            self.rules_help.grid()
        if key == "section":  # 영역을 고른 뒤, 고른 ‘할 일’에 맞는 입력칸(규칙 목록 또는 내용 입력)을 보여 준다
            self.sec_box.grid()
            self._refresh_sec_panel()
        elif key == "replace":  # 여러 규칙을 한 번에 입력하는 목록
            self.in_a_box.grid_remove()
            self.rules_box.grid()
            self.market_frame.grid()
        else:
            self.rules_box.grid_remove()
            self.in_a_box.grid()
        self.b1_err.config(text="")
        self._refresh_market_panel()

    def _refresh_sec_panel(self):
        """영역별 바꾸기: 바꿀 영역(A~D 여러 개 선택 가능) · 영역 안에서 할 일(하나만 선택)."""
        f = self.sec_box
        for w in f.winfo_children():
            w.destroy()
        row = tk.Frame(f, bg=C["surface"])
        row.pack(anchor="w")
        tk.Label(row, text="바꿀 영역", font=F_BOLD, bg=C["surface"], fg=C["text"], width=12, anchor="w").pack(side="left")
        for k, nm in SEC_NAMES.items():
            self._market_chip(row, f"{k}. {nm}", k in self.sec_keys, True, lambda k=k: self._toggle_sec(k))
        row2 = tk.Frame(f, bg=C["surface"])
        row2.pack(anchor="w")
        tk.Label(row2, text="영역 안에서", font=F_BOLD, bg=C["surface"], fg=C["text"], width=12, anchor="w").pack(side="left")
        for k, nm, _lab in SEC_ACTIONS:
            self._market_chip(row2, nm, self.sec_action == k, True, lambda k=k: self._set_sec_action(k), radio=True)
        tk.Label(f, text="고른 영역의 코드만 바뀌어요. 영역 주석과 다른 영역은 그대로이고, 옵틱글래스가 아니거나 영역이 없는 상품은 건너뛰어요.",
                 font=F_SMALL, bg=C["surface"], fg=C["text2"], justify="left", wraplength=860).pack(anchor="w")
        if self.sec_action == "replace":
            self.in_a_box.grid_remove()
            self.rules_box.grid()
        else:
            self.rules_box.grid_remove()
            self.lb_a.config(text=next(x[2] for x in SEC_ACTIONS if x[0] == self.sec_action))
            self.in_a_box.grid()

    def _toggle_sec(self, k):
        self.sec_keys ^= {k}
        self.b1_err.config(text="")
        self._refresh_sec_panel()

    def _set_sec_action(self, k):
        self.sec_action = k
        self.b1_err.config(text="")
        self._refresh_sec_panel()

    def _fresh_fetched(self, sid, no, ttl=300):
        e = self.fetched.get((sid, no))
        return e if (e and time.time() - e[0] < ttl) else None  # e = (받은 시각, 상품 또는 None)

    def _fetch_contents(self, need):
        """미리보기에 필요한 상품의 상세 설명을 받아 온다. 언어 버전(미국·일본)은 목록에 내용이 없어 상품마다 조회한다."""
        total = sum(len(v) for v in need.values())
        names = "·".join(self._shop_name(sid) for sid in need)

        def work():
            out, n = [], 0
            for sid, nos_ in need.items():
                c = self.get_client(next(x for x in self.shops if x["id"] == sid))
                for no in nos_:
                    if self.cancel.is_set():
                        raise ImwebError("상세 설명 불러오기를 중단했어요.")
                    try:
                        prod = c.get_product(no)
                    except ImwebError as e:
                        if "존재하지" in str(e):  # 그 언어 버전에는 없는 상품은 건너뜀
                            prod = None
                        else:
                            raise
                    out.append((sid, no, prod))
                    n += 1
                    self.ui(self.tick, n, f"{names} 상세 설명을 불러오는 중… ({n}/{total})")
            return out

        def done(out):
            now, cur = time.time(), self.shop["id"]
            for sid, no, prod in out:
                self.fetched[(sid, no)] = (now, prod)
                if sid == cur and prod and no in self.by_no:
                    self.by_no[no].update(prod)
            self.bulk_preview(_after_fetch=True)

        self.run_exclusive(work, done, "상세 설명을 불러오는 중…", total=total, cancellable=True)

    def bulk_preview(self, _after_fetch=False):
        mode = self.mode_var.get()
        cur = self.shop["id"]
        nos = [str(p["no"]) for p in self.products if str(p["no"]) in self.checked]
        targets = [x for x in self.shops if x["id"] in self.target_sel and x["id"] != cur and self.shop_ready(x) and self._same_group(x)]
        use_cur = self.include_cur
        if not use_cur and not targets:
            self.b1_err.config(text="⚠ 적용할 마켓을 한 개 이상 골라 주세요.")
            return
        # 1) 입력 검증과 변환 함수
        rules, sec_keys, action = None, set(self.sec_keys), (self.sec_action if mode == "section" else mode)
        if mode == "section" and not sec_keys:
            self.b1_err.config(text="⚠ 바꿀 영역(A~D)을 하나 이상 골라 주세요.")
            return
        if action == "replace":
            rules, err = self.get_rules()
            if err:
                self.b1_err.config(text=err)
                return
        a, b = self.t1.get("1.0", "end-1c"), self.t2.get("1.0", "end-1c")
        if action != "replace" and not a:
            label = next(x[2] for x in SEC_ACTIONS if x[0] == action) if mode == "section" else next(m[2] for m in MODES if m[0] == mode)
            self.b1_err.config(text=f"⚠ {label}을(를) 입력해 주세요.")
            return
        if mode == "section":
            def tf(old, pr=None):  # 옵틱글래스가 아니거나 영역 주석이 없으면 바뀌지 않음(→ 건너뜀)
                if pr is None or not is_optic(pr):
                    return old, ([0] * len(rules) if rules else None)
                new, counts, _found = apply_sections(old, sec_keys, action, rules, a)
                return new, counts
        elif mode == "replace":
            tf = lambda old, pr=None: apply_rules(rules, old)
        else:
            tf = lambda old, pr=None: (apply_mode(mode, a, b, old), None)
        # 2) 필요한 상세 설명을 먼저 받아 온다(현재 마켓에서 아직 못 받은 것 + 다른 언어 버전의 같은 번호 상품)
        match_scope = mode == "replace" and self.other_scope == "match" and all(t.get("kind") != "unit" for t in targets)
        need = {}
        miss = [no for no in nos if self.by_no[no].get("content") is None] if use_cur else []
        if miss:
            need[cur] = miss
        if not match_scope:
            for t in targets:
                if t.get("kind") != "unit":
                    continue  # v2 마켓은 저장본을 쓰므로 서버 조회가 필요 없음(적용 직전에 서버 내용과 다시 비교)
                lst = [no for no in nos if self._fresh_fetched(t["id"], no) is None]
                if lst:
                    need[t["id"]] = lst
        if need and not _after_fetch:
            return self._fetch_contents(need)
        self._clear_plans()
        # 3) 마켓별 대상 상품
        groups = [(self.shop, [(no, self.by_no[no]) for no in nos if self.by_no[no].get("content") is not None])] if use_cur else []
        absent = {}
        skipped_all = [(cur, no, self.by_no[no].get("name", ""), "상세 설명을 불러오지 못했어요") for no in nos if use_cur and self.by_no[no].get("content") is None]
        for sh in targets:
            if match_scope:
                src = self._load_shop_products(sh)
                if not src:
                    self.b1_err.config(text=f"⚠ {sh['name']}의 저장된 상품 정보를 읽지 못했어요. 그 마켓으로 전환해 상품을 한 번 불러온 뒤 다시 시도해 주세요.")
                    return
                groups.append((sh, [(str(pr["no"]), pr) for pr in src]))
            elif sh.get("kind") != "unit":
                by = {str(pr["no"]): pr for pr in self._load_shop_products(sh)}  # 저장본에서 같은 상품번호 찾기
                cand = [(no, by[no]) for no in nos if no in by and by[no].get("content") is not None]
                absent[sh["id"]] = len(nos) - len(cand)
                skipped_all += [(sh["id"], no, self.by_no[no].get("name", ""), "그 언어 버전에 없는 상품이에요" if no not in by else "저장된 상세 설명이 없어요")
                                for no in nos if not (no in by and by[no].get("content") is not None)]
                groups.append((sh, cand))
            else:
                cand = []
                for no in nos:
                    e = self._fresh_fetched(sh["id"], no)
                    if e and e[1]:
                        cand.append((no, e[1]))
                absent[sh["id"]] = len(nos) - len(cand)
                got = {no for no, _ in cand}
                skipped_all += [(sh["id"], no, self.by_no[no].get("name", ""), "그 언어 버전에 없는 상품이에요") for no in nos if no not in got]
                groups.append((sh, cand))
        # 4) 변경 계획 — 상품이 많으면 계산이 오래 걸려 화면이 멈추므로 뒤에서 계산한다
        if getattr(self, "_planning", False):
            return
        self._planning = True
        self.b1_err.config(text="")
        self.b1_err.config(text="바뀌는 내용을 계산하는 중…", fg=C["text2"])
        ctx = dict(mode=mode, cur=cur, nos=nos, use_cur=use_cur, rules=rules, sec_keys=sec_keys, action=action,
                   groups=groups, absent=absent, skipped_all=skipped_all)

        def plan_work():
            plans, names, srcs, stats = {}, {}, {}, {}
            chg_counts = {}
            for sh, items in groups:
                ph, th, plan = [0] * len(rules or []), [0] * len(rules or []), []
                nm, sr = {}, {}
                for no, pr in items:
                    old = pr.get("content") or ""
                    new, counts = tf(old, pr)
                    for i, n in enumerate(counts or []):
                        if n:
                            ph[i] += 1
                            th[i] += n
                    if new != old:
                        plan.append((no, old, new))
                        nm[no], sr[no] = pr.get("name", ""), pr
                        chg_counts[(sh["id"], no)] = sum(counts) if counts else None
                    elif not (match_scope and sh["id"] != cur):  # ‘찾을 내용이 있는 모든 상품’으로 훑은 다른 마켓은 대상이 아니므로 기록하지 않는다
                        skipped_all.append((sh["id"], no, pr.get("name", ""), self._skip_why(mode, rules, counts, pr, sec_keys)))
                plans[sh["id"]], names[sh["id"]], srcs[sh["id"]], stats[sh["id"]] = plan, nm, sr, (ph, th, sh["name"])
            return plans, names, srcs, stats, chg_counts

        def plan_done(res):
            self._planning = False
            self.b1_err.config(text="", fg=C["err"])
            ctx["plans"], ctx["names"], ctx["srcs"], ctx["stats"], self.chg_counts = res
            self._bulk_preview_finish(ctx)

        def plan_fail(err):
            self._planning = False
            self.b1_err.config(text="", fg=C["err"])
            self.show_banner("err", err)

        self.spawn(plan_work, plan_done, plan_fail)

    def _bulk_preview_finish(self, c):
        mode, cur, nos, use_cur, rules, sec_keys, action = c["mode"], c["cur"], c["nos"], c["use_cur"], c["rules"], c["sec_keys"], c["action"]
        groups, absent, skipped_all = c["groups"], c["absent"], c["skipped_all"]
        plans, names, srcs, stats = c["plans"], c["names"], c["srcs"], c["stats"]
        self.plan_skipped = skipped_all
        if not sum(len(v) for v in plans.values()):
            # 바뀌는 상품이 하나도 없어도 오류로 멈추지 않고, 건너뛴 상품과 이유를 결과 화면으로 알려 준다
            job = {"id": uuid.uuid4().hex, "created": datetime.now().isoformat(timespec="seconds"), "kind": "bulk", "nochange": True,
                   "title": self._job_title(mode, rules, sec_keys, action), "fatal": None, "stopped": False,
                   "groups": self._skip_groups(skipped_all, groups)}
            self._clear_plans()
            self.log("미리보기: 바뀌는 상품이 없어 모두 건너뛰었어요 (" + f"{len(skipped_all):,}개)")
            return self.show_result(job)
        head = ""  # 규칙별 결과는 2단계의 영향 표(rule_tbl)에 보여 준다
        if len(groups) > 1 or not use_cur:
            head = " · ".join(f"{sh['name']} {len(plans[sh['id']])}개" for sh, _ in groups) + " 상품이 바뀌어요."
            gone = [f"{self._shop_name(sid)} {n}개" for sid, n in absent.items() if n]
            if gone:
                head += " (그 언어 버전에 없는 상품 제외: " + ", ".join(gone) + ")"
            old_note = [f"{sh['name']} {ts:%m/%d}" for sh, _ in groups if sh["id"] != cur and sh.get("kind") != "unit" and (ts := self._cache_time(sh))]
            if old_note:
                head += "\n저장본 기준: " + ", ".join(old_note) + " (적용할 때 서버 내용과 다시 비교해서 달라졌으면 건너뛰어요)"
        self.b1_err.config(text="")
        self.plan = plans.get(cur, [])
        self.plan_rules = rules
        self.plan_mode = mode
        self.plan_sec = (sec_keys, action) if mode == "section" else None
        self.plan_delete = []  # 바꿀 내용을 비운 규칙 = 찾은 내용을 지우는 규칙
        for i, (f, r) in enumerate(rules or []):
            places = sum(v[1][i] for v in stats.values())
            if r == "" and places:
                self.plan_delete.append((i + 1, clip(f), places, sum(v[0][i] for v in stats.values())))
        names[cur] = {no: self.by_no[no]["name"] for no, *_ in self.plan}
        self.extra_plans = {sid: pl for sid, pl in plans.items() if sid != cur and pl}
        self.extra_src = {sid: srcs[sid] for sid in self.extra_plans}
        self.view_items = [(cur, no, old, new, names[cur].get(no, "")) for no, old, new in self.plan]
        for sid, pl in self.extra_plans.items():
            self.view_items += [(sid, no, old, new, names[sid].get(no, "")) for no, old, new in pl]
        nplan = len(self.plan)
        skipped = len(nos) - nplan
        first, *rest = (head or f"선택한 {len(nos):,}개 중 {nplan:,}개 상품이 바뀌어요." + (f" {skipped:,}개는 바뀔 내용이 없어 건너뛰어요 — 적용 뒤 결과 화면에서 상품별 이유를 볼 수 있어요." if skipped else "")).split("\n", 1)
        self.sum2.config(text=first)
        notes = rest[:]
        if self.plan_delete or mode == "replace_all":
            notes.append("⚠ 삭제되는 내용이 있어요. 아래 표의 ‘삭제’ 줄을 확인해 주세요." if self.plan_delete else "⚠ 상세페이지 전체를 새 내용으로 교체해요. 기존 내용은 백업에서만 되돌릴 수 있어요.")
        self.sum2_note.config(text="\n".join(notes), fg=C["warn"] if (self.plan_delete or mode == "replace_all") else C["text2"])
        # 규칙별 영향 표(찾아서 바꾸기일 때만): 해당 없음 → 삭제 → 바꿈 순으로 위에 보여 준다
        self.rule_tbl.delete(*self.rule_tbl.get_children())
        if rules:
            multi = len(groups) > 1 or not use_cur
            rows = []
            for i, (f, r) in enumerate(rules):
                prods = sum(v[0][i] for v in stats.values())
                places = sum(v[1][i] for v in stats.values())
                per = " · ".join(f"{v[2]} {v[0][i]}" for v in stats.values() if v[0][i]) if multi else f"{prods:,}개"
                if not places:
                    state, tag, order = "⚠ 해당 내용 없음", "none", 0
                elif r == "":
                    state, tag, order = "삭제", "del", 1
                else:
                    state, tag, order = "바꿈", "", 2
                rows.append((order, i, (i + 1, clip(f, 40), clip(r, 40) if r else "(비워 둠)", per or "0개", f"{places:,}곳", state), tag))
            rows.sort(key=lambda x: (x[0], x[1]))
            for _, _, vals, tag in rows:
                self.rule_tbl.insert("", "end", values=vals, tags=(tag,) if tag else ())
            self.rule_tbl.config(height=min(len(rows), 5))
            self.rule_tbl_box.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        else:
            self.rule_tbl_box.grid_remove()
        # 바뀌는 상품 목록
        self.chg_list.delete(*self.chg_list.get_children())
        multi = bool(self.extra_plans)
        for k, (sid, no, old, new, nm) in enumerate(self.view_items):
            cnt = self.chg_counts.get((sid, no))
            label = clip((f"[{self._shop_name(sid)}] " if multi else "") + f"{no} · {nm}", 19)  # 목록 폭(264px)에 맞춰 말줄임, 전체 이름은 오른쪽 제목에
            self.chg_list.insert("", "end", iid=str(k), values=(label, f"{cnt:,}곳" if cnt else "변경"))
        self.chg_head.config(text=f"바뀌는 상품 {len(self.view_items):,}개")
        self.log("미리보기: " + (head if head else f"체크 {len(nos)}개 중 {nplan}개 변경 예정") + (f" (규칙 {len(rules)}개)" if rules else ""))
        if not self.ensure_bulk_views():
            return
        self.idx = 0
        self.show_bulk_item()
        self.go_step(2)

    def _skip_why(self, mode, rules, counts, pr, sec_keys):
        """바뀔 내용이 없어 건너뛰는 이유를 사용자 말로 적는다."""
        where = "이 상품 상세페이지에"
        if mode == "section":
            if not is_optic(pr):
                return "옵틱글래스 상품이 아니라 영역별 변경 대상이 아니에요"
            have = {s["key"] for s in (split_sections(pr.get("content") or "") or [])}
            if not have:
                return "영역 주석(A~D)이 없는 상품이에요"
            if not (sec_keys & have):
                return f"고른 영역({', '.join(sorted(sec_keys))})이 이 상품에 없어요 (있는 영역: {', '.join(sorted(k for k in have if k))})"
            where = f"고른 영역({', '.join(sorted(sec_keys & have))}) 안에"
        if rules and counts is not None and sum(counts) == 0:
            if len(rules) == 1:
                return f"{where} ‘{clip(rules[0][0], 20)}’ 이(가) 없어요"
            return f"{where} 입력한 규칙 {len(rules)}개의 찾을 내용이 모두 없어요"
        if rules:
            return "찾은 내용을 같은 내용으로 바꾸는 규칙이라 달라지는 게 없어요"
        return "이미 같은 내용이라 바뀌는 게 없어요"

    def _job_title(self, mode, rules, sec_keys, action):
        if mode == "section":
            act = next(x[1] for x in SEC_ACTIONS if x[0] == action)
            return f"일괄 수정 · 옵틱글래스 {', '.join(sorted(sec_keys))} 영역 {act}" + (f" (규칙 {len(rules)}개)" if rules else "")
        return f"일괄 수정 · 찾아서 바꾸기 규칙 {len(rules)}개" if rules else f"일괄 수정 · {next(m[1] for m in MODES if m[0] == mode)}"

    def _skip_groups(self, skipped_all, groups):
        """건너뜀 목록을 작업 결과의 몰별 그룹 형태로 만든다(적용된 상품이 없는 몰도 포함)."""
        ids = [sh["id"] for sh, _ in groups] + [s[0] for s in skipped_all if s[0] not in [sh["id"] for sh, _ in groups]]
        out = []
        for sid in dict.fromkeys(ids):
            out.append({"shop": sid, "shop_name": self._shop_name(sid), "backup": "", "applied": [], "failed": [], "pending": [],
                        "skipped": [{"no": no, "name": nm, "why": why} for s, no, nm, why in skipped_all if s == sid]})
        return out

    def _on_chg_pick(self, _e=None):
        sel = self.chg_list.selection()
        if sel and int(sel[0]) != getattr(self, "idx", -1):
            self.idx = int(sel[0])
            self.show_bulk_item()

    def ensure_bulk_views(self):
        if self.bulk_views_ready:
            return True
        if not self.ensure_views():
            return False
        self.bview_old = HtmlFrame(self.pane_l, messages_enabled=False)
        self.bview_new = HtmlFrame(self.pane_r, messages_enabled=False)
        self.bview_old.pack(fill="both", expand=True)
        self.bview_new.pack(fill="both", expand=True)
        for v in (self.bview_old, self.bview_new):
            for w in (v, v.html):
                w.bind("<MouseWheel>", self.sync_scroll)
        self.bulk_views_ready = True
        return True

    def sync_scroll(self, e):
        n = -int(e.delta / 120) * 3
        for v in (self.bview_old, self.bview_new):
            v.yview_scroll(n, "units")
        return "break"

    def step_item(self, d):
        if self.view_items:
            self.idx = (self.idx + d) % len(self.view_items)
            self.show_bulk_item()

    def show_bulk_item(self):
        sid, no, old, new, name = self.view_items[self.idx]
        mk = f"{self._shop_name(sid)} 몰  ·  " if (self.extra_plans or sid != self.shop["id"]) else ""
        self.pv_info.config(text=f"{self.idx + 1} / {len(self.view_items)}  ·  {mk}상품번호 {no}")
        self.pv_name.config(text=name)
        k = str(self.idx)
        if self.chg_list.exists(k) and self.chg_list.selection() != (k,):
            self.chg_list.selection_set(k)
            self.chg_list.see(k)
        if self._bulk_job:
            self.after_cancel(self._bulk_job)
            self._bulk_job = None
        if self.cmp_mode.get() == "code":
            self.bulk_diff.show(old, new)
            return
        for v in (self.bview_old, self.bview_new):
            v.load_html(PLACEHOLDER.format("화면을 불러오는 중…"))
        self._bulk_job = self.after(40, lambda: self._draw_bulk(old, new))

    def _draw_bulk(self, old, new):
        self._bulk_job = None
        if self.plan_sec:  # 영역별 바꾸기: 바꾸는 영역에 색 띠와 이름표를 붙여 어디가 바뀌는지 바로 알 수 있게 한다(저장되는 코드에는 영향 없음)
            def banded(text):
                secs = split_sections(text)
                if not secs:
                    return text
                return annotate_sections([(s["key"], s["title"], s["text"]) for s in secs], [s["key"] in self.plan_sec[0] for s in secs])
            old, new = banded(old), banded(new)
        self.bview_old.load_html(FIT_CSS + old)
        self.bview_new.load_html(FIT_CSS + new)

    def browser_bulk(self):
        if not self.view_items:
            return
        multi = bool(self.extra_plans)
        plan = [(f"{sid}-{no}", old, new) for sid, no, old, new, _ in self.view_items]
        info = {f"{sid}-{no}": {"name": (f"[{self._shop_name(sid)}] " if multi else "") + nm} for sid, no, old, new, nm in self.view_items}

        def url_of(key):
            sid, no = key.split("-", 1)
            tmpl = next((x.get("shop_url", "") for x in self.shops if x["id"] == sid), "")
            return tmpl.replace("{}", no) if "{}" in tmpl else ""

        os.startfile(build_preview_html(plan, info, url_of=url_of))

    def write_backup(self, prods, tag, shop=None, log=True):
        sh = shop or self.shop
        BACKUP_DIR.mkdir(exist_ok=True)
        path = BACKUP_DIR / f"백업_{sh['id']}_{datetime.now():%Y%m%d_%H%M%S}_{tag}.json"
        n = 1
        while path.exists():  # 같은 초에 두 번 저장해도 덮어쓰지 않게
            path = BACKUP_DIR / f"백업_{sh['id']}_{datetime.now():%Y%m%d_%H%M%S}_{tag}_{n}.json"
            n += 1
        clean = [{k: v for k, v in p.items() if k != "_local"} for p in prods]
        path.write_text(json.dumps({"created": datetime.now().isoformat(), "shop": sh["id"], "field": "content", "products": clean}, ensure_ascii=False, indent=1), encoding="utf-8")
        if log:
            self.log(f"원본 백업 저장: {path.name}")
        return path

    def apply_bulk(self):
        groups = []  # [(몰, 계획, 원본 상품 사전)]
        if self.plan:
            groups.append((self.shop, list(self.plan), self.by_no))
        for sid, pl in self.extra_plans.items():
            if pl:
                groups.append((next(x for x in self.shops if x["id"] == sid), list(pl), self.extra_src[sid]))
        total = sum(len(g_[1]) for g_ in groups)
        if not total:
            return
        summary = " · ".join(f"{sh['name']} 몰 {len(pl):,}개" for sh, pl, _ in groups)
        body = "적용 전 원본은 마켓마다 자동으로 백업돼요. 적용한 뒤에도 결과 화면이나 ‘작업 내역·되돌리기’에서 이번 작업만 되돌릴 수 있어요."
        warn = self._delete_warnings()
        if warn:
            body += "\n\n⚠ 삭제되는 내용이 포함돼 있어요.\n" + "\n".join(f"·  {w}" for w in warn)
        if not self.ask(f"{summary} 상품에 적용할까요?", body, ok=f"{total:,}개 적용하기", cancel="취소"):
            return
        backups = {sh["id"]: self.write_backup([src[no] for no, *_ in pl], f"일괄{len(pl)}개", shop=sh) for sh, pl, src in groups}
        names = {(sh["id"], no): (src.get(no) or {}).get("name", "") for sh, pl, src in groups for no, *_ in pl}
        sec_keys, sec_action = self.plan_sec or (set(), None)
        title = self._job_title(self.plan_mode or "replace", self.plan_rules, sec_keys, sec_action)
        skip_groups = {g["shop"]: g["skipped"] for g in self._skip_groups(self.plan_skipped, [(sh, None) for sh, _, _ in groups])}  # 건너뛰는 상품(찾을 내용 없음 등)과 이유
        extra_ids = [sid for sid in skip_groups if sid not in [sh["id"] for sh, _, _ in groups]]
        self.progress.config(maximum=total, value=0)

        def work():
            """상품 하나가 실패해도 기록하고 다음으로 넘어간다. 연속 실패(연결 문제)·첫 상품 검증 실패·중단 시에만 멈춘다."""
            res = {sh["id"]: {"applied": [], "skipped": [], "failed": [], "pending": []} for sh, _, _ in groups}
            fatal, stopped, n = None, False, 0
            for gi, (sh, plan, _src) in enumerate(groups):
                r = res[sh["id"]]
                if fatal or stopped:
                    r["pending"] += [no for no, *_ in plan]
                    continue
                try:
                    c = self.get_client(sh)
                except Exception as e:  # 이 마켓에 연결하지 못함
                    r["failed"] += [(no, f"{sh['name']} 몰에 연결하지 못함: {e}") for no, *_ in plan]
                    continue
                pool = ThreadPoolExecutor(max_workers=1)  # 다음 상품의 "최신 내용 확인"을 미리 받아 두어 네트워크 대기 시간을 겹친다
                futs, streak = {}, 0

                def prefetch(j):
                    if j < len(plan) and j not in futs:
                        futs[j] = pool.submit(c.get_product, plan[j][0])

                try:
                    prefetch(0)
                    for i, (no, old, new) in enumerate(plan):
                        if self.cancel.is_set():
                            stopped = True
                            r["pending"] += [x for x, *_ in plan[i:]]
                            break
                        prefetch(i + 1)
                        n += 1
                        try:
                            fresh = futs.pop(i).result()
                            if (fresh.get("content") or "") != old:
                                r["skipped"].append((no, "그 사이 아임웹에서 수정된 상품이라 덮어쓰지 않았어요"))
                                self.ui(self.log, f"건너뜀 {sh['name']} {no}: 그 사이 아임웹에서 수정됨")
                                streak = 0
                                continue
                            c.update_product(no, {"content": new})
                            if not r["applied"]:  # 마켓마다 첫 성공 상품은 결과를 검증
                                after = c.get_product(no)
                                bad = [k for k in ("name", "price", "images", "categories") if after.get(k) != fresh.get(k)]
                                if (after.get("content") or "") == old or bad:
                                    c.update_product(no, {"content": old})
                                    why = ", ".join(bad) or "상세페이지가 반영되지 않음"
                                    r["failed"].append((no, f"검증 실패({why}) → 원래대로 되돌림"))
                                    r["pending"] += [x for x, *_ in plan[i + 1:]]
                                    fatal = f"{sh['name']} 몰 첫 상품({no})의 결과가 예상과 달라 원래대로 되돌리고 멈췄어요. 확인할 항목: {why}"
                                    break
                                self.ui(self.log, f"{sh['name']} 몰 첫 상품({no}) 검증 통과")
                            fresh["content"] = new
                            fresh["_local"] = True
                            r["applied"].append((no, fresh))
                            streak = 0
                            self.ui(self.log, f"완료 {sh['name']} {len(r['applied'])}/{len(plan)} · 상품 {no}")
                        except Exception as e:  # 이 상품만 실패로 기록하고 계속
                            r["failed"].append((no, str(e) or e.__class__.__name__))
                            self.ui(self.log, f"실패 {sh['name']} {no}: {e}")
                            streak += 1
                            if streak >= MAX_FAIL_STREAK:
                                r["pending"] += [x for x, *_ in plan[i + 1:]]
                                fatal = f"연속으로 {streak}개 상품이 실패해서 멈췄어요. 인터넷 연결이나 아임웹 상태를 확인한 뒤 남은 상품을 다시 적용해 주세요."
                                break
                        finally:
                            self.ui(self.tick, n, f"적용하는 중… ({n:,}/{total:,})")
                finally:
                    pool.shutdown(wait=False, cancel_futures=True)
            return res, fatal, stopped

        def done(out):
            res, fatal, stopped = out
            cur = self.shop["id"]
            for sh, plan, _src in groups:
                applied = res[sh["id"]]["applied"]
                if sh["id"] == cur:
                    for no, fresh in applied:
                        self.by_no[no].update(fresh)
                    self.save_cache_async()
                elif applied:
                    self._patch_cache(sh, {str(no): fresh["content"] for no, fresh in applied})
            job = {
                "id": uuid.uuid4().hex, "created": datetime.now().isoformat(timespec="seconds"), "kind": "bulk", "title": title,
                "fatal": fatal, "stopped": stopped,
                "groups": [{
                    "shop": sh["id"], "shop_name": sh["name"], "backup": backups[sh["id"]].name,
                    "applied": [{"no": no, "name": names.get((sh["id"], no), ""), "h": chash(fresh["content"])} for no, fresh in res[sh["id"]]["applied"]],
                    "skipped": [{"no": no, "name": names.get((sh["id"], no), ""), "why": why} for no, why in res[sh["id"]]["skipped"]] + skip_groups.get(sh["id"], []),
                    "failed": [{"no": no, "name": names.get((sh["id"], no), ""), "why": why} for no, why in res[sh["id"]]["failed"]],
                    "pending": [{"no": no, "name": names.get((sh["id"], no), "")} for no in res[sh["id"]]["pending"]],
                } for sh, _, _ in groups] + [
                    {"shop": sid, "shop_name": self._shop_name(sid), "backup": "", "applied": [], "failed": [], "pending": [], "skipped": skip_groups[sid]}
                    for sid in extra_ids],
            }
            save_job(job)
            self._clear_plans()
            self.fetched = {}
            self.log("일괄 적용: " + job_result_text(job) + (" · 사용자 중단" if stopped else ""))
            self.show_result(job)

        self.run_exclusive(work, done, "적용하는 중…", total=total, cancellable=True)

    # ================= 적용 결과 / 작업 단위 되돌리기 =================
    def show_result(self, job):
        """일괄 적용이 끝나면 결과를 상품 단위로 보여 준다. 사용자가 닫을 때까지 남는다(배너처럼 사라지지 않음)."""
        ok, skip, fail, pend = job_counts(job)
        if job.get("nochange"):
            head, col = "바뀔 내용이 있는 상품이 없어서 아무것도 적용하지 않았어요", C["warn"]
        elif job.get("fatal"):
            head, col = "적용을 중간에 멈췄어요", C["err"]
        elif job.get("stopped"):
            head, col = "중단해서 일부만 적용했어요", C["warn"]
        elif fail:
            head, col = "일부 상품은 적용하지 못했어요", C["warn"]
        elif skip:
            head, col = f"{ok:,}개 상품에 적용했고, {skip:,}개는 건너뛰었어요", C["warn"]
        else:
            head, col = f"{ok:,}개 상품에 적용했어요", C["ok"]
        self.res_head.config(text=("✓ " if col == C["ok"] else "! ") + head, fg=col)
        for w in self.res_counts.winfo_children():
            w.destroy()
        for label, n, fg, bg in (("완료", ok, C["ok"], C["ok_bg"]), ("건너뜀", skip, C["warn"], C["warn_bg"]),
                                 ("실패", fail, C["err"], C["err_bg"]), ("미적용", pend, C["text2"], C["bg"])):
            if n or label == "완료":
                tk.Label(self.res_counts, text=f"{label} {n:,}개", font=F_BOLD, bg=bg, fg=fg, padx=12, pady=4).pack(side="left", padx=(0, 8))
        notes = []
        if job.get("fatal"):
            notes.append(job["fatal"])
        if skip:
            why_n = {}
            for g in job["groups"]:
                for it in g.get("skipped", []):
                    why_n[it.get("why", "")] = why_n.get(it.get("why", ""), 0) + 1
            top = sorted(why_n.items(), key=lambda x: -x[1])[:3]
            notes.append("건너뜀: 아임웹 내용은 바뀌지 않았어요. 상품마다 이유를 아래 ‘내용’ 칸에 적었어요.")
            notes += [f"   ·  {n:,}개 — {w}" for w, n in top] + ([f"   ·  그 밖의 이유 {len(why_n) - 3}가지"] if len(why_n) > 3 else [])
        if pend:
            notes.append("미적용: 중단되어 손대지 않은 상품이에요. 아임웹 내용은 바뀌지 않았어요.")
        backups = [g["backup"] for g in job["groups"] if g.get("backup")]
        if backups:
            notes.append("원본 백업: " + ", ".join(backups) + " (backup 폴더)")
        if job.get("nochange"):
            notes.append("찾을 내용이나 영역을 바꿔서 다시 시도하려면 아래 ‘건너뜀·실패 다시 선택’을 눌러 주세요. 입력한 내용은 그대로 남아 있어요.")
        self.res_note.config(text="\n".join(notes))
        t = self.res_tree
        t.delete(*t.get_children())
        multi = len(job["groups"]) > 1
        for key, label in (("failed", "실패"), ("skipped", "건너뜀"), ("pending", "미적용"), ("applied", "완료")):
            for g in job["groups"]:
                for it in g.get(key, []):
                    why = it.get("why", "적용 전 내용은 백업돼 있어요" if key == "applied" else "")
                    t.insert("", "end", values=(label, g.get("shop_name", ""), it["no"], it.get("name", ""), why), tags=(key,))
        t.column("shop", width=56 if multi else 0, stretch=False)
        cur = self.shop["id"]
        redo = [it["no"] for g in job["groups"] if g["shop"] == cur for k in ("skipped", "failed", "pending") for it in g.get(k, [])]
        info = "적용한 상품이 없어서 작업 내역에는 저장하지 않았어요" if job.get("nochange") else f"작업 내역에 저장했어요 · {job_time(job)}"
        self.last_result = {"job": job, "redo": redo, "info": info}
        self.hide_banner()
        self.step_no = 4  # 먼저 결과 단계로 표시해 두어야 선택 해제가 ‘일괄 수정 닫기’로 이어지지 않는다
        self.uncheck_all()
        if self.view != "bulk":
            self.show_view("bulk")
        self.go_step(4)
        self._update_bulk_header()

    def close_result(self):
        self.last_result = None
        self.show_view("empty")

    def reselect_failed(self):
        """건너뜀·실패·미적용 상품만 다시 체크하고 일괄 수정 1단계로 돌아간다(입력한 규칙은 그대로 남아 있음)."""
        r = self.last_result or {}
        keep = {no for no in r.get("redo", []) if no in self.by_no}
        if not keep:
            return self.show_banner("warn", "다시 선택할 상품이 이 몰 목록에 없어요.", auto=6000)
        self.last_result = None
        self.change_checks(keep)
        self.start_bulk(keep_inputs=True)  # 같은 규칙으로 다시 시도할 수 있게 입력값을 남긴다
        self.show_banner("ok", f"적용하지 못한 {len(keep):,}개 상품을 다시 선택했어요. 입력한 내용은 그대로예요 — ‘다음: 변경 결과 확인’으로 최신 내용과 다시 비교해 주세요.", auto=10000)

    def undo_job(self, job_id, confirm=True):
        """작업 단위 되돌리기: 그 작업에서 실제로 적용된 상품만 백업 내용으로 되돌린다.
        적용 뒤 아임웹에서 다시 수정된 상품(지문이 다름)은 덮어쓰지 않고 건너뛴다. 되돌리기 직전 상태도 백업해 ‘되돌리기 취소’가 가능하다."""
        job = next((j for j in load_jobs() if j.get("id") == job_id), None)
        if not job:
            return self.show_banner("err", "작업 기록을 찾지 못했어요. ‘작업 내역·되돌리기’에서 백업 파일로 직접 복원해 주세요.")
        if job.get("undone"):
            return self.show_banner("warn", f"이미 되돌린 작업이에요 ({job['undone'][:16].replace('T', ' ')}).", auto=6000)
        if job.get("kind") == "thumb":
            return self.undo_thumb_job(job, confirm)
        plan = []  # [(몰, [(no, 이름, 지문, 백업 내용)])]
        for g in job.get("groups", []):
            if not g.get("applied"):
                continue
            sh = next((s for s in self.shops if s["id"] == g["shop"]), None)
            try:
                bk = json.loads((BACKUP_DIR / g["backup"]).read_text(encoding="utf-8"))
                by = {str(p["no"]): p.get("content") or "" for p in bk["products"]}
            except Exception:
                return self.show_banner("err", f"백업 파일({g['backup']})을 읽을 수 없어요. backup 폴더에 파일이 있는지 확인해 주세요.")
            if sh is None:
                return self.show_banner("err", f"{g.get('shop_name', g['shop'])} 몰 설정을 찾을 수 없어요.")
            items = [(it["no"], it.get("name", ""), it["h"], by[it["no"]]) for it in g["applied"] if it["no"] in by]
            if items:
                plan.append((sh, items))
        total = sum(len(x[1]) for x in plan)
        if not total:
            return self.show_banner("warn", "이 작업에서 실제로 적용된 상품이 없어 되돌릴 것이 없어요.", auto=6000)
        where = " · ".join(f"{sh['name']} 몰 {len(items):,}개" for sh, items in plan)
        if confirm and not self.ask(f"이 작업으로 바뀐 {where} 상품을 적용 전으로 되돌릴까요?",
                                    f"작업: {job_title(job)} ({job_time(job)})\n\n적용한 뒤 아임웹에서 다시 수정된 상품은 덮어쓰지 않고 건너뛰어요. "
                                    "되돌리기 직전 상태도 백업하고 작업 내역에 남겨서, 필요하면 되돌리기도 취소할 수 있어요.",
                                    ok=f"{total:,}개 되돌리기", cancel="취소"):
            return
        reopen = self.cur_no if self.in_product() else None  # 열려 있던 상품은 되돌린 뒤 최신 내용으로 다시 연다
        self.close_product()
        self.progress.config(maximum=total, value=0)

        def work():
            res, n = {}, 0
            for sh, items in plan:
                r = res.setdefault(sh["id"], {"applied": [], "skipped": [], "failed": [], "pending": [], "backup": None})
                if self.cancel.is_set():
                    r["pending"] += [(no, nm) for no, nm, *_ in items]
                    continue
                c = self.get_client(sh)
                ready, cur_state = [], []
                for no, nm, h, content in items:  # 1) 지금 내용이 ‘그 작업이 적용한 내용’ 그대로인지 확인
                    if self.cancel.is_set():
                        r["pending"].append((no, nm))
                        continue
                    try:
                        fresh = c.get_product(no)
                    except Exception as e:
                        r["failed"].append((no, nm, f"최신 내용 확인 실패: {e}"))
                        continue
                    if chash(fresh.get("content") or "") != h:
                        r["skipped"].append((no, nm, "적용 뒤 다시 수정된 상품이라 덮어쓰지 않았어요"))
                    else:
                        ready.append((no, nm, content))
                        cur_state.append(fresh)
                if cur_state:  # 2) 되돌리기 직전 상태 백업(되돌리기 취소용)
                    r["backup"] = self.write_backup(cur_state, f"되돌리기전{len(cur_state)}개", shop=sh, log=False).name
                for no, nm, content in ready:  # 3) 되돌리기
                    if self.cancel.is_set():
                        r["pending"].append((no, nm))
                        continue
                    try:
                        c.update_product(no, {"content": content})
                        r["applied"].append((no, nm, content))
                    except Exception as e:
                        r["failed"].append((no, nm, str(e)))
                    n += 1
                    self.ui(self.tick, n, f"되돌리는 중… ({n:,}/{total:,})")
            return res

        def done(res):
            cur = self.shop["id"]
            for sh, _items in plan:
                r = res.get(sh["id"], {})
                upd = {str(no): content for no, nm, content in r.get("applied", [])}
                if sh["id"] == cur:
                    for no, content in upd.items():
                        q = self.by_no.get(no)
                        if q is not None:
                            q["content"] = content
                            q.pop("_local", None)
                    self.save_cache_async()
                elif upd:
                    self._patch_cache(sh, upd)
            undo = {
                "id": uuid.uuid4().hex, "created": datetime.now().isoformat(timespec="seconds"), "kind": "undo",
                "title": f"되돌리기 · {job.get('title', '')}", "undo_of": job["id"],
                "groups": [{
                    "shop": sh["id"], "shop_name": sh["name"], "backup": res.get(sh["id"], {}).get("backup") or "",
                    "applied": [{"no": no, "name": nm, "h": chash(content)} for no, nm, content in res.get(sh["id"], {}).get("applied", [])],
                    "skipped": [{"no": no, "name": nm, "why": why} for no, nm, why in res.get(sh["id"], {}).get("skipped", [])],
                    "failed": [{"no": no, "name": nm, "why": why} for no, nm, why in res.get(sh["id"], {}).get("failed", [])],
                    "pending": [{"no": no, "name": nm} for no, nm in res.get(sh["id"], {}).get("pending", [])],
                } for sh, _ in plan],
            }
            ok, skip, fail, pend = job_counts(undo)
            if ok:
                job["undone"] = undo["created"]
                job["undone_by"] = undo["id"]
                save_job(job)
            save_job(undo)
            self.log("되돌리기: " + job_result_text(undo))
            msg = f"{ok:,}개 상품을 적용 전으로 되돌렸어요."
            if skip:
                msg += f" {skip:,}개는 적용 뒤 다시 수정돼서 건너뛰었어요."
            if fail or pend:
                msg += f" {fail + pend:,}개는 되돌리지 못했어요. 작업 내역에서 확인해 주세요."
            self.show_banner("ok" if not (skip or fail or pend) else "warn", msg,
                             actions=[("작업 내역 보기", self.open_history)], auto=0 if (skip or fail or pend) else 10000)
            if self.view == "bulk" and self.step_no == 4:
                self.last_result = None
                self.show_view("empty")
            elif reopen and reopen in self.by_no:
                self.open_product(reopen)
            if self.history_win and self.history_win.winfo_exists():
                self.history_win.reload()

        self.run_exclusive(work, done, "되돌리는 중…", total=total, cancellable=True)

    # ================= 썸네일(상품 이미지) 교체 =================
    # (open_thumbs / 썸네일 교체 화면은 _build_thumb 아래에 있다)

    def apply_thumbs(self, rows):
        """rows: [(상품번호, [새 이미지 주소...])]. 선택한 마켓(한국·미국·일본)마다 같은 상품번호의 상품 이미지 전체를 새 목록으로 교체한다(첫 번째가 썸네일)."""
        shop, gen = self.shop, self.shop_gen
        n = len(rows)
        if not n:
            return
        sel = [sh for sh in self.shops if sh["id"] in self.t_markets and self._same_group(sh)]
        if not sel:
            return self.show_banner("warn", "적용할 마켓을 한 곳 이상 골라 주세요(위쪽 ‘적용할 마켓’).", auto=6000)
        pmaps = {}  # 마켓별 상품 정보: 지금 보는 마켓은 화면 데이터, 다른 마켓은 저장해 둔 상품 정보(같은 상품번호를 찾는 용도)
        for sh in sel:
            pmaps[sh["id"]] = self.by_no if sh["id"] == shop["id"] else {str(p["no"]): p for p in self._load_shop_products(sh)}
        plan = []  # [(마켓, 적용할 줄, 그 마켓에 없는 상품번호)]
        for sh in sel:
            pm = pmaps[sh["id"]]
            plan.append((sh, [(no, u) for no, u in rows if no in pm], [no for no, _ in rows if no not in pm]))
        total = sum(len(r) for _, r, _ in plan)
        if not total:
            return self.show_banner("warn", "선택한 마켓에는 이 상품번호의 상품이 없어요.", auto=8000)
        outside = [no for no, _ in rows if self.checked and no not in self.checked]
        where = " · ".join(f"{sh['name']} {len(r):,}개" + (f"(없는 상품 {len(m):,}개 제외)" if m else "") for sh, r, m in plan)
        if not self.ask(f"{where} 상품의 이미지를 교체할까요?",
                        (f"※ 목록에서 체크한 {len(self.checked):,}개 밖의 상품 {len(outside):,}개도 포함돼요(입력한 상품번호 기준).\n\n" if outside else "")
                        + (f"※ {len(plan)}개 마켓에 같은 상품번호의 상품으로 올라가요. 마켓마다 따로 백업하고 따로 되돌릴 수 있어요.\n\n" if len(plan) > 1 else "")
                        + "상품 이미지 전체가 새 이미지 목록으로 바뀌어요(첫 번째가 썸네일, 기존 이미지는 목록에서 빠져요). "
                        "PC에 있는 파일은 아임웹에 새로 올라가요. 적용 전 원본은 자동으로 백업되고, ‘작업 내역·되돌리기’에서 되돌릴 수 있어요.", ok=f"{total:,}개 교체하기", cancel="취소"):
            return
        backups, names, sigs = {}, {}, {}
        for sh, r, _m in plan:
            pm = pmaps[sh["id"]]
            if r:
                backups[sh["id"]] = self.write_backup([pm[no] for no, _ in r], f"썸네일{len(r)}개", shop=sh)
            for no, _ in r:
                names[(sh["id"], no)] = pm[no].get("name", "")
                sigs[(sh["id"], no)] = img_sig(pm[no])
        self.progress.config(maximum=total, value=0)

        def work():
            res = {sh["id"]: {"applied": [], "skipped": [(no, "이 마켓에 없는 상품이에요") for no in miss], "failed": [], "pending": []} for sh, _r, miss in plan}
            fatal, ok_url, k = None, {}, 0
            for sh, r, _miss in plan:
                sid, rs, streak = sh["id"], res[sh["id"]], 0
                if fatal or self.cancel.is_set():
                    rs["pending"] += [x for x, _ in r]
                    continue
                try:
                    c = self.get_client(sh)
                except Exception as e:
                    rs["failed"] += [(x, f"{sh['name']} 몰에 연결하지 못했어요: {e}") for x, _ in r]
                    k += len(r)
                    continue
                for i, (no, urls) in enumerate(r):
                    if self.cancel.is_set():
                        rs["pending"] += [x for x, _ in r[i:]]
                        break
                    try:
                        for u in urls:
                            if is_url(u) and u not in ok_url:
                                ok_url[u] = check_image_url(u)
                        bad = next((u for u in urls if is_url(u) and not ok_url[u]), None)
                        if bad:
                            rs["skipped"].append((no, f"열리는 이미지 주소가 아니에요: {clip(bad, 50)}"))
                            continue
                        fresh = c.get_product(no)
                        if img_sig(fresh) != sigs[(sid, no)]:
                            rs["skipped"].append((no, "그 사이 아임웹에서 이미지가 바뀐 상품이라 덮어쓰지 않았어요" + ("(그 마켓을 열어 새로고침한 뒤 다시 시도)" if sid != shop["id"] else "")))
                            continue
                        old_urls = img_urls(fresh)
                        c.update_images(no, [u if is_url(u) else file_to_data_uri(u) for u in urls])  # PC 파일은 data 주소로 올린다
                        after = c.get_product(no)
                        bad_f = [x for x in ("name", "price", "categories", "content") if after.get(x) != fresh.get(x)]
                        if img_sig(after) == sigs[(sid, no)] or len(after.get("images") or []) != len(urls) or bad_f:
                            if old_urls:
                                c.update_images(no, old_urls)
                            why = ", ".join(bad_f) or "이미지가 반영되지 않음"
                            rs["failed"].append((no, f"검증 실패({why}) → 원래 이미지로 되돌림"))
                            if not rs["applied"]:
                                rs["pending"] += [x for x, _ in r[i + 1:]]
                                fatal = f"{sh['name']} 몰 첫 상품({no})의 결과가 예상과 달라 원래대로 되돌리고 멈췄어요. 확인할 항목: {why}"
                                break
                            continue
                        rs["applied"].append((no, after))
                        streak = 0
                        self.ui(self.log, f"썸네일 교체 {sh['name']} {len(rs['applied'])}/{len(r)} · 상품 {no}")
                    except Exception as e:
                        rs["failed"].append((no, str(e) or e.__class__.__name__))
                        self.ui(self.log, f"실패 {sh['name']} {no}: {e}")
                        streak += 1
                        if streak >= MAX_FAIL_STREAK:
                            rs["pending"] += [x for x, _ in r[i + 1:]]
                            fatal = f"{sh['name']} 몰에서 연속으로 {streak}개 상품이 실패해서 멈췄어요. 인터넷 연결이나 아임웹 상태를 확인한 뒤 남은 상품을 다시 시도해 주세요."
                            break
                    finally:
                        k += 1
                        self.ui(self.tick, k, f"이미지를 교체하는 중… ({k:,}/{total:,})")
            return res, fatal

        def done(out):
            res, fatal = out
            for sh, _r, _m in plan:
                self._thumb_cache_update(sh, gen if sh["id"] == shop["id"] else -1, res[sh["id"]]["applied"])  # 다른 마켓은 저장본 파일에만 반영
            first = next((no for _s, r, _m in plan for no, _ in r), rows[0][0])
            multi = len(plan) > 1
            job = {
                "id": uuid.uuid4().hex, "created": datetime.now().isoformat(timespec="seconds"), "kind": "thumb",
                "title": (f"썸네일 교체 · {first} {clip(self.by_no.get(first, {}).get('name', ''), 40)}" if n == 1 and not multi else f"썸네일 교체 · {n:,}개")
                         + (f" · {'·'.join(sh['name'] for sh, _r, _m in plan)}" if multi else ""),
                "fatal": fatal, "stopped": self.cancel.is_set() and not fatal,
                "groups": [{
                    "shop": sh["id"], "shop_name": sh["name"], "backup": backups[sh["id"]].name if sh["id"] in backups else "",
                    "applied": [{"no": no, "name": names[(sh["id"], no)], "h": img_sig(after)} for no, after in res[sh["id"]]["applied"]],
                    "skipped": [{"no": no, "name": names.get((sh["id"], no), self.by_no.get(no, {}).get("name", "")), "why": why} for no, why in res[sh["id"]]["skipped"]],
                    "failed": [{"no": no, "name": names.get((sh["id"], no), ""), "why": why} for no, why in res[sh["id"]]["failed"]],
                    "pending": [{"no": no, "name": names.get((sh["id"], no), "")} for no in res[sh["id"]]["pending"]],
                } for sh, _r, _m in plan],
            }
            save_job(job)
            self.log("썸네일 교체: " + job_result_text(job))
            any_ok = any(res[sh["id"]]["applied"] for sh, _r, _m in plan)
            if self.view == "thumb" and any_ok:  # 하나도 못 바꿨으면 입력을 남겨 다시 시도할 수 있게 한다
                self.thumb_rows = []
                if self.thumb_mode == "product":  # 상품 탭은 그 자리에 남아 바뀐 이미지를 보여 준다
                    self.t_text.delete("1.0", "end")
                    self._thumb_update()
                else:
                    self.show_view("empty")
            if n == 1 and not multi:
                no = rows[0][0]
                rs = res[plan[0][0]["id"]]
                if rs["applied"]:
                    url = self.shop_url(no)
                    acts = ([("쇼핑몰에서 확인", lambda: os.startfile(url))] if url else []) + [("되돌리기", lambda: self.undo_job(job["id"], confirm=False))]
                    self.show_banner("ok", f"이미지를 교체했어요 · {shop['name']} 몰 상품 {no} · 나중에도 ‘작업 내역·되돌리기’에서 되돌릴 수 있어요", actions=acts, auto=10000)
                else:
                    why = (rs["failed"] or rs["skipped"] or [(no, fatal or "적용되지 않았어요")])[0][1]
                    self.show_banner("err", f"이미지를 교체하지 못했어요: {why}")
            else:
                self.show_result(job)

        self.run_exclusive(work, done, "이미지를 교체하는 중…", total=total, cancellable=True)

    def _thumb_cache_update(self, shop, gen, applied):
        """이미지를 바꾼 상품의 이미지 정보만 화면 데이터·저장본에 반영한다(열려 있는 상세 코드 편집은 건드리지 않음)."""
        if not applied:
            return
        keys = ("images", "image_url", "edit_time")
        if gen == self.shop_gen:
            for no, after in applied:
                q = self.by_no.get(no)
                if q is not None:
                    q.update({k: after[k] for k in keys if k in after})
            self.save_cache_async()
        else:
            try:
                f = self.shop_dir(shop) / "products.json"
                data = json.loads(f.read_text(encoding="utf-8"))
                upd = {str(no): after for no, after in applied}
                for p in data.get("products", []):
                    a = upd.get(str(p["no"]))
                    if a:
                        p.update({k: a[k] for k in keys if k in a})
                self.write_cache(data["products"], shop)
            except (OSError, ValueError, KeyError):
                pass

    def undo_thumb_job(self, job, confirm=True):
        """썸네일 교체 작업 되돌리기: 백업에 있는 옛 이미지 주소로 이미지 목록을 되돌린다.
        적용 뒤 이미지가 다시 바뀐 상품(지문이 다름)은 건너뛰고, 되돌리기 직전 상태도 백업한다."""
        plan = []  # [(몰, [(no, 이름, 지문, 옛 이미지 주소 목록)])]
        for g in job.get("groups", []):
            if not g.get("applied"):
                continue
            sh = next((s for s in self.shops if s["id"] == g["shop"]), None)
            try:
                bk = json.loads((BACKUP_DIR / g["backup"]).read_text(encoding="utf-8"))
                by = {str(p["no"]): img_urls(p) for p in bk["products"]}
            except Exception:
                return self.show_banner("err", f"백업 파일({g['backup']})을 읽을 수 없어요. backup 폴더에 파일이 있는지 확인해 주세요.")
            if sh is None:
                return self.show_banner("err", f"{g.get('shop_name', g['shop'])} 몰 설정을 찾을 수 없어요.")
            items = [(it["no"], it.get("name", ""), it["h"], by[it["no"]]) for it in g["applied"] if it["no"] in by]
            if items:
                plan.append((sh, items))
        total = sum(len(x[1]) for x in plan)
        if not total:
            return self.show_banner("warn", "이 작업에서 실제로 적용된 상품이 없어 되돌릴 것이 없어요.", auto=6000)
        where = " · ".join(f"{sh['name']} 몰 {len(items):,}개" for sh, items in plan)
        if confirm and not self.ask(f"이 작업으로 바뀐 {where} 상품의 이미지를 적용 전으로 되돌릴까요?",
                                    f"작업: {job_title(job)} ({job_time(job)})\n\n적용한 뒤 이미지가 다시 바뀐 상품은 덮어쓰지 않고 건너뛰어요. "
                                    "되돌리기 직전 상태도 백업하고 작업 내역에 남겨서, 필요하면 되돌리기도 취소할 수 있어요.",
                                    ok=f"{total:,}개 되돌리기", cancel="취소"):
            return
        reopen = self.cur_no if self.in_product() else None
        self.progress.config(maximum=total, value=0)
        gen = self.shop_gen

        def work():
            res, n = {}, 0
            for sh, items in plan:
                r = res.setdefault(sh["id"], {"applied": [], "skipped": [], "failed": [], "pending": [], "backup": None})
                if self.cancel.is_set():
                    r["pending"] += [(no, nm) for no, nm, *_ in items]
                    continue
                c = self.get_client(sh)
                ready, cur_state = [], []
                for no, nm, h, urls in items:  # 1) 지금 이미지가 ‘그 작업이 적용한 상태’ 그대로인지 확인
                    if self.cancel.is_set():
                        r["pending"].append((no, nm))
                        continue
                    try:
                        fresh = c.get_product(no)
                    except Exception as e:
                        r["failed"].append((no, nm, f"최신 내용 확인 실패: {e}"))
                        continue
                    if img_sig(fresh) != h:
                        r["skipped"].append((no, nm, "적용 뒤 이미지가 다시 바뀐 상품이라 덮어쓰지 않았어요"))
                    elif not urls:
                        r["failed"].append((no, nm, "원래 이미지가 없던 상품이라 되돌릴 수 없어요"))
                    else:
                        ready.append((no, nm, urls))
                        cur_state.append(fresh)
                if cur_state:  # 2) 되돌리기 직전 상태 백업(되돌리기 취소용)
                    r["backup"] = self.write_backup(cur_state, f"되돌리기전{len(cur_state)}개", shop=sh, log=False).name
                for no, nm, urls in ready:  # 3) 되돌리기
                    if self.cancel.is_set():
                        r["pending"].append((no, nm))
                        continue
                    try:
                        c.update_images(no, urls)
                        r["applied"].append((no, nm, c.get_product(no)))
                    except Exception as e:
                        r["failed"].append((no, nm, str(e)))
                    n += 1
                    self.ui(self.tick, n, f"되돌리는 중… ({n:,}/{total:,})")
            return res

        def done(res):
            for sh, _items in plan:
                self._thumb_cache_update(sh, gen, [(no, after) for no, nm, after in res.get(sh["id"], {}).get("applied", [])])
            undo = {
                "id": uuid.uuid4().hex, "created": datetime.now().isoformat(timespec="seconds"), "kind": "thumb",
                "title": f"되돌리기 · {job.get('title', '')}", "undo_of": job["id"],
                "groups": [{
                    "shop": sh["id"], "shop_name": sh["name"], "backup": res.get(sh["id"], {}).get("backup") or "",
                    "applied": [{"no": no, "name": nm, "h": img_sig(after)} for no, nm, after in res.get(sh["id"], {}).get("applied", [])],
                    "skipped": [{"no": no, "name": nm, "why": why} for no, nm, why in res.get(sh["id"], {}).get("skipped", [])],
                    "failed": [{"no": no, "name": nm, "why": why} for no, nm, why in res.get(sh["id"], {}).get("failed", [])],
                    "pending": [{"no": no, "name": nm} for no, nm in res.get(sh["id"], {}).get("pending", [])],
                } for sh, _ in plan],
            }
            ok, skip, fail, pend = job_counts(undo)
            if ok:
                job["undone"] = undo["created"]
                job["undone_by"] = undo["id"]
                save_job(job)
            save_job(undo)
            self.log("이미지 되돌리기: " + job_result_text(undo))
            msg = f"{ok:,}개 상품의 이미지를 적용 전으로 되돌렸어요."
            if skip:
                msg += f" {skip:,}개는 적용 뒤 이미지가 다시 바뀌어서 건너뛰었어요."
            if fail or pend:
                msg += f" {fail + pend:,}개는 되돌리지 못했어요. 작업 내역에서 확인해 주세요."
            self.show_banner("ok" if not (skip or fail or pend) else "warn", msg,
                             actions=[("작업 내역 보기", self.open_history)], auto=0 if (skip or fail or pend) else 10000)
            if self.view == "bulk" and self.step_no == 4:
                self.last_result = None
                self.show_view("empty")
            elif reopen and reopen in self.by_no:
                self.open_product(reopen)
            if self.history_win and self.history_win.winfo_exists():
                self.history_win.reload()

        self.run_exclusive(work, done, "되돌리는 중…", total=total, cancellable=True)

    def open_manual(self, page=None):
        """사용방법 팝업. 지금 보고 있는 화면에 맞는 장을 먼저 보여 준다(없으면 ‘처음 시작하기’)."""
        if page is None:
            page = {"single": "detail", "bulk": "bulk"}.get(self.view) or (("thumb" if self.thumb_mode == "product" else "thumb_bulk") if self.view == "thumb" else "start")
        w = getattr(self, "manual_win", None)
        if w is not None and w.winfo_exists():
            w.deiconify()
            w.lift()
            w.show(page)
            return
        self.manual_win = ManualWindow(self, page)

    def open_history(self):
        if self.history_win and self.history_win.winfo_exists():
            self.history_win.reload()
            self.history_win.deiconify()
            self.history_win.lift()
            return
        self.history_win = HistoryWindow(self)

    # ================= 백업 파일에서 직접 복원(예전 백업·작업 기록이 없는 경우) =================
    def restore(self):
        f = filedialog.askopenfilename(title="되돌릴 백업 파일 선택", initialdir=str(BACKUP_DIR if BACKUP_DIR.exists() else ROOT),
                                       filetypes=[("백업 파일", "*.json")])
        if f:
            self.restore_file(Path(f), confirm=True)

    def restore_file(self, path, confirm=True):
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            items = data["products"]
        except Exception:
            return self.show_banner("err", "백업 파일을 읽을 수 없어요. 이 프로그램이 만든 백업 파일(.json)이 맞는지 확인해 주세요.")
        bk_id = data.get("shop", "KR")  # 몰 표시가 없는 예전 백업은 한국 몰
        if bk_id != self.shop["id"]:
            nm = next((s["name"] for s in self.shops if s["id"] == bk_id), bk_id)
            return self.show_banner("err", f"이 백업은 {nm} 몰 상품이에요. 지금은 {self.shop['name']} 몰이 선택돼 있어서 복원할 수 없어요. {nm} 몰로 바꾼 뒤 다시 시도해 주세요.",
                                    actions=[(f"{nm} 몰로 전환", lambda: self.switch_shop(bk_id))])
        if confirm and not self.ask(f"{self.shop['name']} 몰에서 백업한 {len(items):,}개 상품을 백업 내용으로 바꿀까요?",
                                    "파일에 든 모든 상품의 상세페이지가 백업했을 때의 내용으로 바뀌어요. 그 이후에 수정한 내용은 사라져요.\n"
                                    "작업 내역에 있는 작업이라면 ‘이 작업 되돌리기’가 더 안전해요(다시 수정된 상품은 건너뜀).",
                                    ok=f"{len(items):,}개 복원하기", cancel="취소"):
            return
        self.close_product()
        shop = self.shop

        def work():
            c = self.get_client(shop)
            cur_state = []
            for p in items:
                try:
                    cur_state.append(c.get_product(p["no"]))
                except Exception:
                    pass
            before = self.write_backup(cur_state, f"복원전{len(cur_state)}개", shop=shop, log=False).name if cur_state else ""
            ok, failed = [], []
            for i, p in enumerate(items, 1):
                if self.cancel.is_set():
                    break
                try:
                    c.update_product(p["no"], {"content": p.get("content") or ""})
                    ok.append(p)
                except Exception as e:
                    failed.append((p, str(e)))
                self.ui(self.tick, i, f"복원하는 중… ({i:,}/{len(items):,})")
            return ok, failed, before

        def done(out):
            ok, failed, before = out
            for p in ok:  # 화면 데이터와 저장본도 바로 복원
                q = self.by_no.get(str(p["no"]))
                if q is not None:
                    q["content"] = p.get("content") or ""
                    q.pop("_local", None)
            self.save_cache_async()
            done_nos = {str(p["no"]) for p in ok}
            save_job({"id": uuid.uuid4().hex, "created": datetime.now().isoformat(timespec="seconds"), "kind": "restore",
                      "title": f"백업 파일에서 복원 · {Path(path).name}",
                      "groups": [{"shop": shop["id"], "shop_name": shop["name"], "backup": before,
                                  "applied": [{"no": str(p["no"]), "name": p.get("name", ""), "h": chash(p.get("content") or "")} for p in ok],
                                  "skipped": [], "failed": [{"no": str(p["no"]), "name": p.get("name", ""), "why": e} for p, e in failed],
                                  "pending": [{"no": str(p["no"]), "name": p.get("name", "")} for p in items
                                              if str(p["no"]) not in done_nos and all(str(p["no"]) != str(f[0]["no"]) for f in failed)]}]})
            self.log(f"백업 파일에서 복원: {len(ok):,}개")
            self.show_banner("ok" if len(ok) == len(items) else "warn", f"{len(ok):,}개 상품을 백업 내용으로 바꿨어요. 최신 상품 정보를 다시 불러오는 중이에요.",
                             actions=[("작업 내역 보기", self.open_history)], auto=8000)
            self.checked = set()
            self._clear_plans()
            self.show_view("empty")
            self.refresh()

        self.run_exclusive(work, done, "복원하는 중…", total=len(items), cancellable=True)


class ManualWindow(tk.Toplevel):
    """사용방법: 화면 캡처(번호 표시)가 들어 있는 매뉴얼 팝업. 프로그램을 쓰면서 옆에 두고 따라 할 수 있도록 별도 창으로 띄우고,
    기본으로 ‘항상 위’에 둔다(끌 수 있음). 내용은 manual/*.html(장마다 한 파일)이다."""

    def __init__(self, app, page="start"):
        super().__init__(app)
        self.app, self.page = app, None
        self.title("사용방법")
        self.configure(bg=C["surface"])
        sw = self.winfo_screenwidth()
        w = min(1420, sw - 60)  # 캡처가 또렷하게 보이도록 넉넉한 너비
        self.geometry(f"{w}x860+{max(sw - w - 16, 0)}+16")  # 화면 오른쪽에 붙여 프로그램 화면과 나란히 보이게
        self.minsize(720, 520)
        self.attributes("-topmost", True)
        nav = tk.Frame(self, bg=C["bg"], width=220)
        nav.pack(side="left", fill="y")
        nav.pack_propagate(False)
        tk.Label(nav, text="사용방법", font=F_H2, bg=C["bg"], fg=C["text"]).pack(anchor="w", padx=16, pady=(18, 10))
        self.items = {}
        for title, key in MANUAL_PAGES:
            b = tk.Label(nav, text=title, font=F_BODY, anchor="w", justify="left", padx=16, pady=9, cursor="hand2", bg=C["bg"], fg=C["text"], wraplength=190)
            b.pack(fill="x")
            b.bind("<Button-1>", lambda e, k=key: self.show(k))
            self.items[key] = b
        tk.Frame(nav, bg=C["bg"]).pack(fill="both", expand=True)
        self.top_var = tk.BooleanVar(value=True)
        tk.Checkbutton(nav, text="항상 위에 두기", variable=self.top_var, command=lambda: self.attributes("-topmost", self.top_var.get()),
                       bg=C["bg"], fg=C["text"], activebackground=C["bg"], selectcolor=C["surface"], font=F_SMALL, anchor="w").pack(fill="x", padx=12, pady=(0, 4))
        ttk.Button(nav, text="브라우저에서 열기 (인쇄용)", style="Link.TButton", command=self.in_browser).pack(anchor="w", padx=8, pady=(0, 14))
        self.view = None
        self.body = tk.Frame(self, bg=C["surface"])
        self.body.pack(side="left", fill="both", expand=True)
        if ensure_web():
            self.view = HtmlFrame(self.body, messages_enabled=False)
            self.view.pack(fill="both", expand=True)
        else:
            tk.Label(self.body, text="화면을 표시할 수 없어서 브라우저로 열었어요.", font=F_BODY, bg=C["surface"], fg=C["text2"]).pack(padx=24, pady=24)
        self.show(page or "start")

    def _path(self, key):
        return MANUAL_DIR / f"{key}.html"

    def show(self, key):
        self.page = key
        for k, b in self.items.items():
            b.config(bg=C["surface"] if k == key else C["bg"], font=F_BOLD if k == key else F_BODY)
        path = self._path(key)
        if self.view is None:
            return self.in_browser()
        if not path.exists():
            self.view.load_html(f"<body style='font-family:Malgun Gothic,sans-serif;margin:24px'><h2>매뉴얼 파일이 없어요</h2><p>{html.escape(str(path))}</p>"
                                "<p>프로그램 폴더의 manual 폴더가 지워졌는지 확인해 주세요.</p></body>")
            return
        self.view.load_file(str(path))

    def in_browser(self):
        path = self._path(self.page or "start")
        if path.exists():
            webbrowser.open(path.as_uri())


class HistoryWindow(tk.Toplevel):
    """작업 내역: 적용한 작업(개별·일괄·되돌리기·복원)을 최신순으로 보여 주고, 고른 작업을 되돌린다.
    한 창 안에서 목록(위)과 상세(아래)를 함께 보여 주어 창을 오가지 않게 한다."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("작업 내역 · 되돌리기")
        self.configure(bg=C["surface"])
        self.transient(app)
        self.geometry(f"960x640+{app.winfo_rootx() + 120}+{app.winfo_rooty() + 80}")
        self.minsize(760, 480)
        self.jobs = []
        box = tk.Frame(self, bg=C["surface"], padx=24, pady=20)
        box.pack(fill="both", expand=True)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(2, weight=1)
        box.rowconfigure(4, weight=1)
        top = tk.Frame(box, bg=C["surface"])
        top.grid(row=0, column=0, sticky="ew")
        tk.Label(top, text="작업 내역", font=F_H2, bg=C["surface"], fg=C["text"]).pack(side="left")
        file_btn = ttk.Button(top, text="백업 파일에서 직접 복원…", style="Link.TButton", command=self._from_file)
        file_btn.pack(side="right")
        Tip(file_btn, "작업 내역에 없는 예전 백업 파일을 직접 골라 복원해요")
        tk.Label(box, text="적용한 작업을 최신순으로 보여 줘요. 작업을 고르면 아래에 상품별 결과가 나오고, 그 작업만 되돌릴 수 있어요.",
                 font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="w").grid(row=1, column=0, sticky="w", pady=(4, 8))
        lb = tk.Frame(box, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        lb.grid(row=2, column=0, sticky="nsew")
        self.tree = ttk.Treeview(lb, columns=("time", "title", "result"), show="headings", style="Compact.Treeview", selectmode="browse", height=8)
        for col, txt, w, st in (("time", "시각", 110, False), ("title", "작업", 460, True), ("result", "결과", 260, False)):
            self.tree.heading(col, text=txt, anchor="w")
            self.tree.column(col, width=w, anchor="w", stretch=st)
        for tag, fg in (("ok", C["ok"]), ("warn", C["warn"]), ("err", C["err"]), ("done", C["text2"])):
            self.tree.tag_configure(tag, foreground=fg)
        vs = ttk.Scrollbar(lb, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        vs.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._show_detail())
        self.detail_head = tk.Label(box, text="", font=F_BOLD, bg=C["surface"], fg=C["text"], anchor="w", justify="left", wraplength=880)
        self.detail_head.grid(row=3, column=0, sticky="ew", pady=(16, 8))
        db = tk.Frame(box, bg=C["surface"], highlightthickness=1, highlightbackground=C["line"])
        db.grid(row=4, column=0, sticky="nsew")
        self.detail = ttk.Treeview(db, columns=("state", "shop", "no", "name", "why"), show="headings", style="Compact.Treeview", selectmode="none", height=6)
        for col, txt, w, anc, st in (("state", "결과", 70, "w", False), ("shop", "몰", 56, "center", False), ("no", "번호", 64, "e", False),
                                     ("name", "상품명", 360, "w", True), ("why", "내용", 300, "w", True)):
            self.detail.heading(col, text=txt, anchor=anc)
            self.detail.column(col, width=w, anchor=anc, stretch=st)
        for tag, fg in (("applied", C["ok"]), ("skipped", C["warn"]), ("failed", C["err"]), ("pending", C["text2"])):
            self.detail.tag_configure(tag, foreground=fg)
        dvs = ttk.Scrollbar(db, orient="vertical", command=self.detail.yview)
        self.detail.configure(yscrollcommand=dvs.set)
        dvs.pack(side="right", fill="y")
        self.detail.pack(fill="both", expand=True)
        act = tk.Frame(box, bg=C["surface"])
        act.grid(row=5, column=0, sticky="ew", pady=(16, 0))
        self.note = tk.Label(act, text="", font=F_SMALL, bg=C["surface"], fg=C["text2"], anchor="w", justify="left")
        self.note.pack(side="left")
        ttk.Button(act, text="닫기", style="Secondary.TButton", command=self.withdraw).pack(side="right")
        self.btn_undo = ttk.Button(act, text="이 작업 되돌리기", style="Primary.TButton", command=self._undo)
        self.btn_undo.pack(side="right", padx=(0, 8))
        self.bind("<Escape>", lambda e: self.withdraw())
        self.protocol("WM_DELETE_WINDOW", self.withdraw)
        self.reload()

    def reload(self):
        self.jobs = load_jobs()
        sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for j in self.jobs:
            col = job_color(j)
            tag = {C["ok"]: "ok", C["warn"]: "warn", C["err"]: "err"}.get(col, "done")
            self.tree.insert("", "end", iid=j["id"], values=(job_time(j), job_title(j), job_result_text(j)), tags=(tag,))
        if not self.jobs:
            self.detail_head.config(text="아직 적용한 작업이 없어요. 상품을 쇼핑몰에 적용하면 여기에 기록돼요.")
            self.detail.delete(*self.detail.get_children())
            self.btn_undo.config(state="disabled")
            self.note.config(text="")
            return
        keep = sel[0] if sel and self.tree.exists(sel[0]) else self.jobs[0]["id"]
        self.tree.selection_set(keep)
        self.tree.see(keep)
        self._show_detail()

    def _job(self):
        sel = self.tree.selection()
        return next((j for j in self.jobs if sel and j["id"] == sel[0]), None)

    def _show_detail(self):
        j = self._job()
        self.detail.delete(*self.detail.get_children())
        if not j:
            return
        self.detail_head.config(text=f"{job_title(j)}  ·  {job_time(j)}  ·  {job_result_text(j)}")
        for key, label in (("failed", "실패"), ("skipped", "건너뜀"), ("pending", "미적용"), ("applied", "완료")):
            for g in j.get("groups", []):
                for it in g.get(key, []):
                    self.detail.insert("", "end", values=(label, g.get("shop_name", ""), it["no"], it.get("name", ""), it.get("why", "")), tags=(key,))
        ok = job_counts(j)[0]
        if j.get("undone"):
            self.btn_undo.config(state="disabled")
            self.note.config(text=f"이미 되돌린 작업이에요 ({j['undone'][:16].replace('T', ' ')}). 되돌리기를 취소하려면 그 ‘되돌리기’ 작업을 골라 되돌려 주세요.")
        elif not ok:
            self.btn_undo.config(state="disabled")
            self.note.config(text="실제로 적용된 상품이 없어 되돌릴 것이 없어요.")
        else:
            self.btn_undo.config(state="normal", text=f"이 작업 되돌리기 ({ok:,}개)")
            self.note.config(text="적용 뒤 다시 수정된 상품은 덮어쓰지 않고 건너뛰어요.")

    def _undo(self):
        j = self._job()
        if j:
            self.app.undo_job(j["id"])

    def _from_file(self):
        self.withdraw()
        self.app.restore()


def selftest():
    """설치 확인: 필요한 부품이 제대로 들어 있는지 점검해 ‘설치확인결과.txt’(작업 폴더)에 적는다. 창 없는 프로그램이라 화면 대신 파일로 남긴다.
    실행:  아임웹상품수정기.exe --selftest"""
    lines, ok = [f"프로그램 폴더: {APP_DIR}", f"작업(내 데이터) 폴더: {DATA_DIR}", f"설치판 여부: {FROZEN}", ""], True

    def chk(name, fn):
        nonlocal ok
        try:
            detail = fn()
            lines.append(f"[정상] {name}" + (f" — {detail}" if detail else ""))
        except Exception as e:
            ok = False
            lines.append(f"[문제] {name} — {e.__class__.__name__}: {e}")

    def tk_web():
        root = tk.Tk()
        try:
            if not ensure_web():
                raise RuntimeError("tkinterweb를 불러오지 못했어요")
            hf = HtmlFrame(root, messages_enabled=False)
            hf.pack()
            hf.load_html("<p>test</p>")
            root.update()
        finally:
            root.destroy()
        return "화면 부품과 미리보기 엔진 작동"

    def pillow():
        from PIL import Image
        Image.new("RGB", (4, 4)).resize((2, 2))
        return "이미지 처리 작동"

    def manual():
        pages = [k for _t, k in MANUAL_PAGES if (MANUAL_DIR / f"{k}.html").exists()]
        imgs = list((MANUAL_DIR / "img").glob("*.png"))
        if len(pages) != len(MANUAL_PAGES) or not imgs:
            raise RuntimeError(f"사용방법 파일이 부족해요(장 {len(pages)}/{len(MANUAL_PAGES)}, 그림 {len(imgs)}장)")
        return f"장 {len(pages)}개, 그림 {len(imgs)}장"

    def writable():
        f = DATA_DIR / "_쓰기시험.tmp"
        f.write_text("ok", encoding="utf-8")
        f.unlink()
        return str(DATA_DIR)

    def shops():
        return ", ".join(f"{x['name']}({'키 있음' if (DATA_DIR / x['key_file']).exists() else '키 없음 — 몰 설정에서 등록'})" for x in load_shops() if x.get("kind") != "unit")

    for name, fn in (("화면(Tk)·미리보기 엔진(tkinterweb)", tk_web), ("이미지 처리(Pillow)", pillow), ("사용방법 파일", manual),
                     ("작업 폴더에 쓰기", writable), ("마켓 목록·API 키 파일", shops)):
        chk(name, fn)
    lines += ["", "결과: " + ("모두 정상이에요. 프로그램을 실행해 보세요." if ok else "문제가 있어요. 이 파일을 관리자에게 보여 주세요.")]
    out = DATA_DIR / "설치확인결과.txt"
    try:
        out.write_text("\n".join(lines), encoding="utf-8")
    except OSError:
        pass
    return 0 if ok else 1


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        sys.exit(selftest())
    try:
        App().mainloop()
    except Exception:
        ERROR_LOG.write_text(traceback.format_exc(), encoding="utf-8")
        raise
