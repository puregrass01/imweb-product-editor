"""아임웹 Open API v2 얇은 클라이언트 (표준 라이브러리만 사용).

- 키 파일('아임웹_B2C_API Key.txt')에서 API Key / Secret Key를 읽어 토큰을 발급한다.
- 요청이 몰리면 'TOO MANY REQUEST'(code -7)가 오므로 간격을 두고 재시도한다.
"""
import json
import re
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

BASE = "https://api.imweb.me/v2"
from imweb_paths import DATA_DIR

KEY_FILE = DATA_DIR / "아임웹_B2C_API Key.txt"  # 설치판은 문서\아임웹상품수정기 폴더
PAGE_SIZE = 100  # 서버 허용 최대값
MIN_INTERVAL = 0.3  # 요청 사이 최소 간격(초)


class ImwebError(Exception):
    pass


def read_keys(path=KEY_FILE):
    if not Path(path).exists():
        raise ImwebError(f"키 파일을 찾을 수 없습니다:\n{path}")
    text = Path(path).read_text(encoding="utf-8")
    key = re.search(r"API Key\s+(\S+)", text)
    secret = re.search(r"Secret Key\s+(\S+)", text)
    if not (key and secret):
        raise ImwebError("키 파일에서 'API Key', 'Secret Key' 줄을 찾지 못했습니다.")
    return key.group(1), secret.group(1)


def write_key_file(path, key, secret):
    """키 파일(형식: 'API Key ...' / 'Secret Key ...')을 저장한다."""
    Path(path).write_text(f"API Key {key.strip()}\nSecret Key {secret.strip()}\n", encoding="utf-8")


class ImwebClient:
    def __init__(self, key_file=KEY_FILE, key=None, secret=None):
        """key/secret를 직접 주면(몰 설정의 '연결 확인') 키 파일 대신 그 값을 쓴다."""
        if key and secret:
            self.key, self.secret = key.strip(), secret.strip()
        else:
            self.key, self.secret = read_keys(key_file)
        self.token = None
        self._last = 0.0
        self._lock = threading.Lock()  # 여러 작업(갱신/적용)이 동시에 호출해도 간격을 지키기 위함

    def _request(self, method, path, params=None, form=None, auth=True, json_body=None):
        url = BASE + path
        if params:
            url += "?" + urllib.parse.urlencode(params)
        data = urllib.parse.urlencode(form, doseq=True).encode("utf-8") if form is not None else None
        if json_body is not None:
            data = json.dumps(json_body, ensure_ascii=False).encode("utf-8")
        relogin = False
        for attempt in range(6):
            with self._lock:
                wait = MIN_INTERVAL - (time.time() - self._last)
                if wait > 0:
                    time.sleep(wait)
                self._last = time.time()
            req = urllib.request.Request(url, data=data, method=method)
            if auth:
                req.add_header("access-token", self.token or "")
            if json_body is not None:
                req.add_header("Content-Type", "application/json")
            try:
                body = urllib.request.urlopen(req, timeout=60).read()
            except urllib.error.HTTPError as e:
                body = e.read()
            except urllib.error.URLError as e:
                raise ImwebError(f"인터넷 연결 오류: {e.reason}")
            try:
                res = json.loads(body.decode("utf-8"))
            except ValueError:
                raise ImwebError("서버 응답을 해석할 수 없습니다.")
            if res.get("code") == -7:  # TOO MANY REQUEST
                time.sleep(2 + attempt * 2)
                continue
            if res.get("code") == -2 and auth and not relogin:  # Error Token: 오래 쓰다 보면 토큰이 만료되므로 다시 발급받고 같은 요청을 한 번 더 보낸다
                relogin = True
                self.connect()
                continue
            if res.get("code") != 200:
                raise ImwebError(f"{res.get('msg')} (code {res.get('code')})")
            return res
        raise ImwebError("요청이 너무 많다는 응답이 계속됩니다. 잠시 후 다시 시도해 주세요.")

    def connect(self):
        res = self._request("GET", "/auth", params={"key": self.key, "secret": self.secret}, auth=False)
        self.token = res.get("access_token")
        if not self.token:
            raise ImwebError("토큰 발급에 실패했습니다.")

    def product_count(self):
        data = self._request("GET", "/shop/products", params={"limit": 1})["data"]
        return int(data["pagenation"]["data_count"])

    def list_products(self, progress=None):
        """전체 상품을 모두 가져온다. (offset 파라미터가 '페이지 번호' 역할)"""
        products, page, total = [], 1, 1
        while page <= total:
            data = self._request("GET", "/shop/products", params={"limit": PAGE_SIZE, "offset": page})["data"]
            total = int(data["pagenation"]["total_page"])
            products.extend(data["list"])
            if progress:
                progress(len(products), int(data["pagenation"]["data_count"]))
            page += 1
        return products

    def list_categories(self):
        """쇼핑몰 카테고리 트리: [{code, name, list: [{code, name}, ...]}, ...] (상위 → 하위 2단계)."""
        return self._request("GET", "/shop/categories")["data"] or []

    def get_product(self, no):
        return self._request("GET", f"/shop/products/{no}")["data"]

    def update_product(self, no, changes):
        """상품 수정: PATCH + JSON 본문, 바꿀 항목만 전송 (2026-10-26 테스트 상품으로 검증).

        주의: 같은 경로에 POST를 보내면 수정이 아니라 '신규 등록'이 되고,
        images를 함께 보내면 이미지 정보가 초기화된다. 그래서 changes에는 바꿀 필드만 넣는다.
        """
        if "images" in changes:
            raise ImwebError("images는 수정 대상에서 제외되어 있습니다.")
        return self._request("PATCH", f"/shop/products/{no}", json_body=changes)

    def update_images(self, no, urls):
        """상품 이미지 전체 교체: PATCH + JSON {"images": [이미지 주소, ...]} (2026-10-29 테스트 상품으로 검증).

        이미지 ID가 아니라 '이미지 주소(URL)'를 보내야 하고, 보낸 순서대로 저장되며 첫 번째가 썸네일이다.
        아임웹이 주소의 이미지를 받아 새 ID로 다시 올리므로 상품의 이미지 ID는 모두 바뀐다(이름·가격 등 다른 항목은 그대로).
        교체한 뒤에도 옛 이미지 주소는 열려서, 옛 주소를 다시 보내면 되돌릴 수 있다.
        """
        urls = [u for u in urls if u]
        if not urls:
            raise ImwebError("이미지 주소가 비어 있습니다.")
        return self._request("PATCH", f"/shop/products/{no}", json_body={"images": urls})
