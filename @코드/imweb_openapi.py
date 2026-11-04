"""아임웹 새 OpenAPI(openapi.imweb.me) 클라이언트 — 언어(국기) 버전별 상품 상세 설명 조회/수정.

- 한국·미국·일본 몰은 같은 상품(상품번호 동일)의 언어 버전(유닛, unitCode)이다.
- 기존 v2 API(api.imweb.me/v2)는 기본(한국) 버전만 다루므로, 다른 언어 버전은 이 OpenAPI로 처리한다.
- 인증: OAuth 2.0 인가 코드 방식. 아임웹 개발자센터에서 앱을 등록(Client ID/Secret, Redirect URI)하고
  사이트에서 한 번 승인하면 access/refresh 토큰을 이 설정 파일에 저장하고, 만료되면 자동으로 갱신한다.
- 목록 응답에는 상세 설명이 없어서(상품 80개 필드 중 content 없음), 내용은 상품 단건 조회로 받는다.

설정 파일(아임웹_OpenAPI_설정.json)에는 Client Secret/토큰이 들어 있으므로 공유·업로드 금지.
"""
import base64
import json
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

from imweb_api import ImwebError

BASE = "https://openapi.imweb.me"
from imweb_paths import DATA_DIR

CONFIG_FILE = DATA_DIR / "아임웹_OpenAPI_설정.json"  # 설치판은 문서\아임웹상품수정기 폴더
SCOPES = "site-info:read product:read product:write"
MIN_INTERVAL = 0.3
PAGE_SIZE = 100


class AuthError(ImwebError):
    """토큰이 없거나 만료/거부됨."""


def build_multipart(fields):
    boundary = "----imweb" + uuid.uuid4().hex
    body = b""
    for k, v in fields.items():
        body += f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n'.encode("utf-8") + str(v).encode("utf-8") + b"\r\n"
    body += f"--{boundary}--\r\n".encode("utf-8")
    return body, f"multipart/form-data; boundary={boundary}"


def extract_code(text):
    """주소창에서 복사한 전체 주소(…?code=XXX&state=…) 또는 코드만 붙여 넣어도 인가 코드를 뽑는다."""
    text = (text or "").strip()
    if "code=" in text:
        q = urllib.parse.urlparse(text).query or text.split("?", 1)[-1]
        vals = urllib.parse.parse_qs(q).get("code")
        if vals:
            return vals[0]
    return text


def wait_for_code(redirect_uri, state, timeout=180):
    """redirect_uri가 http://localhost:포트/경로 이면 승인 후 브라우저가 돌려주는 인가 코드를 직접 받는다.
    그 외 주소면 None(이 경우 사용자가 주소창의 코드를 붙여 넣는다)."""
    u = urllib.parse.urlparse(redirect_uri)
    if u.scheme != "http" or u.hostname not in ("localhost", "127.0.0.1") or not u.port:
        return None
    got = {}

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            if q.get("state", [state])[0] == state and q.get("code"):
                got["code"] = q["code"][0]
                msg = "승인이 완료되었어요. 이 창을 닫고 프로그램으로 돌아가세요."
            else:
                msg = "승인 정보를 확인하지 못했어요. 프로그램에서 다시 시도해 주세요."
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(f"<html><meta charset='utf-8'><body style='font-family:sans-serif;padding:40px'><h2>{msg}</h2></body></html>".encode("utf-8"))

        def log_message(self, *a):
            pass

    try:
        srv = HTTPServer(("127.0.0.1", u.port), Handler)
    except OSError as e:
        raise ImwebError(f"승인 결과를 받을 포트 {u.port}를 열 수 없어요. ({e})")
    srv.timeout = 1
    end = time.time() + timeout
    try:
        while time.time() < end and "code" not in got:
            srv.handle_request()
    finally:
        srv.server_close()
    return got.get("code")


class OpenApi:
    def __init__(self, config_file=CONFIG_FILE, base=BASE):
        self.path = Path(config_file)
        self.base = base.rstrip("/")
        self.cfg = {}
        self._lock = threading.Lock()
        self._last = 0.0
        self.load()

    # ---------- 설정 ----------
    def load(self):
        try:
            self.cfg = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            self.cfg = {}

    def save(self):
        self.path.write_text(json.dumps(self.cfg, ensure_ascii=False, indent=1), encoding="utf-8")

    def set_app(self, client_id, client_secret, site_code, redirect_uri):
        new = {"client_id": client_id.strip(), "client_secret": client_secret.strip(), "site_code": site_code.strip(), "redirect_uri": redirect_uri.strip()}
        if new["client_id"] != self.cfg.get("client_id") or new["client_secret"] != self.cfg.get("client_secret"):
            for k in ("access_token", "refresh_token", "expires_at"):  # 앱이 바뀌면 기존 승인은 무효
                self.cfg.pop(k, None)
        self.cfg.update(new)
        self.save()

    @property
    def configured(self):
        return all(self.cfg.get(k) for k in ("client_id", "client_secret", "site_code", "redirect_uri"))

    @property
    def connected(self):
        return self.configured and bool(self.cfg.get("refresh_token") or self.cfg.get("access_token"))

    # ---------- OAuth ----------
    def authorize_url(self, state):
        q = {"responseType": "code", "clientId": self.cfg["client_id"], "redirectUri": self.cfg["redirect_uri"],
             "scope": SCOPES, "state": state, "siteCode": self.cfg["site_code"]}
        return f"{self.base}/oauth2/authorize?" + urllib.parse.urlencode(q, quote_via=urllib.parse.quote)

    def _token_request(self, fields):
        cid, sec = self.cfg["client_id"], self.cfg["client_secret"]
        body = {"clientId": cid, "clientSecret": sec, **fields}
        req = urllib.request.Request(self.base + "/oauth2/token", data=urllib.parse.urlencode(body).encode("utf-8"), method="POST")
        req.add_header("Content-Type", "application/x-www-form-urlencoded")
        req.add_header("Authorization", "Basic " + base64.b64encode(f"{cid}:{sec}".encode("utf-8")).decode("ascii"))
        res = self._send(req)
        d = res.get("data") if isinstance(res.get("data"), dict) else res
        at = d.get("accessToken") or d.get("access_token")
        if not at:
            raise ImwebError("토큰 응답을 해석하지 못했어요.")
        self.cfg["access_token"] = at
        rt = d.get("refreshToken") or d.get("refresh_token")
        if rt:
            self.cfg["refresh_token"] = rt
        ex = d.get("expiresIn") or d.get("expires_in")
        self.cfg["expires_at"] = (time.time() + int(ex) - 60) if ex else 0
        self.save()

    def exchange_code(self, code):
        self._token_request({"grantType": "authorization_code", "redirectUri": self.cfg["redirect_uri"], "code": code})

    def refresh(self):
        rt = self.cfg.get("refresh_token")
        if not rt:
            raise AuthError("승인 정보가 만료됐어요. ‘몰 설정’에서 다시 승인해 주세요.")
        self._token_request({"grantType": "refresh_token", "refreshToken": rt})

    def ensure_token(self):
        if not self.connected:
            raise AuthError("미국·일본 연결이 아직 안 됐어요. 상단 ‘몰 설정’에서 아임웹 OpenAPI를 연결해 주세요.")
        exp = self.cfg.get("expires_at") or 0
        if (exp and time.time() >= exp) or not self.cfg.get("access_token"):
            self.refresh()

    # ---------- 요청 ----------
    def _send(self, req):
        try:
            body = urllib.request.urlopen(req, timeout=60).read()
        except urllib.error.HTTPError as e:
            body, status = e.read(), e.code
        except urllib.error.URLError as e:
            raise ImwebError(f"인터넷 연결 오류: {e.reason}")
        else:
            status = 200
        try:
            res = json.loads(body.decode("utf-8")) if body else {}
        except ValueError:
            raise ImwebError(f"서버 응답을 해석할 수 없습니다. (HTTP {status})")
        code = res.get("statusCode", status)
        if status == 401 or code == 401:
            raise AuthError(res.get("message") or "인증이 필요해요.")
        if status >= 400 or (isinstance(code, int) and code >= 400):
            raise ImwebError(f"{res.get('message') or '요청에 실패했어요.'} (code {res.get('errorCode') or code})")
        return res

    def request(self, method, path, params=None, multipart=None):
        url = self.base + path + (("?" + urllib.parse.urlencode(params)) if params else "")
        refreshed = False
        for attempt in range(6):
            self.ensure_token()
            data, ctype = (build_multipart(multipart) if multipart is not None else (None, None))
            req = urllib.request.Request(url, data=data, method=method)
            req.add_header("Authorization", "Bearer " + self.cfg["access_token"])
            if ctype:
                req.add_header("Content-Type", ctype)
            with self._lock:
                wait = MIN_INTERVAL - (time.time() - self._last)
                if wait > 0:
                    time.sleep(wait)
                self._last = time.time()
            try:
                return self._send(req).get("data")
            except AuthError:
                if refreshed:
                    raise
                refreshed = True
                self.refresh()  # 한 번만 갱신해서 재시도
        raise ImwebError("요청이 계속 실패해요. 잠시 후 다시 시도해 주세요.")

    # ---------- API ----------
    def site_info(self):
        return self.request("GET", "/site-info") or {}

    def unit_info(self, unit_code):
        return self.request("GET", f"/site-info/unit/{unit_code}") or {}

    def units(self):
        """사이트의 언어(유닛) 목록: [{unitCode, name, currency, langCode}]"""
        out = []
        for u in (self.site_info().get("unitList") or []):
            try:
                info = self.unit_info(u["unitCode"])
            except ImwebError:
                info = {}
            out.append({"unitCode": u["unitCode"], "name": u.get("name", ""), "currency": u.get("currency", ""), "langCode": info.get("langCode", "")})
        return out

    def products_page(self, unit_code, page, limit=PAGE_SIZE):
        return self.request("GET", "/products", params={"page": page, "limit": limit, "unitCode": unit_code}) or {}

    def product(self, prod_no, unit_code):
        return self.request("GET", f"/products/{prod_no}", params={"unitCode": unit_code}) or {}

    def patch_description(self, prod_no, unit_code, text):
        return self.request("PATCH", f"/products/{prod_no}", multipart={"unitCode": unit_code, "description": text})


def normalize(d, with_content):
    """OpenAPI 상품 -> 앱이 쓰는 v2 형태의 사전."""
    return {"no": d.get("prodNo"), "name": d.get("name"), "content": (d.get("content") or "") if with_content else None,
            "price": d.get("price"), "categories": d.get("categories") or [], "images": d.get("productImages") or [],
            "brand": d.get("brand"), "prod_status": d.get("prodStatus"), "edit_time": d.get("editTime"), "unit_code": d.get("unitCode")}


class UnitClient:
    """앱이 쓰는 ImwebClient 인터페이스(목록/조회/수정)를 OpenAPI 유닛 하나에 맞춘 어댑터."""

    def __init__(self, api, unit_code):
        self.api, self.unit = api, unit_code

    def connect(self):
        self.api.ensure_token()

    def product_count(self):
        return int(self.api.products_page(self.unit, 1, 1).get("totalCount", 0))

    def list_products(self, progress=None):
        """이름·가격 등 기본 정보만(상세 설명 content는 None). 내용은 get_product로 필요할 때 받는다."""
        items, page, total_pages = [], 1, 1
        while page <= total_pages:
            data = self.api.products_page(self.unit, page)
            total_pages = int(data.get("totalPage") or 1)
            items.extend(normalize(p, False) for p in (data.get("list") or []))
            if progress:
                progress(len(items), int(data.get("totalCount") or len(items)))
            page += 1
        return items

    def get_product(self, no):
        return normalize(self.api.product(no, self.unit), True)

    def update_product(self, no, changes):
        extra = set(changes) - {"content"}
        if extra:
            raise ImwebError(f"지원하지 않는 수정 항목입니다: {sorted(extra)}")
        return self.api.patch_description(no, self.unit, changes["content"])

    def list_categories(self):
        raise ImwebError("카테고리 목록은 한국 몰 것을 함께 사용합니다.")
