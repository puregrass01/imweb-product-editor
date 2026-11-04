"""사용방법 매뉴얼의 화면 캡처(번호 표시 포함)를 다시 만든다. 프로그램 화면이 바뀐 뒤에 실행한다.

실행:  py 매뉴얼_캡처.py [상품정보.json] [출력폴더] [매칭표.xlsx]
  - 상품정보.json : 한국 몰 상품 저장본(기본 ../cache/KR/products.json)
  - 출력폴더      : 캡처를 저장할 곳(기본 이 폴더의 img)
  - 매칭표.xlsx   : 썸네일 일괄 화면 캡처에 쓸 기준 매칭표(기본 ../매칭표/썸네일_매칭표.xlsx)
쇼핑몰은 건드리지 않는다: 적용·되돌리기는 가짜 클라이언트로 돌리고, 백업·작업 내역·기준 매칭표는 임시 폴더를 쓴다.
캡처가 끝나면 `매뉴얼_만들기.py`의 번호 설명(①②③…)이 화면과 맞는지 확인하고 다시 실행해 HTML을 만든다.
(화면 캡처 중에는 마우스·키보드를 쓰지 말고, 프로그램 창이 다른 창에 가려지지 않게 두세요.)
"""
import faulthandler; faulthandler.enable()
import faulthandler; faulthandler.dump_traceback_later(900, exit=True)
import sys, json, time, shutil, copy, glob, os
from pathlib import Path
sys.stdout.reconfigure(encoding="utf-8")
HERE = Path(__file__).resolve().parents[2]  # 프로그램 폴더(manual -> @프로그램 데이터 -> 프로그램 폴더)
sys.path.insert(0, str(HERE / "@코드"))
import imweb_gui as g
STORE = HERE / "@프로그램 데이터(백업·캐시·사용방법)"  # backup·cache·manual이 모여 있는 폴더
from PIL import Image, ImageDraw, ImageFont, ImageGrab

KR_JSON = Path(sys.argv[1]) if len(sys.argv) > 1 else STORE / "cache" / "KR" / "products.json"
OUT = Path(sys.argv[2]) if len(sys.argv) > 2 else STORE / "manual" / "img"; OUT.mkdir(parents=True, exist_ok=True)
T = Path(os.environ.get("TEMP", ".")) / "manual_cap_tmp"; shutil.rmtree(T, ignore_errors=True); T.mkdir(parents=True)
g.BACKUP_DIR = T / "backup"; g.JOBS_FILE = g.BACKUP_DIR / "작업내역.json"
W = T / "매칭표"; W.mkdir(); g.TABLE_DIR = W; g.TABLE_FILE = W / "썸네일_매칭표.xlsx"; g.TABLE_OLD = W / "이전판"
TABLE_SRC = Path(sys.argv[3]) if len(sys.argv) > 3 else HERE / "매칭표" / "썸네일_매칭표.xlsx"
shutil.copy2(TABLE_SRC, g.TABLE_FILE)
kr = json.load(open(KR_JSON, encoding="utf-8"))
if isinstance(kr, dict):
    kr = kr.get("products", [])  # 프로그램의 저장본(cache/KR/products.json) 형식
KRD = {str(p["no"]): p for p in kr}
CAP = STORE / "manual" / "_캡처용"; shutil.rmtree(CAP, ignore_errors=True)
DEMO = CAP / "새 썸네일 폴더"; DEMO_ONE = CAP / "내려받은 이미지"; PRACTICE = STORE / "manual" / "연습용_이미지"
for d_ in (DEMO, DEMO_ONE, PRACTICE):
    d_.mkdir(parents=True, exist_ok=True)


def tagged(no, dst, label):
    """그 상품의 지금 썸네일을 내려받아 모서리에 라벨을 붙인 ‘새 이미지’ 샘플을 만든다(지금과 바뀐 후가 눈에 띄게 다르도록)."""
    import io, urllib.request
    url = g.img_urls(KRD[no])[0]
    im = Image.open(io.BytesIO(urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=20).read())).convert("RGB")
    d = ImageDraw.Draw(im); w, h = im.size
    f = ImageFont.truetype(r"C:\Windows\Fonts\malgunbd.ttf", max(w // 14, 18))
    tw = d.textlength(label, font=f)
    d.rectangle((0, 0, tw + 28, w // 14 + 22), fill=(214, 40, 40))
    d.text((14, 8), label, fill="white", font=f)
    im.save(dst, quality=92)


tagged("1388", DEMO / "2시리즈_1세대_14.04-21.07_썸네일.jpg", "새 이미지")
tagged("1389", DEMO / "3시리즈_6세대_12.03-19.09_썸네일.jpg", "새 이미지")
tagged("1390", DEMO / "4시리즈_1세대_14.05-20.10_썸네일.jpg", "새 이미지")
tagged("1388", DEMO / "아무거나 No.101.jpg", "새 이미지")
tagged("1387", DEMO_ONE / "1시리즈_2세대_12.03-19.05_썸네일.jpg", "새 이미지")
tagged("2162", PRACTICE / "2162_연습용_썸네일.jpg", "연습용")
app = g.App(); app.geometry("1500x900+0+0"); app.attributes("-topmost", True)
app.write_cache = lambda *a, **k: None; app.save_cache_async = lambda: None


class Fake:
    """가짜 쇼핑몰: 실제 몰에는 아무것도 보내지 않는다."""
    def __init__(self, sid):
        base = kr if sid == "KR" else app._load_shop_products(next(s for s in app.shops if s["id"] == sid))
        self.sid, self.d, self.n = sid, {str(p["no"]): copy.deepcopy(p) for p in base}, 0
    def get_product(self, no): return copy.deepcopy(self.d[no])
    def update_product(self, no, changes): self.d[no].update(changes)
    def update_images(self, no, urls):
        self.n += 1; ids = [f"fx{self.sid}{self.n}{i}" for i in range(len(urls))]
        self.d[no]["images"] = ids; self.d[no]["image_url"] = {i: f"Sx/{self.sid}{self.n}{k}.jpg" for k, i in enumerate(ids)}
    def connect(self): pass
    def product_count(self): return len(self.d)
    def list_products(self, progress=None):
        items = [copy.deepcopy(p) for p in self.d.values()]
        if progress: progress(len(items), len(items))
        return items
    def list_categories(self): return []


fakes = {sid: Fake(sid) for sid in ("KR", "US", "JP")}
app.get_client = lambda sh=None: fakes[(sh or app.shop)["id"]]
app.ask = lambda *a, **k: True



def pump(sec=0.6):
    t = time.time()
    while time.time() - t < sec:
        app.update(); time.sleep(0.02)


def find_text(text, root=None, depth=0):
    """버튼·라벨의 글자로 위젯 찾기(HtmlFrame 같은 특수 위젯 안은 뒤지지 않는다)."""
    root = root or app
    for w in root.winfo_children():
        cls = w.winfo_class()
        if cls in ("Label", "TButton", "Button") and w.winfo_ismapped():
            try:
                if w.cget("text") == text:
                    return w
            except Exception:
                pass
        elif cls in ("Frame", "TFrame") and depth < 4:
            r = find_text(text, w, depth + 1)
            if r:
                return r
    return None


def ask_shot(name):
    """app.ask 대신 쓴다: 확인 창이 뜨면 번호(① 안내 내용 ② 확인 버튼)를 표시해 찍은 뒤 확인을 눌러 진행한다."""
    def _ask(title, body, ok, cancel="취소", primary_is_ok=True):
        def snap():
            dlg = next((w for w in app.winfo_children() if isinstance(w, g.Dialog)), None)
            if dlg is None:
                return
            dlg.attributes("-topmost", True); dlg.lift(); app.update(); time.sleep(0.6); app.update()
            x0, y0, w0, h0 = dlg.winfo_rootx(), dlg.winfo_rooty(), dlg.winfo_width(), dlg.winfo_height()
            im = ImageGrab.grab((x0, y0, x0 + w0, y0 + h0)).convert("RGB")
            d = ImageDraw.Draw(im)
            labels = [w for w in dlg.winfo_children()[0].winfo_children() if w.winfo_class() == "Label"]
            okb = find_text(ok, dlg)
            for n_, wd in ((1, labels[1] if len(labels) > 1 else None), (2, okb)):
                if wd is None:
                    continue
                x, y, w_, h_ = wd.winfo_rootx() - x0, wd.winfo_rooty() - y0, wd.winfo_width(), wd.winfo_height()
                d.rounded_rectangle((x - 4, y - 4, x + w_ + 4, y + h_ + 4), radius=6, outline=RED, width=3)
                bx, by = max(x - 8, 16), max(y - 8, 16)
                d.ellipse((bx - 13, by - 13, bx + 13, by + 13), fill=RED)
                d.text((bx, by - 1), str(n_), fill="white", font=FONT, anchor="mm")
            im.save(OUT / name); print("shot", name)
            dlg._close(True)
        app.after(1800, snap)
        return g.Dialog(app, title, body, ok, cancel, primary_is_ok).result
    return _ask


RED = (214, 40, 40)
DISPLAY_W = 1110  # 매뉴얼에 넣는 캡처의 가로 크기(px)
FONT = ImageFont.truetype(r"C:\Windows\Fonts\malgunbd.ttf", 22)


def shot(name, marks=(), crop=None):
    """marks: [(번호, 위젯 또는 (x,y,w,h), 여백)] — 위젯 둘레에 빨간 상자와 번호를 그린다."""
    app.lift(); pump(1.6)
    x0, y0, w0, h0 = app.winfo_rootx(), app.winfo_rooty(), app.winfo_width(), app.winfo_height()
    im = ImageGrab.grab((x0, y0, x0 + w0, y0 + h0)).convert("RGB")
    d = ImageDraw.Draw(im)
    for n, wd, pad in marks:
        if wd is None:
            print("  (mark skipped)", n); continue
        if isinstance(wd, tuple):
            x, y, w, h = wd
        else:
            x, y, w, h = wd.winfo_rootx() - x0, wd.winfo_rooty() - y0, wd.winfo_width(), wd.winfo_height()
        d.rounded_rectangle((x - pad, y - pad, x + w + pad, y + h + pad), radius=6, outline=RED, width=3)
        bx, by = max(x - pad - 4, 16), max(y - pad - 4, 16)
        d.ellipse((bx - 13, by - 13, bx + 13, by + 13), fill=RED)
        d.text((bx, by - 1), str(n), fill="white", font=FONT, anchor="mm")
    if crop:
        im = im.crop(crop)
    if im.width > DISPLAY_W:  # 팝업에서 거의 줄이지 않고 보이도록 미리 고품질로 줄여 둔다(팝업이 크게 줄이면 글자가 뭉개진다)
        im = im.resize((DISPLAY_W, round(im.height * DISPLAY_W / im.width)), Image.LANCZOS)
    im.save(OUT / name, optimize=True)
    print("shot", name)


app.status.grid_remove()  # 아래쪽 상태·로그 줄은 캡처에 넣지 않는다
pump(1.5); app.set_products(kr); app.refresh_list(); pump(0.8)
hist_btn, man_btn = find_text("작업 내역·되돌리기"), find_text("사용방법")

# ---------- 시작 화면
shot("01_시작화면.png", [(1, app.hdr_seg, 4), (2, (30, 105, 392, 48), 3), (3, app.tree, 0), (4, hist_btn, 3), (5, man_btn, 3)])

# ---------- 상세페이지 수정(상품 1개)
app.open_from_list("1387"); pump(2.5)
shot("02_상세_열림.png", [(1, app.tab_lbl["detail"], 6), (2, app.code_box, 0), (3, app.prev_box, 0), (4, app.btn_pri, 3), (5, app.flag_seg, 4), (6, app.act_chips, 4)])
alt = "광각 사이드미러 장착 간편 교체"
txt = app.get_text()
print("alt in content:", alt in txt)
# 코드 영역에서 문구 하나를 고친 상태
if app.sec_mode:
    it = next(i for i in app.sec_items if alt in i["text"].get("1.0", "end"))
    w = it["text"]; idx = w.search(alt, "1.0")
    w.delete(idx, f"{idx}+{len(alt)}c"); w.insert(idx, "광각 사이드미러 장착 · 간편 교체 안내")
else:
    w = app.editor; idx = w.search(alt, "1.0")
    w.delete(idx, f"{idx}+{len(alt)}c"); w.insert(idx, "광각 사이드미러 장착 · 간편 교체 안내")
pump(1.5)
shot("03_상세_수정중.png", [(1, app.btn_sec, 3), (2, app.btn_pri, 3), (3, app.badge, 4)])
app.view_mode.set("diff"); app.apply_view_mode(); pump(1.5)
shot("04_상세_변경전후비교.png", [(1, app.single_diff, 0), (2, app.btn_pri, 3)])
app.view_mode.set("both"); app.apply_view_mode(); pump(1)
app._toggle_t_market("US"); app._toggle_t_market("JP"); pump(0.8)
shot("04b_상세_수정사항적용마켓.png", [(1, app.act_chips, 4), (2, app.btn_pri, 3)])
app.ask = ask_shot("04c_상세_적용확인창.png")
app.apply_single(); pump(10)
app.ask = lambda *a, **k: True
shot("04d_상세_다른마켓결과.png", [(1, app.banner, 3)])
app.hide_banner(); pump(0.5)

# ---------- 상세페이지 일괄 수정
app.close_product(); app.show_view("empty"); pump(1)
app.change_checks({"1388", "1389", "1390"}); pump(1)
shot("05_일괄_선택.png", [(1, (18, 200, 62, 520), 0), (2, app.btn_row, 3), (3, app.btn_bulk, 3), (4, app.btn_bulk_thumb, 3)])
app.start_bulk(); pump(2)
app.clear_rules(); app.rule_rows[0]["find"].insert("1.0", alt); app.rule_rows[0]["repl"].insert("1.0", "광각 사이드미러 장착 · 간편 교체 안내"); pump(1)
shot("06_일괄_1단계.png", [(1, app.stepbar, 2), (2, app.rules_box if hasattr(app, "rules_box") else None, 3), (3, app.market_frame, 3), (4, app.btn_pri, 3)])
app.bulk_preview(); pump(9)
shot("07_일괄_2단계.png", [(1, app.rule_tbl_box, 3), (2, app.chg_list, 3), (3, app.b2_right, 0), (4, app.btn_pri, 3)])
app.go_step(3); pump(2)
shot("08_일괄_3단계.png", [(1, app.sum3_grid, 3), (2, app.btn_pri, 3), (3, app.btn_back, 3)])
app.apply_bulk(); pump(9)
shot("09_일괄_결과.png", [(1, app.res_head, 3), (2, app.btn_sec, 3), (3, app.btn_pri, 3)])
app.close_result() if hasattr(app, "close_result") else None; pump(1)
app.show_view("empty"); app.change_checks(set()); pump(1)

# ---------- 썸네일 수정(상품 1개)
app.open_from_list("1387"); pump(2); app.go_tab("thumb"); pump(2)
btn1 = next(b for p, n, b in app.t_card_btns if p is app.t_guide_prod and n == 1)
shot("10_썸네일_열림.png", [(1, app.tab_lbl["thumb"], 6), (2, btn1, 3), (3, app.t_prev_box, 0), (4, app.act_chips, 4), (5, app.t_flag, 4)])
g.filedialog.askopenfilenames = lambda **k: (str(DEMO_ONE / "1시리즈_2세대_12.03-19.05_썸네일.jpg"),)
app.pick_thumb_files(); pump(3)
app.t_guide_open = False; app._thumb_chrome(); pump(0.8)
shot("11_썸네일_고른뒤.png", [(1, app.t_prev_box, 0), (2, app.act_chips, 4), (3, app.btn_pri, 3), (4, app.btn_sec, 3)])
app.clear_thumb_input(); pump(1)
app.show_view("empty"); pump(1)

# ---------- 썸네일 일괄 수정
app.change_checks({"1388", "1389", "1390"}); pump(1)
app.open_thumbs(); pump(3)
btn_make = app.t_btn_make; btn2 = next(b for p, n, b in app.t_card_btns if p is app.t_guide_bulk and n == 2)
shot("12_썸네일일괄_열림.png", [(1, app.stepbar, 2), (2, btn_make, 3), (3, btn2, 3), (4, app.t_map_desc, 3)])
g.filedialog.askdirectory = lambda **k: str(DEMO)
app.find_thumb_images(); pump(4)
shot("13_썸네일일괄_폴더찾은뒤.png", [(1, app.t_prev_box, 0), (2, app.t_note, 3) if app.t_note.winfo_ismapped() else (2, app.t_sub, 3), (3, app.t_edit_btn, 3), (4, app.btn_pri, 3)])
app.toggle_thumb_input(); pump(1.5)
shot("14_썸네일일괄_입력내용.png", [(1, app.t_in_box, 0), (2, app.t_edit_btn, 3), (3, app.t_prev_box, 0)])
app.toggle_thumb_input(); pump(0.5)
app.apply_thumbs(list(app.thumb_rows)); pump(10)  # 작업 내역 화면용(가짜 몰에만 적용)
app.show_view("empty"); pump(1)
app.show_view("empty"); app.change_checks(set()); pump(1)

# ---------- 작업 내역
app.open_history(); pump(2)
hw = app.history_win
hw.lift(); hw.attributes("-topmost", True); pump(1.5)
x, y, w, h = hw.winfo_rootx(), hw.winfo_rooty(), hw.winfo_width(), hw.winfo_height()
ImageGrab.grab((x, y, x + w, y + h)).convert("RGB").save(OUT / "15_작업내역.png"); print("shot 15_작업내역.png")
hw.destroy()
app.destroy()
shutil.rmtree(CAP, ignore_errors=True)
print("done")
