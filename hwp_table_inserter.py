# 한글 표 삽입기 v2.3
#
# 한 목록에 모든 표가 나옵니다. 항목을 누르면 열려 있는 한글의 커서 위치에 표가 들어갑니다.
#   - templates 폴더의 디자인 견본(.hwpx) : 위쪽 [줄]·[칸]에 정한 크기로 만들어 넣습니다.
#     (3줄·2칸 이상이고 병합이 없는 표만 크기를 바꿀 수 있고, 아니면 그대로 넣는 표로 취급합니다)
#   - fixed 폴더의 한글 파일(.hwp/.hwpx)  : 그대로 넣습니다.
# 항목에 마우스를 올리면 옆에 표 모양이 큰 미리보기로 나옵니다.
# 필요 파일: 같은 폴더의 hwp_table_builder.py
import io
import base64
import json
import os
import time
import zipfile
from tkinter import simpledialog
import sys
import tkinter as tk
import tkinter.font as tkfont
import threading
import subprocess

try:
    import pythoncom
    import win32com.client as win32

    HAS_WIN32 = True
except Exception:  # pywin32가 없으면 화면은 뜨되 삽입할 때 안내 메시지를 보여 준다
    HAS_WIN32 = False

from hwp_table_builder import build_table_hwpx, describe_table, parametrize_problem, TemplateError

try:  # 접속 승인 모듈(승인 서버: 딸깍 지도·법령 뷰어와 같은 서버)
    import hwp_access
except Exception:
    hwp_access = None

try:  # 자동 업데이트 모듈(없어도 프로그램은 그대로 돌아간다)
    import hwp_updater
except Exception:
    hwp_updater = None

APP_VERSION = "2.3"
DEFAULT_UPDATE_REPO = "ljaewook97-dot/hwp-table-inserter"  # 새로 받은 사람도 따로 입력하지 않아도 자동 업데이트가 연결된다
# exe로 묶어 실행할 때는 exe가 있는 폴더를, 그냥 실행할 때는 이 파일이 있는 폴더를 기준으로 삼는다
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")  # 줄·칸을 정해 만드는 디자인 견본
FIXED_DIR = os.path.join(BASE_DIR, "fixed")  # 그대로 넣는 표
CACHE_DIR = os.path.join(BASE_DIR, "_cache")
SETTINGS_PATH = os.path.join(BASE_DIR, "settings.json")

# ---------- 색상 ----------
THEMES = {
    "light": dict(
        bg="#F6F6F7", card="#FFFFFF", border="#E3E3E7", text="#1C1C1F", sub="#6B6B76", faint="#A1A1AA",
        accent="#5B5BD6", accent_soft="#ECECFB", hover="#F1F1F4", field="#EDEDF0", group="#EFEFF4",
        ok="#2F9E6B", err="#D14343", paper="#FFFFFF", paper_line="#E3E3E7", on_accent="#FFFFFF",
    ),
    "dark": dict(
        bg="#121216", card="#1D1D23", border="#42424E", text="#F5F5FA", sub="#B4B4C2", faint="#8E8E9C",
        accent="#A9A9FF", accent_soft="#34345A", hover="#33334A", field="#2B2B35", group="#2C2C38",
        ok="#6EE7A8", err="#FF9B9B", paper="#FFFFFF", paper_line="#42424E", on_accent="#121216",
    ),
    "midnight": dict(
        bg="#0E1522", card="#162033", border="#3A4B68", text="#EAF1FF", sub="#A3B5D2", faint="#7F93B3",
        accent="#5CB8FF", accent_soft="#1F3B5E", hover="#223250", field="#1C2940", group="#1B2842",
        ok="#5EE0A0", err="#FF8E8E", paper="#FFFFFF", paper_line="#3A4B68", on_accent="#0E1522",
    ),
    "forest": dict(
        bg="#0F1914", card="#17241D", border="#3B5546", text="#EAF6EE", sub="#A5C0B0", faint="#7E9A89",
        accent="#8BE0A4", accent_soft="#25402F", hover="#223529", field="#1E2D25", group="#1D2C23",
        ok="#B5F2C8", err="#FF9B9B", paper="#FFFFFF", paper_line="#3B5546", on_accent="#0F1914",
    ),
    "graphite": dict(
        bg="#2A2C30", card="#34363B", border="#585B62", text="#F2F3F5", sub="#B7BAC1", faint="#8C9098",
        accent="#F2A93B", accent_soft="#4D4130", hover="#45484E", field="#3C3F45", group="#3F4248",
        ok="#7BDCA0", err="#FF9A9A", paper="#FFFFFF", paper_line="#585B62", on_accent="#1C1D20",
    ),
    "contrast": dict(
        bg="#000000", card="#0B0B0B", border="#8C8C8C", text="#FFFFFF", sub="#E2E2E2", faint="#BDBDBD",
        accent="#FFE600", accent_soft="#3D3700", hover="#2A2A2A", field="#1C1C1C", group="#202020",
        ok="#7CFFB0", err="#FF8080", paper="#FFFFFF", paper_line="#8C8C8C", on_accent="#000000",
    ),
    "sand": dict(
        bg="#F4EFE6", card="#FFFBF3", border="#DDD2BF", text="#2B2418", sub="#6F6350", faint="#A39679",
        accent="#B4691F", accent_soft="#F3E2CB", hover="#EFE6D4", field="#EAE0CD", group="#EDE3D0",
        ok="#3F8F55", err="#C23B3B", paper="#FFFFFF", paper_line="#DDD2BF", on_accent="#FFFFFF",
    ),
    "mint": dict(
        bg="#EEF6F4", card="#FFFFFF", border="#CFE2DD", text="#17302B", sub="#55756E", faint="#93B0A8",
        accent="#0F9D8A", accent_soft="#D5F0EA", hover="#E3F1EE", field="#E0EEEA", group="#E1F0EC",
        ok="#2F9E6B", err="#D14343", paper="#FFFFFF", paper_line="#CFE2DD", on_accent="#FFFFFF",
    ),
    "rose": dict(
        bg="#FAF1F3", card="#FFFFFF", border="#EBD3D9", text="#3A1F27", sub="#85606B", faint="#BC9AA5",
        accent="#D6406F", accent_soft="#FBE0E8", hover="#F6E7EB", field="#F3E2E7", group="#F5E6EA",
        ok="#2F9E6B", err="#C23B3B", paper="#FFFFFF", paper_line="#EBD3D9", on_accent="#FFFFFF",
    ),
    "sky": dict(
        bg="#EDF3FA", card="#FFFFFF", border="#D0DDEC", text="#172A40", sub="#566E8A", faint="#93A8C0",
        accent="#2F6FDB", accent_soft="#DCE8FB", hover="#E3ECF7", field="#E0E9F5", group="#E1EAF6",
        ok="#2F9E6B", err="#D14343", paper="#FFFFFF", paper_line="#D0DDEC", on_accent="#FFFFFF",
    ),
}
THEME_NAMES = [("light", "밝음"), ("sand", "모래"), ("mint", "민트"), ("rose", "로즈"), ("sky", "하늘"),
               ("dark", "어둠"), ("midnight", "미드나잇"), ("forest", "숲"), ("graphite", "그라파이트"), ("contrast", "고대비")]


def _soften_borders():
    """테두리·구분선 색을 배경 쪽으로 조금 당겨 은은하게(고대비 테마는 그대로)."""
    for name, t in THEMES.items():
        if name == "contrast":
            continue
        a, b = t["border"], t["bg"]
        t["border"] = "#%02X%02X%02X" % tuple(int(int(a[i:i + 2], 16) * 0.68 + int(b[i:i + 2], 16) * 0.32) for i in (1, 3, 5))


_soften_borders()


def _rgb(h):
    return [int(h[i:i + 2], 16) for i in (1, 3, 5)]


def lerp_color(a, b, t):
    ra, rb = _rgb(a), _rgb(b)
    return "#%02X%02X%02X" % tuple(int(ra[i] + (rb[i] - ra[i]) * t) for i in range(3))


def _rrect(cv, x1, y1, x2, y2, r, **kw):
    """둥근 모서리 사각형(캔버스). r 은 높이·너비의 절반을 넘지 않게 줄인다."""
    r = max(0, min(r, (x2 - x1) / 2.0, (y2 - y1) / 2.0))
    if r < 1:
        return cv.create_rectangle(x1, y1, x2, y2, **kw)
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return cv.create_polygon(pts, smooth=True, **kw)


def _round_window(win):
    """윈도우 11 에서 창 모서리를 둥글게(윈도우 10 이하·다른 OS 에서는 아무 일도 안 함)."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        win.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(win.winfo_id()) or win.winfo_id()
        v = ctypes.c_int(2)  # DWMWCP_ROUND
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 33, ctypes.byref(v), ctypes.sizeof(v))
    except Exception:
        pass


def _mixc(a, b, t):
    """a 색에 b 색을 t(0~1) 만큼 섞는다('#RRGGBB')."""
    try:
        pa = [int(a[i:i + 2], 16) for i in (1, 3, 5)]
        pb = [int(b[i:i + 2], 16) for i in (1, 3, 5)]
        return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(pa, pb))
    except Exception:
        return a


def _register_fonts(base_dir):
    """Pretendard 글꼴 파일(fonts 폴더 또는 한 단계 위 fonts 폴더)을 이 프로그램에서만 쓰게 등록(윈도우)."""
    if os.name != "nt":
        return
    try:
        import ctypes
        for d in (os.path.join(base_dir, "fonts"), os.path.join(os.path.dirname(base_dir), "fonts")):
            if not os.path.isdir(d):
                continue
            for fn in os.listdir(d):
                if fn.lower() in ("pretendard-regular.otf", "pretendard-bold.otf"):
                    ctypes.windll.gdi32.AddFontResourceExW(os.path.join(d, fn), 0x10, 0)
    except Exception:
        pass


def ease(t):  # 처음엔 빠르고 끝에서 부드럽게 멈추는 곡선
    return 1 - (1 - t) ** 3


# ---------- 한글 연결 (누를 때마다 새로 찾음: 튕긴 한글의 죽은 개체를 붙잡지 않으려고) ----------
_HWP_READY = set()  # 보안 모듈을 이미 등록한 개체(id)


def _is_visible(hwp):
    """한글 창(문서 탭 여러 개일 수 있음) 중 하나라도 화면에 보이면 True. 예전엔 0번 창만 봐서, 0번이 숨은 창이면 못 찾았다"""
    try:
        wins = hwp.XHwpWindows
        n = int(wins.Count)
    except Exception:
        return False
    try:
        if wins.Active_XHwpWindow.Visible:
            return True
    except Exception:
        pass
    for i in range(n):
        try:
            if wins.Item(i).Visible:
                return True
        except Exception:
            continue
    return False


def get_hwp():
    """화면에 보이는 한글 개체를 돌려준다. 없으면 None.
    한글이 튕겼다 다시 켜지면 개체 이름(!HwpObject.130.1)이 똑같아서, 이름으로 개체를 재사용하면
    죽은 개체를 계속 붙잡는다. 그래서 눌릴 때마다 실행 중 목록에서 새로 가져온다(밀리초 단위라 느리지 않음)."""
    if not HAS_WIN32:
        raise RuntimeError("pywin32가 설치되어 있지 않아 한글에 연결할 수 없습니다.")
    rot = pythoncom.GetRunningObjectTable()
    ctx = pythoncom.CreateBindCtx(0)
    visible = []
    for moniker in rot.EnumRunning():
        try:
            name = moniker.GetDisplayName(ctx, None)
        except Exception:
            continue
        if "HwpObject" not in name:
            continue
        try:
            obj = rot.GetObject(moniker)
            hwp = win32.Dispatch(obj.QueryInterface(pythoncom.IID_IDispatch))
        except Exception:
            continue  # 죽은 개체(튕긴 한글이 남긴 흔적)는 건너뜀
        if _is_visible(hwp):
            visible.append(hwp)
    if not visible:
        return None
    hwp = visible[-1]
    try:
        key = hwp.XHwpWindows.Active_XHwpWindow.hWnd  # 한글 프로그램마다 다른 값
    except Exception:
        key = id(hwp)
    if key not in _HWP_READY:
        try:
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass
        _HWP_READY.add(key)
    return hwp


def insert_file(path):
    last = None
    for _attempt in range(2):  # 연결이 끊긴 개체였다면 한 번 더 새로 찾아서 시도
        hwp = get_hwp()
        if hwp is None:
            raise RuntimeError("열려 있는 한글을 찾지 못했습니다. 한글을 열고 커서를 둔 뒤 다시 눌러 주세요.")
        try:
            pset = hwp.HParameterSet.HInsertFile
            hwp.HAction.GetDefault("InsertFile", pset.HSet)
            pset.filename = path
            pset.KeepSection = 0
            pset.KeepCharshape = 1
            pset.KeepParashape = 1
            pset.KeepStyle = 1
            ok = hwp.HAction.Execute("InsertFile", pset.HSet)
        except Exception as e:  # COM 호출 자체가 실패(한글이 죽은 뒤 등)
            last = e
            continue
        if not ok:
            raise RuntimeError("삽입에 실패했습니다. (한글이 거부함)")
        return
    raise RuntimeError(f"한글과 연결이 끊겼습니다. 한글에서 문서를 한 번 클릭한 뒤 다시 눌러 주세요. ({type(last).__name__})")


# ---------- 목록 ----------
def _stamp(*dirs):
    """폴더 안 파일이 바뀌었는지 가볍게 알아보기 위한 값"""
    out = []
    for d in dirs:
        for root, _dn, files in os.walk(d):
            for f in files:
                p = os.path.join(root, f)
                try:
                    out.append((p, os.path.getmtime(p)))
                except OSError:
                    pass
    return tuple(sorted(out))


_KIND_CACHE = {}


def _is_parametric(path):
    mt = os.path.getmtime(path)
    hit = _KIND_CACHE.get(path)
    if hit and hit[0] == mt:
        return hit[1]
    why = parametrize_problem(path)
    _KIND_CACHE[path] = (mt, why)
    return why


NUMBERED_GROUP = "관리계획조서"  # templates 폴더에서 이름이 숫자로 시작하는 표(1~, 2~ …)는 모두 이 그룹으로


def _nkey(name):
    """사람이 읽는 순서(1, 2, 10)로 정렬하기 위한 키: 숫자 덩어리는 숫자로 비교"""
    import re

    return [(0, int(x), "") if x.isdigit() else (1, 0, x) for x in re.split(r"(\d+)", name.casefold().strip()) if x != ""]


def _auto_group(name):
    """폴더에 넣지 않은 파일의 이름 앞부분(첫 '-', '(' , 공백 앞)을 그룹 이름으로 쓴다"""
    import re

    return re.split(r"[-(\s]", name.strip(), maxsplit=1)[0]


def scan_items(overrides=None):
    """[{'name','path','kind','group','key'}]
    kind: 'make'(줄·칸을 정해 만듦) / 'fixed'(그대로 넣음)
    group: 사용자가 직접 지정한 그룹(overrides) > 하위 폴더 이름 > 견본 폴더의 숫자로 시작하는 이름(관리계획조서) > 이름 앞부분이 같은 항목(2개 이상) 자동 묶음 > None"""
    overrides = overrides or {}
    os.makedirs(TEMPLATE_DIR, exist_ok=True)
    os.makedirs(FIXED_DIR, exist_ok=True)
    items = []
    for tag, base, exts, is_template in (("T", TEMPLATE_DIR, (".hwpx",), True), ("F", FIXED_DIR, (".hwp", ".hwpx"), False)):
        for root, _dn, files in os.walk(base):
            for f in files:
                if not f.lower().endswith(exts):
                    continue
                full = os.path.join(root, f)
                rel = os.path.relpath(full, base)
                parts = rel.split(os.sep)
                group = parts[0] if len(parts) > 1 else None
                name = os.path.splitext(parts[-1])[0]
                why = _is_parametric(full) if is_template else None
                kind = "make" if (is_template and why is None) else "fixed"
                items.append({"name": name, "path": full, "kind": kind, "why": why if is_template else None,
                              "group": group, "key": tag + ":" + "/".join(parts), "manual": False})
    prefix_count = {}
    import re

    def numbered(it):  # 견본(templates) 폴더 바로 아래, 이름이 숫자로 시작하는 파일
        return it["key"].startswith("T:") and it["group"] is None and re.match(r"\s*\d", it["name"]) is not None

    for it in items:
        if it["group"] is None and it["key"] not in overrides and not numbered(it):
            g = _auto_group(it["name"])
            prefix_count[g] = prefix_count.get(g, 0) + 1
    for it in items:
        if it["key"] in overrides:  # 직접 지정(빈 문자열이면 '그룹 없음')
            it["group"] = overrides[it["key"]] or None
            it["manual"] = True
        elif it["group"] is None:
            if numbered(it):
                it["group"] = NUMBERED_GROUP  # 관리계획 조서: 1~ 로 시작하는 것은 몇 개든 자동으로 이 그룹에
                continue
            g = _auto_group(it["name"])
            it["group"] = g if prefix_count.get(g, 0) >= 2 else None
    items.sort(key=lambda it: _nkey(it["name"]))
    return items


# ---------- 설정 저장 ----------
def load_settings():
    try:
        with open(SETTINGS_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_settings(d):
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


def _dpi_aware():
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


# ---------- 화면 ----------
class App(tk.Tk):
    def __init__(self):
        _dpi_aware()
        super().__init__()
        self.title("표 삽입기")
        self.attributes("-topmost", True)
        self.overrideredirect(True)  # 윈도우 기본 제목줄을 없애고 얇은 줄을 직접 그린다
        self.resizable(True, True)
        self.S = max(self.winfo_fpixels("1i") / 96.0, 1.0)  # 화면 배율

        _register_fonts(BASE_DIR)
        fams = set(tkfont.families())
        self.family = next((f for f in ("Pretendard", "맑은 고딕", "Malgun Gothic", "Noto Sans CJK KR", "NanumGothic") if f in fams), "TkDefaultFont")
        _round_window(self)

        s = load_settings()
        self.theme_name = s.get("theme") if s.get("theme") in THEMES else "light"
        sz = s.get("size")  # 직접 정한 창 크기 [너비, 높이] (없으면 목록에 맞춰 자동)
        self.manual = (int(sz[0]), int(sz[1])) if isinstance(sz, list) and len(sz) == 2 else None
        self._rs = None
        self._mv = None
        self.collapsed = False  # 제목줄만 남기고 접은 상태
        self._h_open = None
        self.rows = tk.StringVar(value=str(s.get("rows", 4)))
        self.cols = tk.StringVar(value=str(s.get("cols", 3)))
        self.items = []
        self.size_labels = []
        self.expanded = set(s.get("expanded", []))  # 펼쳐 둔 그룹(기본은 모두 접힘)
        self.group_over = dict(s.get("groups", {}))  # 직접 지정한 그룹 {항목키: 그룹이름('' = 그룹 없음)}
        order = s.get("order", {})
        self.order_top = list(order.get("top", []))  # 맨 위 줄의 순서(항목 'i:키', 그룹 'g:이름')
        self.order_group = {k: list(v) for k, v in order.get("groups", {}).items()}  # 그룹 안 순서
        self.drag = None  # 끌기 상태
        self.ghost = None
        self.slots = []
        self.entries = []
        self.prog = {}  # 그룹별 펼침 정도 0~1(움직임용)
        self.hv = {}  # 항목별 마우스 올림 정도 0~1(움직임용)
        self.hover_key = None
        self.scroll = 0.0
        self.scroll_target = 0.0
        self.hits = []
        self._tick_job = None
        self._last_t = 0.0
        self._warm_gen = 0
        self._status_job = None
        self._hover_job = None
        self._hide_job = None
        self._hover_item = None
        self._desc_cache = {}
        self._img_cache = {}
        self._stamp = None
        self._fly = None
        self._fly_img = None
        self._status = ("클릭 삽입 · 끌어 이동 · 우클릭 그룹", "info")
        self.container = None
        self.update_repo = str(s.get("update_repo", DEFAULT_UPDATE_REPO)).strip()  # 'GitHub계정/저장소'
        self.update_branch = str(s.get("update_branch", "main")).strip() or "main"
        self.update_auto = bool(s.get("update_auto", True))
        acc = s.get("access")
        self.access = dict(acc) if isinstance(acc, dict) else {}  # {id, who{o,n,d,s}, ok(승인 시각), admin}
        self.gate = hwp_access is not None and not self.access.get("ok")  # 승인 전이면 요청 화면만 보인다
        self._gate_msg = ""
        self._gate_busy = False
        self._gate_poll = None
        self._gate_dev = (self.access.get("who") or {}).get("d") or "노트북"
        self.dense = bool(s.get("dense", True))  # 촘촘한 줄 높이(기본)
        self.one_open = bool(s.get("one_open", True))  # 그룹은 한 번에 하나만 펼침(기본)
        self.ROW_H = self.GROUP_H = 22 if self.dense else 28
        ds = s.get("docs_seen")
        self.docs_seen = set(ds) if isinstance(ds, list) else None  # 이미 받아 본 양식(내가 지운 것을 다시 받지 않으려고)
        self.upd_docs = None  # 새 양식이 있으면 {'keys':[...], 'manifest':{...}}
        self.upd = None  # 새 버전이 있으면 {'version','notes','manifest'}
        self._upd_box = {}
        self._upd_busy = False

        self.build_ui()
        pos = s.get("pos")
        posstr = pos if isinstance(pos, str) and pos.startswith("+") else ""
        if self.manual and not self.gate:
            self.geometry("%dx%d%s" % (self.manual[0], self.manual[1], posstr))
        elif posstr:
            self.geometry(posstr)
        self.minsize(self.px(176), self.px(96))
        self.make_edges()
        self.recolor_edges()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        if self.update_auto and self.update_repo:
            self.after(1500, lambda: self.start_update_check(silent=True))
        if self.gate:
            if (self.access.get("who") or {}).get("s") == "p":
                self.gate_poll_start()
        elif hwp_access is not None and not self.access.get("admin"):
            self.after(2500, self.access_recheck)
        self.bind("<F5>", lambda e: self.refresh(notify=True))
        self.bind("<FocusIn>", self.on_focus)
        for v in (self.rows, self.cols):
            v.trace_add("write", lambda *a: self.on_size_change())

    # ---- 도우미 ----
    def px(self, n):
        return int(round(n * getattr(self, "S", 1.0)))

    def font(self, size=10, bold=False):
        return (self.family, size, "bold" if bold else "normal")

    @property
    def T(self):
        return THEMES[self.theme_name]

    def fade(self, widgets, start, end, key, steps=5, dt=14):
        """색을 부드럽게 바꾼다(마우스를 올리고 뗄 때)"""
        store = getattr(self, "_fades", None)
        if store is None:
            store = self._fades = {}
        old = store.get(key)
        if old:
            try:
                self.after_cancel(old)
            except Exception:
                pass

        def tick(i=1):
            t = ease(i / steps)
            col = lerp_color(start, end, t)
            for w in widgets:
                try:
                    w.config(bg=col)
                except Exception:
                    return
            if i < steps:
                store[key] = self.after(dt, tick, i + 1)
            else:
                store.pop(key, None)

        tick()

    # ---- 전체 화면 ----
    def build_ui(self):
        T = self.T
        self.hide_flyout()
        if self.container is not None:
            self.container.destroy()
        self.configure(bg=T["bg"], highlightthickness=1, highlightbackground=T["border"], highlightcolor=T["border"])
        self.container = tk.Frame(self, bg=T["bg"])
        self.container.pack(fill="both", expand=True)
        self.build_top()
        if self.collapsed:
            return
        if self.gate:
            self.build_gate()
            self.recolor_edges()
            return
        self.build_list_area()
        self.build_status()
        self.refresh()
        self.recolor_edges()

    def build_top(self):
        T = self.T
        title = tk.Frame(self.container, bg=T["group"], height=self.px(20))
        title.pack(fill="x")
        title.pack_propagate(False)
        name = tk.Label(title, text="표 삽입기", bg=T["group"], fg=T["sub"], font=self.font(8, True))
        name.pack(side="left", padx=(self.px(8), 0))
        for w in (title, name):  # 제목줄을 끌면 창이 움직인다
            w.bind("<ButtonPress-1>", self.start_move)
            w.bind("<B1-Motion>", self.do_move)
            w.bind("<ButtonRelease-1>", lambda e: self.save_now())

        def tbtn(text, cmd, hover_fg):
            b = tk.Label(title, text=text, bg=T["group"], fg=T["sub"], font=self.font(9), width=3, cursor="hand2")
            hv = _mixc(T["group"], hover_fg, 0.16)  # 올리면 옅은 색 배경이 깔린다(윈도우 11 창 단추처럼)
            b.bind("<Enter>", lambda e: b.config(fg=hover_fg, bg=hv))
            b.bind("<Leave>", lambda e: b.config(fg=T["sub"], bg=T["group"]))
            b.bind("<Button-1>", lambda e: cmd(e))
            b.pack(side="right", fill="y")
            return b

        tbtn("✕", lambda e: self.on_close(), T["err"])
        tbtn("▁" if not self.collapsed else "▢", lambda e: self.toggle_collapse(), T["accent"])
        tbtn("≡", self.open_menu, T["accent"])
        tbtn("◐", lambda e: self.next_theme(), T["accent"])
        if self.upd or self.upd_docs:
            txt = ("새 버전 %s ▸" % self.upd["version"]) if self.upd else ("새 양식 %d개 ▸" % len(self.upd_docs["keys"]))
            lb = tk.Label(title, text=txt, bg=T["group"], fg=T["accent"], font=self.font(8, True), cursor="hand2")
            lb.pack(side="right", padx=(0, self.px(4)))
            lb.bind("<Button-1>", lambda e: self.do_update() if self.upd else self.do_docs())

        self.menu = tk.Menu(self, tearoff=0, font=self.font(9))
        self.menu.add_command(label="새로고침  (F5)", command=lambda: self.refresh(notify=True))
        self.menu.add_separator()
        self.menu.add_command(label="디자인 견본 폴더 열기", command=lambda: self.open_dir(TEMPLATE_DIR))
        self.menu.add_command(label="고정 표 폴더 열기", command=lambda: self.open_dir(FIXED_DIR))
        self.menu.add_separator()
        tm = tk.Menu(self.menu, tearoff=0, font=self.font(9))
        for key, label in THEME_NAMES:
            tm.add_command(label=("● " if key == self.theme_name else "    ") + label, command=lambda k=key: self.set_theme(k))
        self.menu.add_cascade(label="테마", menu=tm)
        self.menu.add_command(label=("✓ " if self.one_open else "    ") + "그룹은 하나씩만 펼치기", command=self.toggle_one_open)
        self.menu.add_command(label=("✓ " if self.dense else "    ") + "촘촘하게 보기", command=self.toggle_dense)
        self.menu.add_command(label="창 크기 자동으로", command=self.reset_size)
        self.menu.add_separator()
        if self.upd:
            self.menu.add_command(label="v%s 로 업데이트" % self.upd["version"], command=self.do_update)
        elif self.upd_docs:
            self.menu.add_command(label="새 양식 %d개 받기" % len(self.upd_docs["keys"]), command=self.do_docs)
        self.menu.add_command(label="업데이트 확인", command=lambda: self.start_update_check(silent=False))
        self.menu.add_command(label="업데이트 저장소 설정…", command=self.set_repo)
        self.menu.add_separator()
        self.menu.add_command(label=f"표 삽입기 v{APP_VERSION}", state="disabled")

        if self.gate:
            return
        ctrl = tk.Frame(self.container, bg=T["bg"])
        ctrl.pack(fill="x", padx=self.px(10), pady=(self.px(5), self.px(5)))
        self.stepper(ctrl, "줄", self.rows, 2, 100).pack(side="left")
        self.stepper(ctrl, "칸", self.cols, 1, 30).pack(side="right")

    def open_menu(self, e):
        try:
            self.menu.tk_popup(e.x_root, e.y_root)
        finally:
            self.menu.grab_release()

    def stepper(self, parent, label, var, lo, hi):
        T = self.T
        f = tk.Frame(parent, bg=T["bg"])
        tk.Label(f, text=label, bg=T["bg"], fg=T["sub"], font=self.font(8, True)).pack(side="left", padx=(0, self.px(4)))
        box = tk.Frame(f, bg=T["card"], highlightbackground=T["border"], highlightthickness=1)
        box.pack(side="left")

        def clamp_val():
            try:
                v = int(var.get())
            except ValueError:
                v = lo
            return max(lo, min(hi, v))

        def step(d):
            var.set(str(max(lo, min(hi, clamp_val() + d))))

        def mk(t, d):
            b = tk.Label(box, text=t, bg=T["card"], fg=T["sub"], font=self.font(10), width=2, cursor="hand2")
            b.bind("<Enter>", lambda e: b.config(bg=T["accent_soft"], fg=T["accent"]))
            b.bind("<Leave>", lambda e: b.config(bg=T["card"], fg=T["sub"]))
            b.bind("<Button-1>", lambda e: step(d))
            return b

        mk("−", -1).pack(side="left")
        ent = tk.Entry(box, textvariable=var, width=3, justify="center", relief="flat", bg=T["card"], fg=T["text"],
                       insertbackground=T["text"], font=self.font(9, True), highlightthickness=0)
        ent.pack(side="left", ipady=self.px(1))
        mk("+", 1).pack(side="left")
        ent.bind("<FocusOut>", lambda e: var.set(str(clamp_val())))
        ent.bind("<Return>", lambda e: var.set(str(clamp_val())))
        for w in (box, ent):
            w.bind("<MouseWheel>", lambda e: step(1 if e.delta > 0 else -1))
        return f

    def counts(self):
        try:
            r = max(2, min(100, int(self.rows.get())))
        except ValueError:
            r = 4
        try:
            c = max(1, min(30, int(self.cols.get())))
        except ValueError:
            c = 3
        return r, c

    def on_size_change(self):
        it = self._hover_item
        if it is not None and it["kind"] == "make" and self._fly is not None and self._fly_shown:
            self.after_idle(lambda: self.show_flyout(it))
        self.request_draw()

    def start_warmup(self):
        """창이 한가할 때 미리보기 그림을 하나씩 미리 만들어 둔다(처음 올릴 때 끊기지 않도록)"""
        self._warm_gen += 1
        gen = self._warm_gen
        todo = list(self.items)

        def step():
            if gen != self._warm_gen or not todo:
                return
            it = todo.pop(0)
            try:
                if it["kind"] == "fixed":
                    if self.get_page_image(it) is None:
                        self.get_desc(it)
                else:
                    self.get_desc(it)
            except Exception:
                pass
            self.after(30, step)

        self.after(400, step)

    # ---- 목록(그림판 하나에 직접 그려서 빠르고 부드럽게) ----
    ROW_H, GROUP_H, LIST_W = 28, 28, 214

    def build_list_area(self):
        T = self.T
        outer = tk.Frame(self.container, bg=T["bg"])
        outer.pack(fill="both", expand=True, padx=self.px(8), pady=(0, self.px(2)))
        self.fonts = {
            "row": tkfont.Font(family=self.family, size=9),
            "bold": tkfont.Font(family=self.family, size=9, weight="bold"),
            "size": tkfont.Font(family=self.family, size=8),
            "badge": tkfont.Font(family=self.family, size=7, weight="bold"),
            "arrow": tkfont.Font(family=self.family, size=7),
        }
        self.cv_h = self.px(60)
        self.canvas = tk.Canvas(outer, bg=T["bg"], highlightthickness=0, width=self.px(self.LIST_W), height=self.cv_h)
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", self.on_canvas_size)
        self.canvas.bind("<Motion>", self.on_motion)
        self.canvas.bind("<Leave>", self.on_leave)
        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<B1-Motion>", self.on_drag_motion)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.canvas.bind("<Button-3>", self.on_right_click)
        self.canvas.bind("<MouseWheel>", self.on_wheel)

    def on_canvas_size(self, e):
        self.cv_h = max(e.height, 1)
        try:
            self.status_lbl.config(wraplength=max(e.width - self.px(18), self.px(80)))
        except Exception:
            pass
        self.request_draw()

    def build_entries(self):
        """항목과 그룹을 이름순 한 줄로 늘어놓는다"""
        groups = {}
        for it in self.items:
            if it["group"]:
                groups.setdefault(it["group"], []).append(it)
        ents = [{"t": "item", "name": it["name"], "it": it} for it in self.items if not it["group"]]
        ents += [{"t": "group", "name": g, "items": lst} for g, lst in groups.items()]
        pos = {x: i for i, x in enumerate(self.order_top)}

        def ent_key(e):
            eid = ("i:" + e["it"]["key"]) if e["t"] == "item" else ("g:" + e["name"])
            return (0, pos[eid], "") if eid in pos else (1, 0, _nkey(e["name"]))

        ents.sort(key=ent_key)
        for e in ents:
            if e["t"] == "group":
                gp = {k: i for i, k in enumerate(self.order_group.get(e["name"], []))}
                e["items"].sort(key=lambda it: (0, gp[it["key"]], "") if it["key"] in gp else (1, 0, _nkey(it["name"])))
        self.entries = ents
        names = {e["name"] for e in ents if e["t"] == "group"}
        for g in names:
            self.prog.setdefault(g, 1.0 if g in self.expanded else 0.0)
        for g in list(self.prog):
            if g not in names:
                del self.prog[g]
        self.expanded &= names | self.expanded  # 없는 그룹 이름은 그대로 둬도 무해

    def total_height(self, use_target):
        h = 0
        rh, gh = self.px(self.ROW_H), self.px(self.GROUP_H)
        for e in self.entries:
            if e["t"] == "item":
                h += rh
            else:
                p = (1.0 if e["name"] in self.expanded else 0.0) if use_target else self.prog.get(e["name"], 0.0)
                h += gh + int(round(p * len(e["items"]) * rh))
        return h

    def max_list_h(self):
        return min(self.px(260), max(self.winfo_screenheight() - self.px(260), self.px(200)))

    def open_group(self, g):
        """그룹을 펼친다. '한 번에 하나만' 이면 다른 그룹은 접는다"""
        if self.one_open:
            for o in list(self.expanded):
                if o != g:
                    self.expanded.discard(o)
        self.expanded.add(g)

    def fit_height(self, use_target):
        if self.manual:  # 직접 정한 크기면 자동으로 바꾸지 않는다
            return
        h = min(self.total_height(use_target) + 2, self.max_list_h())
        h = max(h, self.px(40))
        if h != self.cv_h:
            self.cv_h = h
            self.canvas.configure(height=h)

    def request_draw(self):
        if self.collapsed or self.gate:
            return
        if self._tick_job is None:
            self._last_t = time.perf_counter()
            self._tick_job = self.after(1, self.tick)

    def tick(self):
        self._tick_job = None
        if self.collapsed or self.gate:
            return
        now = time.perf_counter()
        dt = min(now - self._last_t, 0.05)
        self._last_t = now
        busy = False
        for g in self.prog:  # 그룹 펼침/접힘: 0.16초
            tgt = 1.0 if g in self.expanded else 0.0
            cur = self.prog[g]
            if cur != tgt:
                step = dt / 0.16
                cur = min(cur + step, tgt) if tgt > cur else max(cur - step, tgt)
                self.prog[g] = cur
                busy = busy or cur != tgt
        for k in list(self.hv):  # 마우스 올림 색: 0.09초
            tgt = 1.0 if k == self.hover_key else 0.0
            cur = self.hv[k]
            if cur != tgt:
                step = dt / 0.09
                cur = min(cur + step, tgt) if tgt > cur else max(cur - step, tgt)
                if cur == 0.0 and tgt == 0.0:
                    del self.hv[k]
                else:
                    self.hv[k] = cur
                    busy = busy or cur != tgt
        max_scroll = max(0, self.total_height(False) + 2 - self.cv_h)
        self.scroll_target = max(0, min(self.scroll_target, max_scroll))
        if abs(self.scroll - self.scroll_target) > 0.5:
            self.scroll += (self.scroll_target - self.scroll) * min(1.0, dt * 16)
            busy = True
        else:
            self.scroll = self.scroll_target
        self.draw_list()
        if busy:
            self._tick_job = self.after(8, self.tick)
        else:
            self.fit_height(False)  # 접힘이 끝난 뒤에 창 높이를 줄인다
            self.draw_list()

    def draw_list(self):
        T = self.T
        cv = self.canvas
        cv.delete("all")
        W = max(cv.winfo_width(), self.px(120))
        rh, gh = self.px(self.ROW_H), self.px(self.GROUP_H)
        self.hits = []
        if not self.entries:
            cv.create_text(self.px(14), self.px(14), anchor="nw", fill=T["sub"], font=self.font(10),
                           text="표가 없습니다.\n메뉴(≡)에서 폴더를 열어\n.hwpx 파일을 넣어 주세요.")
            return
        y = -int(self.scroll)
        top = y
        r, c = self.counts()
        first = True
        self.slots = []
        for ti, e in enumerate(self.entries):
            self.slots.append({"y": y, "kind": "top", "idx": ti})
            first = False
            if e["t"] == "item":
                self.draw_row(e["it"], y, rh, W, False, r, c, rh)
                self.hits.append((y, y + rh, "item", e["it"]))
                y += rh
            else:
                g = e["name"]
                p = self.prog.get(g, 0.0)
                self.draw_group(e, y, gh, W, p)
                self.hits.append((y, y + gh, "group", e))
                y += gh
                reveal = int(round(p * len(e["items"]) * rh))
                bottom = y + reveal
                if p > 0.95:
                    for i in range(len(e["items"]) + 1):
                        self.slots.append({"y": y + i * rh, "kind": "in", "g": g, "idx": i})
                if bottom > y:
                    cv.create_line(self.px(14), y, self.px(14), bottom, fill=T["accent"], width=1)
                for i, it in enumerate(e["items"]):
                    cy = y + i * rh
                    if cy >= bottom:
                        break
                    full = cy + rh <= bottom + 1
                    self.draw_row(it, cy, rh, W, True, r, c, min(rh, bottom - cy), draw_text=full)
                    self.hits.append((cy, min(cy + rh, bottom), "item", it))
                if bottom > y:
                    cv.create_line(self.px(14), y, self.px(14), bottom, fill=T["accent"], width=1)
                y = bottom
        self.slots.append({"y": y, "kind": "top", "idx": len(self.entries)})
        card = _rrect(cv, 0, top, W - 1, max(y, top + 2), self.px(10), fill=T["card"], outline=T["border"])   # 목록 전체를 둥근 카드로
        cv.tag_lower(card)
        total = self.total_height(False) + 2
        if total > self.cv_h + 1:  # 목록이 창보다 길면 오른쪽에 가는 막대로 위치를 보여 준다
            th = max(self.px(16), int(self.cv_h * self.cv_h / total))
            ty = int((self.cv_h - th) * (self.scroll / max(1, total - self.cv_h)))
            _rrect(cv, W - self.px(6), ty + 2, W - self.px(3), ty + th, self.px(2), fill=T["faint"], outline="")
        self.draw_drop_mark(W)

    def draw_row(self, it, y, rh, W, indent, r, c, vis_h, draw_text=True):
        if y > self.cv_h or y + rh < 0:
            return
        T = self.T
        cv = self.canvas
        v = self.hv.get(("i", it["path"]), 0.0)
        dragged = self.drag is not None and self.drag.get("on") and self.drag["id"] == "i:" + it["key"]
        if dragged or v > 0.02:      # 마우스를 올린 줄만 둥근 칸으로 부드럽게 강조
            _rrect(cv, self.px(4), y + 1, W - self.px(4), y + vis_h - 1, self.px(7), fill=T["field"] if dragged else lerp_color(T["card"], T["hover"], v), outline="")
        if v > 0:
            _rrect(cv, self.px(7), y + self.px(8), self.px(7) + int(self.px(3) * v) + 1, y + vis_h - self.px(8), self.px(1.5), fill=T["accent"], outline="")
        if not draw_text:
            return
        mid = y + rh / 2
        x = self.px(24 if indent else 12)
        cv.create_text(x, mid, text=it["name"], anchor="w", fill=T["faint"] if dragged else T["text"], font=self.fonts["row"])
        right = W - self.px(10)
        if it["kind"] == "make":
            self.draw_tag(right, mid, "조절", T["accent"])
            tw = self.fonts["badge"].measure("조절") + self.px(12)
            cv.create_text(right - tw - self.px(6), mid, text=f"{r}×{c}", anchor="e", fill=T["faint"], font=self.fonts["size"])
        else:
            self.draw_tag(right, mid, "고정", T["faint"])

    def draw_tag(self, right, mid, text, color):
        """작은 글자표(테두리만)"""
        w = self.fonts["badge"].measure(text) + self.px(12)
        h = self.px(14)
        _rrect(self.canvas, right - w, mid - h / 2, right, mid + h / 2, h / 2.0, outline=color, width=1, fill="")
        self.canvas.create_text(right - w / 2, mid, text=text, fill=color, font=self.fonts["badge"])

    def draw_group(self, e, y, gh, W, p):
        if y > self.cv_h or y + gh < 0:
            return
        T = self.T
        cv = self.canvas
        v = self.hv.get(("g", e["name"]), 0.0)
        dragged = self.drag is not None and self.drag.get("on") and self.drag["id"] == "g:" + e["name"]
        _rrect(cv, self.px(4), y + 2, W - self.px(4), y + gh - 2, self.px(8), fill=T["field"] if dragged else lerp_color(T["group"], T["hover"], v), outline="")
        mid = y + gh / 2
        cv.create_text(self.px(12), mid, text="▾" if p > 0.5 else "▸", fill=T["accent"], font=self.fonts["arrow"])
        cv.create_text(self.px(24), mid, text=e["name"], anchor="w", fill=T["text"], font=self.fonts["bold"])
        cv.create_text(W - self.px(10), mid, text=str(len(e["items"])), anchor="e", fill=T["sub"], font=self.fonts["size"])

    def hit_at(self, y):
        for y0, y1, kind, data in self.hits:
            if y0 <= y < y1:
                return kind, data
        return None, None

    def on_motion(self, e):
        if self.drag:
            return
        kind, data = self.hit_at(e.y)
        key = None
        if kind == "item":
            key = ("i", data["path"])
        elif kind == "group":
            key = ("g", data["name"])
        if key != self.hover_key:
            self.hover_key = key
            if key is not None:
                self.hv.setdefault(key, 0.0)
            for k in self.hv:
                pass
            self.canvas.configure(cursor="hand2" if key else "")
            if kind == "item":
                self.schedule_flyout(data)
            else:
                self.schedule_hide()
            self.request_draw()

    def on_leave(self, e):
        if self.drag:
            return
        if self.hover_key is not None:
            self.hover_key = None
            self.canvas.configure(cursor="")
            self.schedule_hide()
            self.request_draw()

    def on_wheel(self, e):
        self.scroll_target -= (e.delta / 120.0) * self.px(60)
        self.request_draw()

    def on_click(self, e):
        kind, data = self.hit_at(e.y)
        if kind == "item":
            self.on_pick(data)
        elif kind == "group":
            self.hide_flyout()
            g = data["name"]
            if g in self.expanded:
                self.expanded.discard(g)  # 접기: 움직임이 끝난 뒤 창 높이를 줄임
            else:
                self.open_group(g)
                self.fit_height(True)  # 펼치기: 창 높이를 먼저 늘려 두고 내용을 부드럽게 펼침
            self.request_draw()

    # ---- 끌어서 순서 바꾸기 ----
    def on_press(self, e):
        kind, data = self.hit_at(e.y)
        if kind is None:
            self.drag = None
            return
        did = ("i:" + data["key"]) if kind == "item" else ("g:" + data["name"])
        self.drag = {"on": False, "kind": kind, "data": data, "id": did, "x0": e.x, "y0": e.y, "y": e.y, "x": e.x, "target": None}

    def on_drag_motion(self, e):
        d = self.drag
        if not d:
            return
        d["x"], d["y"] = e.x, e.y
        if not d["on"]:
            if abs(e.y - d["y0"]) < self.px(6) and abs(e.x - d["x0"]) < self.px(6):
                return
            d["on"] = True
            self.hide_flyout()
            self.hover_key = None
            self.canvas.configure(cursor="fleur")
            self.make_ghost(d)
            self.drag_tick()
        d["target"] = self.find_target()
        self.move_ghost(e.x_root, e.y_root)
        self.request_draw()

    def make_ghost(self, d):
        T = self.T
        g = tk.Toplevel(self)
        g.overrideredirect(True)
        g.attributes("-topmost", True)
        try:
            g.attributes("-alpha", 0.6)  # 끄는 동안 반투명
        except Exception:
            pass
        name = d["data"]["name"]
        box = tk.Frame(g, bg=T["accent"], padx=1, pady=1)
        box.pack()
        tk.Label(box, text=name, bg=T["accent_soft"], fg=T["text"], font=self.font(9, True), padx=self.px(10), pady=self.px(5)).pack()
        self.ghost = g

    def move_ghost(self, xr, yr):
        if self.ghost is not None:
            self.ghost.geometry(f"+{xr + self.px(14)}+{yr + self.px(8)}")

    def drag_tick(self):
        """끄는 동안 목록 위·아래 끝에 가면 저절로 스크롤"""
        d = self.drag
        if not d or not d["on"]:
            return
        edge = self.px(34)
        if d["y"] < edge:
            self.scroll_target -= self.px(14)
        elif d["y"] > self.cv_h - edge:
            self.scroll_target += self.px(14)
        else:
            self.after(30, self.drag_tick)
            return
        d["target"] = self.find_target()
        self.request_draw()
        self.after(30, self.drag_tick)

    def find_target(self):
        d = self.drag
        y, x = d["y"], d["x"]
        # 그룹 머리 한가운데 → 그 그룹 안으로(항목만)
        if d["kind"] == "item":
            for y0, y1, kind, data in self.hits:
                if kind == "group" and y0 + (y1 - y0) * 0.3 <= y < y1 - (y1 - y0) * 0.3:
                    if d["data"]["group"] != data["name"] or True:
                        return ("into", data["name"])
        best, bd = None, 10 ** 9
        indent = self.px(30)
        for sl in self.slots:
            if d["kind"] == "group" and sl["kind"] != "top":
                continue
            dist = abs(sl["y"] - y)
            # 같은 높이에 '그룹 안'과 '맨 위 줄' 자리가 겹치면 가로 위치로 고른다
            if sl["kind"] == "in":
                dist += 0 if x >= indent else 2 * self.px(6)
            else:
                dist += 0 if (x < indent or d["kind"] == "group") else self.px(3)
            if dist < bd:
                best, bd = sl, dist
        return ("slot", best) if best else None

    def draw_drop_mark(self, W):
        d = self.drag
        if not d or not d.get("on") or not d.get("target"):
            return
        T = self.T
        cv = self.canvas
        kind, val = d["target"]
        if kind == "into":
            for y0, y1, k, data in self.hits:
                if k == "group" and data["name"] == val:
                    cv.create_rectangle(1, y0 + 1, W - 2, y1 - 1, outline=T["accent"], width=2)
            return
        sl = val
        y = sl["y"]
        x0 = self.px(6) if sl["kind"] == "top" else self.px(18)
        cv.create_line(x0, y, W - self.px(6), y, fill=T["accent"], width=2)
        r = self.px(3)
        cv.create_oval(x0 - r, y - r, x0 + r, y + r, fill=T["accent"], outline="")
        cv.create_oval(W - self.px(6) - r, y - r, W - self.px(6) + r, y + r, fill=T["accent"], outline="")

    def on_release(self, e):
        d = self.drag
        self.drag = None
        if self.ghost is not None:
            self.ghost.destroy()
            self.ghost = None
        self.canvas.configure(cursor="")
        if not d:
            return
        if not d["on"]:
            # 끌지 않았으면 그냥 클릭
            if d["kind"] == "item":
                self.on_pick(d["data"])
            else:
                self.toggle_group(d["data"]["name"])
            return
        tgt = d.get("target")
        if tgt:
            self.apply_drop(d, tgt)
        self.request_draw()

    def toggle_group(self, g):
        self.hide_flyout()
        if g in self.expanded:
            self.expanded.discard(g)
        else:
            self.open_group(g)
            self.fit_height(True)
        self.request_draw()

    def apply_drop(self, d, tgt):
        # 지금 보이는 순서를 먼저 확정해 둔다
        top = [("i:" + en["it"]["key"]) if en["t"] == "item" else ("g:" + en["name"]) for en in self.entries]
        groups = {en["name"]: [it["key"] for it in en["items"]] for en in self.entries if en["t"] == "group"}
        did = d["id"]
        kind, val = tgt
        if d["kind"] == "group":
            if kind != "slot" or val["kind"] != "top":
                return
            idx = val["idx"]
            old = top.index(did)
            top.pop(old)
            if old < idx:
                idx -= 1
            top.insert(idx, did)
        else:
            key = d["data"]["key"]
            # 어디서 빼는지
            if did in top:
                old_top = top.index(did)
                top.pop(old_top)
            else:
                old_top = None
            old_g = None
            for g, ks in groups.items():
                if key in ks:
                    old_g, old_i = g, ks.index(key)
                    ks.pop(old_i)
            if kind == "into":
                groups.setdefault(val, []).append(key)
                self.group_over[key] = val
                self.open_group(val)
            elif val["kind"] == "top":
                idx = val["idx"]
                if old_top is not None and old_top < idx:
                    idx -= 1
                if old_g is not None:
                    pass  # 그룹 안 항목이라 맨 위 줄 번호에는 영향 없음
                top.insert(max(0, min(idx, len(top))), did)
                self.group_over[key] = ""
            else:  # 그룹 안의 한 자리
                g, idx = val["g"], val["idx"]
                if old_g == g and old_i < idx:
                    idx -= 1
                lst = groups.setdefault(g, [])
                lst.insert(max(0, min(idx, len(lst))), key)
                self.group_over[key] = g
        self.order_top = top
        self.order_group = groups
        self.save_now()
        self.refresh()

    # ---- 오른쪽 단추: 그룹 직접 정하기 ----
    def on_right_click(self, e):
        kind, data = self.hit_at(e.y)
        m = tk.Menu(self, tearoff=0, font=self.font(10))
        if kind == "item":
            sub = tk.Menu(m, tearoff=0, font=self.font(10))
            names = sorted({it["group"] for it in self.items if it["group"]}, key=str.casefold)
            for g in names:
                mark = "✓  " if data["group"] == g else "    "
                sub.add_command(label=mark + g, command=lambda g=g, it=data: self.assign_group([it], g))
            if names:
                sub.add_separator()
            sub.add_command(label="새 그룹 만들기…", command=lambda it=data: self.ask_new_group([it]))
            sub.add_command(label="그룹 없이 따로 두기", command=lambda it=data: self.assign_group([it], ""))
            m.add_cascade(label=f"'{data['name']}' 그룹 지정", menu=sub)
        elif kind == "group":
            m.add_command(label=f"'{data['name']}' 그룹 이름 바꾸기…", command=lambda d=data: self.rename_group(d))
            m.add_command(label="이 그룹 풀기 (항목을 따로 두기)", command=lambda d=data: self.assign_group(d["items"], ""))
        else:
            return
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    def assign_group(self, items, group):
        for it in items:
            self.group_over[it["key"]] = group
        if group:
            self.open_group(group)
        self.save_now()
        self.refresh()

    def ask_new_group(self, items):
        name = simpledialog.askstring("새 그룹", "그룹 이름을 입력하세요", parent=self)
        if name and name.strip():
            self.assign_group(items, name.strip())

    def rename_group(self, e):
        name = simpledialog.askstring("그룹 이름 바꾸기", "새 이름", initialvalue=e["name"], parent=self)
        if name and name.strip() and name.strip() != e["name"]:
            if e["name"] in self.expanded:
                self.expanded.discard(e["name"])
            self.assign_group(e["items"], name.strip())

    def save_now(self):
        r, c = self.counts()
        g = self.geometry()
        pos = "+" + g.split("+", 1)[1] if "+" in g else ""
        save_settings({"theme": self.theme_name, "rows": r, "cols": c, "pos": pos, "expanded": sorted(self.expanded), "groups": self.group_over,
                       "order": {"top": self.order_top, "groups": self.order_group},
                       "size": list(self.manual) if self.manual else None, "access": self.access, "docs_seen": sorted(self.docs_seen) if self.docs_seen is not None else None, "dense": self.dense, "one_open": self.one_open, "update_repo": self.update_repo, "update_branch": self.update_branch, "update_auto": self.update_auto})

    # ---- 미리보기 예약 ----
    def schedule_flyout(self, item):
        self._hover_item = item
        if self._hide_job:
            self.after_cancel(self._hide_job)
            self._hide_job = None
        if self._hover_job:
            self.after_cancel(self._hover_job)
        self._hover_job = self.after(60, lambda: self.show_flyout(item))

    def schedule_hide(self):
        if self._hover_job:
            self.after_cancel(self._hover_job)
            self._hover_job = None
        if self._hide_job:
            self.after_cancel(self._hide_job)
        self._hide_job = self.after(140, self.hide_flyout)

    def hide_flyout(self):
        if self._hide_job:
            try:
                self.after_cancel(self._hide_job)
            except Exception:
                pass
        self._hide_job = None
        self._hover_item = None
        if self._fly is not None:
            self._fly.withdraw()  # 없애지 않고 숨겨 두면 다시 띄울 때 훨씬 빠르다
        self._fly_shown = False

    def get_desc(self, item):
        """표 구조를 읽어 둔다(같은 표는 다시 읽지 않는다)"""
        if item["path"].lower().endswith(".hwp"):
            return None
        mt = os.path.getmtime(item["path"])
        if item["kind"] == "make":
            rows, cols = self.counts()
            key = (item["path"], mt, rows, cols)
        else:
            key = (item["path"], mt)
        d = self._desc_cache.get(key)
        if d is None:
            if item["kind"] == "make":
                buf = io.BytesIO()
                build_table_hwpx(item["path"], rows, cols, buf)
                buf.seek(0)
                d = describe_table(buf)
            else:
                d = describe_table(item["path"])
            if len(self._desc_cache) > 60:
                self._desc_cache.clear()
            self._desc_cache[key] = d
        return d

    def get_page_image(self, item):
        """고정 표는 한글이 파일에 저장해 둔 실제 화면 그림(Preview/PrvImage.png)을 쓴다 → 원본과 똑같이 보임.
        흰 여백은 잘라 낸다."""
        path = item["path"]
        if not path.lower().endswith(".hwpx"):
            return None
        mt = os.path.getmtime(path)
        hit = self._img_cache.get(path)
        if hit and hit[0] == mt:
            return hit[1]
        img = None
        try:
            with zipfile.ZipFile(path) as z:
                data = z.read("Preview/PrvImage.png")
            full = tk.PhotoImage(data=base64.b64encode(data))
            W, H = full.width(), full.height()
            step = 8
            x0, y0, x1, y1 = W, H, 0, 0
            for y in range(0, H, step):
                for x in range(0, W, step):
                    r, g, b = full.get(x, y)
                    if r + g + b < 735:
                        if x < x0: x0 = x
                        if x > x1: x1 = x
                        if y < y0: y0 = y
                        if y > y1: y1 = y
            if x1 > x0 and y1 > y0:
                m = 14
                x0, y0 = max(x0 - m, 0), max(y0 - m, 0)
                x1, y1 = min(x1 + m, W), min(y1 + m, H)
                crop = tk.PhotoImage()
                crop.tk.call(crop, "copy", full, "-from", x0, y0, x1, y1)
                img = crop
        except Exception:
            img = None
        self._img_cache[path] = (mt, img)
        return img

    def ensure_flyout(self):
        T = self.T
        if self._fly is not None:
            return
        fly = tk.Toplevel(self)
        fly.withdraw()
        fly.overrideredirect(True)
        fly.attributes("-topmost", True)
        fly.configure(bg=T["border"])
        _round_window(fly)
        card = tk.Frame(fly, bg=T["card"])
        card.pack(padx=1, pady=1)
        head = tk.Frame(card, bg=T["card"])
        head.pack(fill="x", padx=self.px(12), pady=(self.px(9), self.px(6)))
        self.fl_title = tk.Label(head, text="", bg=T["card"], fg=T["text"], font=self.font(10, True))
        self.fl_title.pack(side="left")
        self.fl_info = tk.Label(head, text="", bg=T["card"], fg=T["sub"], font=self.font(8))
        self.fl_info.pack(side="right")
        self.fl_cv = tk.Canvas(card, width=100, height=60, bg="#FFFFFF", highlightthickness=1, highlightbackground=T["border"])
        self.fl_cv.pack(padx=self.px(14), pady=(0, self.px(14)))
        self.fl_why = tk.Label(card, text="", bg=T["card"], fg=T["err"], font=self.font(9), justify="left")
        fly.bind("<Enter>", lambda e: self._hide_job and (self.after_cancel(self._hide_job), setattr(self, "_hide_job", None)))
        fly.bind("<Leave>", lambda e: self.schedule_hide())
        self._fly = fly
        self._fly_shown = False

    def show_flyout(self, item):
        self._hover_job = None
        if self._hover_item is not item:
            return
        T = self.T
        self.ensure_flyout()
        err = None
        desc = None
        page = None
        if item["kind"] == "fixed":
            page = self.get_page_image(item)
        if page is None:
            try:
                desc = self.get_desc(item)
                if desc is None:
                    err = "이 형식(.hwp)은 미리보기를 지원하지 않습니다.\n.hwpx로 저장하면 볼 수 있어요."
            except TemplateError as e:
                err = str(e)
            except Exception:
                err = "미리보기를 만들 수 없습니다"

        pad = self.px(14)
        if page is not None:
            f = 1
            max_h = max(self.winfo_screenheight() - self.px(170), self.px(300))
            while page.height() // f > max_h:
                f += 1
            if f > 1:
                key = ("sub", item["path"], f)
                sm = self._img_cache.get(key)
                if sm is None:
                    sm = self._img_cache[key] = page.subsample(f)
                page = sm
            W = max(page.width() + 2 * pad, self.px(320))
            th = page.height()
            area_h = th + 2 * self.px(6)
        else:
            W = self.px(420)
            if desc:
                tw = W - 2 * pad
                th = int(tw * desc["h"] / desc["w"])
                th = max(self.px(60), min(th, self.px(520)))
                if th == self.px(520):
                    tw = int(th * desc["w"] / desc["h"])
            else:
                tw, th = W - 2 * pad, self.px(70)
            area_h = th + 2 * self.px(10)

        self.fl_title.config(text=item["name"])
        if item["kind"] == "make":
            info = "크기 조절" if not desc else f"{desc['rows']}줄 × {desc['cols']}칸 · 크기 조절"
        else:
            info = "그대로 삽입" if not desc else f"{desc['rows']}줄 × {desc['cols']}칸 · 그대로 삽입"
        self.fl_info.config(text=info)
        cv = self.fl_cv
        cv.delete("all")
        cv.configure(width=W - 2 * pad, height=area_h)
        if page is not None:
            self._fly_img = page
            cv.create_image((W - 2 * pad) / 2, area_h / 2, image=page)
        elif desc:
            self.draw_table(cv, desc, W - 2 * pad, area_h, tw, th)
        else:
            cv.create_text((W - 2 * pad) / 2, area_h / 2, text=err, fill="#475569", font=self.font(10), justify="center", width=W - 4 * pad)
        if item.get("why"):
            self.fl_why.config(text="크기 조절 불가: " + item["why"], wraplength=W - 2 * pad)
            self.fl_why.pack(padx=pad, pady=(0, self.px(10)), anchor="w")
        else:
            self.fl_why.pack_forget()

        fly = self._fly
        fly.update_idletasks()
        fw, fh = fly.winfo_reqwidth(), fly.winfo_reqheight()
        x = self.winfo_rootx() + self.winfo_width() + self.px(8)
        if x + fw > self.winfo_screenwidth():
            x = max(self.winfo_rootx() - fw - self.px(8), 0)
        y = max(0, min(self.winfo_rooty(), self.winfo_screenheight() - fh - self.px(40)))
        fly.geometry(f"+{x}+{y}")
        if not self._fly_shown:
            self._fly_shown = True
            try:
                fly.attributes("-alpha", 0.0)
            except Exception:
                pass
            fly.deiconify()
            fly.lift()
            self._fade_in(fly)

    def _fade_in(self, fly, i=0, steps=4):
        """처음 나타날 때만 아주 짧게 서서히 보이게 한다"""
        if self._fly is not fly or not self._fly_shown:
            return
        try:
            fly.attributes("-alpha", (i + 1) / steps)
        except Exception:
            return
        if i + 1 < steps:
            self.after(15, self._fade_in, fly, i + 1, steps)

    def draw_table(self, cv, desc, W, H, tw, th):
        k = tw / desc["w"]
        ox = (W - tw) / 2
        oy = (H - th) / 2
        many = len(desc["cells"]) > 400
        for c in desc["cells"]:
            if c["fill"]:
                x0, y0 = ox + c["x"] * k, oy + c["y"] * k
                x1, y1 = x0 + c["w"] * k, y0 + c["h"] * k
                if c.get("fill2") and c["fill2"] != c["fill"]:  # 그라데이션
                    n = 40
                    gt = c.get("gtype") or ("LINEAR", 0)
                    vertical = gt[0] == "LINEAR" and gt[1] % 180 == 0
                    for j in range(n):
                        t = j / (n - 1)
                        col = lerp_color(c["fill"], c["fill2"], t)
                        if vertical:
                            cv.create_rectangle(x0, y0 + (y1 - y0) * j / n, x1, y0 + (y1 - y0) * (j + 1) / n + 1, fill=col, outline="")
                        else:
                            cv.create_rectangle(x0 + (x1 - x0) * j / n, y0, x0 + (x1 - x0) * (j + 1) / n + 1, y1, fill=col, outline="")
                else:
                    cv.create_rectangle(x0, y0, x1, y1, fill=c["fill"], outline="")
        for c in desc["cells"]:
            x0, y0 = ox + c["x"] * k, oy + c["y"] * k
            x1, y1 = x0 + c["w"] * k, y0 + c["h"] * k
            cols = c.get("scol") or {}
            for side, (a, b) in (("top", ((x0, y0), (x1, y0))), ("bottom", ((x0, y1), (x1, y1))), ("left", ((x0, y0), (x0, y1))), ("right", ((x1, y0), (x1, y1)))):
                typ, mm = c["sides"].get(side, ("NONE", 0.0))
                if typ == "NONE":
                    continue
                col = cols.get(side, "#000000")
                w = max(1, int(round(mm * 283.46 * k)))
                if typ.startswith("DOUBLE"):
                    d = max(1.5, w * 1.2)
                    if side in ("top", "bottom"):
                        cv.create_line(a[0], a[1] - d, b[0], b[1] - d, fill=col)
                        cv.create_line(a[0], a[1] + d, b[0], b[1] + d, fill=col)
                    else:
                        cv.create_line(a[0] - d, a[1], b[0] - d, b[1], fill=col)
                        cv.create_line(a[0] + d, a[1], b[0] + d, b[1], fill=col)
                else:
                    dash = (3, 2) if typ in ("DASH", "DOT", "DASH_DOT") else None
                    cv.create_line(a[0], a[1], b[0], b[1], fill=col, width=w, dash=dash)
        for c in desc["cells"]:
            if many or not c["text"]:
                continue
            x0, y0 = ox + c["x"] * k, oy + c["y"] * k
            x1, y1 = x0 + c["w"] * k, y0 + c["h"] * k
            px_size = max(c["font"] * k * 0.92, 8)
            align = c.get("align", "JUSTIFY")
            pad = 5
            if align == "CENTER":
                tx, anchor, just = (x0 + x1) / 2, "center", "center"
            elif align == "RIGHT":
                tx, anchor, just = x1 - pad, "e", "right"
            else:
                tx, anchor, just = x0 + pad, "w", "left"
            size = -int(round(min(px_size, 44)))
            font = (self.family, size, "bold") if c.get("bold") else (self.family, size)
            cv.create_text(tx, (y0 + y1) / 2, text=c["text"], fill=c.get("color", "#1F2937"), width=max(x1 - x0 - 2 * pad, 12), font=font, justify=just, anchor=anchor)

    # ---- 상태줄 ----
    def build_status(self):
        T = self.T
        bar = tk.Frame(self.container, bg=T["bg"])
        bar.pack(fill="x", padx=self.px(10), pady=(self.px(1), self.px(7)))
        self.dot = tk.Canvas(bar, width=self.px(7), height=self.px(7), bg=T["bg"], highlightthickness=0)
        self.dot_item = self.dot.create_oval(1, 1, self.px(6), self.px(6), fill=T["faint"], outline="")
        self.dot.pack(side="left", padx=(0, self.px(5)), pady=(self.px(2), 0))
        self.status_lbl = tk.Label(bar, text="", bg=T["bg"], fg=T["sub"], font=self.font(8), anchor="w", justify="left", wraplength=self.px(186))
        self.status_lbl.pack(side="left", fill="x", expand=True)
        self.set_status(*self._status)

    def set_status(self, text, kind="info"):
        T = self.T
        self._status = (text, kind)
        if self.collapsed or self.gate:
            return
        color = {"info": T["faint"], "ok": T["ok"], "err": T["err"]}[kind]
        self.status_lbl.config(text=text, fg=T["text"] if kind != "info" else T["sub"])
        self.dot.itemconfig(self.dot_item, fill=color)
        if self._status_job:
            self.after_cancel(self._status_job)
            self._status_job = None
        if kind == "ok":
            self._status_job = self.after(4000, lambda: self.set_status("클릭 삽입 · 끌어 이동 · 우클릭 그룹", "info"))

    # ---- 동작 ----
    def refresh(self, notify=False):
        if self.collapsed or self.gate:
            return
        self.items = scan_items(self.group_over)
        self._stamp = _stamp(TEMPLATE_DIR, FIXED_DIR)
        self.build_entries()
        self.fit_height(True)
        self.request_draw()
        self.start_warmup()
        if notify:
            self.set_status(f"목록을 새로 읽었습니다 (표 {len(self.items)}개)", "ok")

    def on_focus(self, e):
        if e.widget is not self:
            return
        try:
            now = _stamp(TEMPLATE_DIR, FIXED_DIR)
        except Exception:
            return
        if now != self._stamp:
            self.refresh()

    def set_theme(self, name):
        if name not in THEMES:
            return
        self.theme_name = name
        if self._fly is not None:
            self._fly.destroy()
            self._fly = None
        self.build_ui()
        self.save_now()

    def toggle_one_open(self):
        self.one_open = not self.one_open
        if self.one_open and len(self.expanded) > 1:  # 켜는 순간 여럿이 펼쳐져 있으면 하나만 남김
            keep = sorted(self.expanded)[0]
            self.expanded = {keep}
        self.save_now()
        self.fit_height(True)
        self.request_draw()

    def toggle_dense(self):
        self.dense = not self.dense
        self.ROW_H = self.GROUP_H = 22 if self.dense else 28
        self.save_now()
        self.fit_height(True)
        self.request_draw()

    def next_theme(self):
        keys = [k for k, _ in THEME_NAMES]
        i = keys.index(self.theme_name) if self.theme_name in keys else 0
        self.set_theme(keys[(i + 1) % len(keys)])

    # ---- 창 옮기기·크기 조절 ----
    def start_move(self, e):
        self._mv = (e.x_root - self.winfo_x(), e.y_root - self.winfo_y())

    def do_move(self, e):
        if self._mv:
            self.hide_flyout()
            self.geometry("+%d+%d" % (e.x_root - self._mv[0], e.y_root - self._mv[1]))

    def toggle_collapse(self):
        """제목줄만 남기고 접거나 다시 펼친다(끄지 않고 치워 두는 용도)"""
        self.hide_flyout()
        if not self.collapsed:
            self.update_idletasks()
            self._h_open = (self.winfo_width(), self.winfo_height())
            self.collapsed = True
            self.minsize(self.px(120), self.px(22))
            self.geometry("%dx%d" % (self._h_open[0], self.px(22)))
            for w in (self.edge_r, self.edge_b, self.edge_c):
                w.place_forget()
        else:
            self.collapsed = False
            self.minsize(self.px(176), self.px(96))
            self.make_edges_place()
            if self.manual:
                self.geometry("%dx%d" % self.manual)
            else:
                self.geometry("")
        self.build_ui()
        self.recolor_edges()

    def make_edges(self):
        """오른쪽·아래·모서리를 잡아 끌면 크기가 바뀐다"""
        g = self.px(4)
        self.edge_r = tk.Frame(self, cursor="sb_h_double_arrow", width=g)
        self.edge_b = tk.Frame(self, cursor="sb_v_double_arrow", height=g)
        self.edge_c = tk.Canvas(self, cursor=("size_nw_se" if os.name == "nt" else "bottom_right_corner"), width=self.px(13), height=self.px(13), highlightthickness=0)
        self.make_edges_place()
        for w, mode in ((self.edge_r, "r"), (self.edge_b, "b"), (self.edge_c, "rb")):
            w.bind("<ButtonPress-1>", lambda e, m=mode: self.start_resize(e, m))
            w.bind("<B1-Motion>", self.do_resize)
            w.bind("<ButtonRelease-1>", lambda e: self.end_resize())

    def make_edges_place(self):
        g = self.px(4)
        self.edge_r.place(relx=1.0, x=-g, y=self.px(20), width=g, relheight=1.0, height=-self.px(33))
        self.edge_b.place(rely=1.0, y=-g, x=0, height=g, relwidth=1.0, width=-self.px(13))
        self.edge_c.place(relx=1.0, rely=1.0, x=-self.px(13), y=-self.px(13), width=self.px(13), height=self.px(13))

    def recolor_edges(self):
        T = self.T
        if not hasattr(self, "edge_c"):
            return
        self.edge_r.config(bg=T["bg"])
        self.edge_b.config(bg=T["bg"])
        c = self.edge_c
        c.config(bg=T["bg"])
        c.delete("all")
        n = self.px(13)
        for k in (4, 8, 12):  # 오른쪽 아래 대각선 세 줄
            c.create_line(self.px(k), n - 1, n - 1, self.px(k), fill=T["faint"])
        for w in (self.edge_r, self.edge_b, self.edge_c):
            tk.Misc.lift(w)

    def start_resize(self, e, mode):
        self.hide_flyout()
        self._rs = (mode, e.x_root, e.y_root, self.winfo_width(), self.winfo_height())

    def do_resize(self, e):
        if not self._rs:
            return
        mode, x0, y0, w0, h0 = self._rs
        w = max(self.px(176), w0 + e.x_root - x0) if "r" in mode else w0
        h = max(self.px(96), h0 + e.y_root - y0) if "b" in mode else h0
        self.manual = (int(w), int(h))
        self.geometry("%dx%d" % (w, h))

    def end_resize(self):
        self._rs = None
        self.save_now()

    def reset_size(self):
        self.manual = None
        self.geometry("")  # 목록에 맞춰 다시 자동으로
        self.fit_height(False)
        self.request_draw()
        self.save_now()

    def on_pick(self, item):
        self.hide_flyout()
        self.set_status("넣는 중…", "info")
        self.update_idletasks()
        try:
            if item["kind"] == "make":
                rows, cols = self.counts()
                self.rows.set(str(rows))
                self.cols.set(str(cols))
                os.makedirs(CACHE_DIR, exist_ok=True)
                out = os.path.join(CACHE_DIR, "last_table.hwpx")
                build_table_hwpx(item["path"], rows, cols, out)
                insert_file(out)
                self.set_status(f"'{item['name']}' {rows}줄 × {cols}칸을 넣었습니다", "ok")
            else:
                insert_file(item["path"])
                self.set_status(f"'{item['name']}'을(를) 넣었습니다", "ok")
        except (TemplateError, ValueError) as e:
            self.set_status(f"표를 만들 수 없습니다: {e}", "err")
        except Exception as e:
            self.set_status(f"넣지 못했습니다: {e}", "err")

    # ---- 접속 승인 ----
    def acc_call(self, fn, ok, bad):
        """서버 호출을 다른 줄기에서 하고 결과를 화면 줄기에서 받는다"""
        box = {}

        def work():
            try:
                box["r"] = ("ok", fn())
            except Exception as e:
                box["r"] = ("err", e)

        threading.Thread(target=work, daemon=True).start()

        def poll(n=0):
            r = box.get("r")
            if r is None:
                if n < 110:
                    self.after(200, lambda: poll(n + 1))
                else:
                    bad(None)
                return
            if r[0] == "ok":
                ok(r[1])
            else:
                bad(r[1])

        self.after(200, poll)

    def gate_say(self, text):
        self._gate_msg = text
        try:
            if self.g_msg.winfo_exists():
                self.g_msg.config(text=text)
        except Exception:
            pass

    def _gate_entry(self, parent, label, value=""):
        T = self.T
        row = tk.Frame(parent, bg=T["bg"])
        row.pack(fill="x", pady=(0, self.px(4)))
        tk.Label(row, text=label, bg=T["bg"], fg=T["sub"], font=self.font(8, True), width=4, anchor="w").pack(side="left")
        box = tk.Frame(row, bg=T["card"], highlightbackground=T["border"], highlightcolor=T["accent"], highlightthickness=1)
        box.pack(side="left", fill="x", expand=True)
        ent = tk.Entry(box, relief="flat", bg=T["card"], fg=T["text"], insertbackground=T["text"], font=self.font(9), highlightthickness=0)
        ent.pack(fill="x", padx=self.px(5), ipady=self.px(2))
        ent.insert(0, value or "")
        ent.bind("<Button-1>", lambda e: ent.focus_force())  # 제목줄이 없는 창에서도 글자를 칠 수 있게
        return ent

    def build_gate(self):
        T = self.T
        who = self.access.get("who") or {}
        f = tk.Frame(self.container, bg=T["bg"])
        f.pack(fill="both", expand=True, padx=self.px(12), pady=(self.px(8), self.px(8)))
        tk.Label(f, text="사용 승인이 필요합니다", bg=T["bg"], fg=T["text"], font=self.font(10, True), anchor="w").pack(fill="x")
        tk.Label(f, text="소속과 이름을 적고 요청하면 관리자(이재욱)가 승인합니다.", bg=T["bg"], fg=T["sub"], font=self.font(8),
                 anchor="w", justify="left", wraplength=self.px(206)).pack(fill="x", pady=(self.px(2), self.px(8)))
        self.g_org = self._gate_entry(f, "소속", who.get("o", ""))
        self.g_name = self._gate_entry(f, "이름", who.get("n", ""))
        row = tk.Frame(f, bg=T["bg"])
        row.pack(fill="x", pady=(self.px(2), self.px(8)))
        tk.Label(row, text="기기", bg=T["bg"], fg=T["sub"], font=self.font(8, True), width=4, anchor="w").pack(side="left")
        self.g_dev = {}
        for d in hwp_access.DEVICES:
            lb = tk.Label(row, text=d, font=self.font(8), cursor="hand2", padx=self.px(8), pady=self.px(1))
            lb.pack(side="left", padx=(0, self.px(3)))
            lb.bind("<Button-1>", lambda e, d=d: self.gate_pick_dev(d))
            self.g_dev[d] = lb
        self.gate_pick_dev(self._gate_dev)
        btn = tk.Label(f, text="승인 요청", bg=T["accent"], fg=T["on_accent"], font=self.font(9, True), cursor="hand2", pady=self.px(4))
        btn.pack(fill="x")
        btn.bind("<Button-1>", lambda e: self.gate_request())
        self.g_msg = tk.Label(f, text=self._gate_msg, bg=T["bg"], fg=T["text"], font=self.font(8), anchor="w", justify="left", wraplength=self.px(206))
        self.g_msg.pack(fill="x", pady=(self.px(6), 0))
        adm = tk.Label(f, text="관리자 ▸", bg=T["bg"], fg=T["faint"], font=self.font(8), cursor="hand2", anchor="w")
        adm.pack(fill="x", pady=(self.px(6), 0))
        af = tk.Frame(f, bg=T["bg"])
        box = tk.Frame(af, bg=T["card"], highlightbackground=T["border"], highlightcolor=T["accent"], highlightthickness=1)
        box.pack(side="left", fill="x", expand=True)
        self.g_key = tk.Entry(box, show="•", relief="flat", bg=T["card"], fg=T["text"], insertbackground=T["text"], font=self.font(9), highlightthickness=0)
        self.g_key.pack(fill="x", padx=self.px(5), ipady=self.px(2))
        self.g_key.bind("<Button-1>", lambda e: self.g_key.focus_force())
        self.g_key.bind("<Return>", lambda e: self.gate_admin())
        ok = tk.Label(af, text="열기", bg=T["field"], fg=T["text"], font=self.font(8, True), cursor="hand2", padx=self.px(8))
        ok.pack(side="left", fill="y", padx=(self.px(4), 0))
        ok.bind("<Button-1>", lambda e: self.gate_admin())
        state = {"open": False}

        def toggle(e=None):
            state["open"] = not state["open"]
            if state["open"]:
                af.pack(fill="x", pady=(self.px(3), 0))
                adm.config(text="관리자 ▾")
                self.g_key.focus_force()
            else:
                af.pack_forget()
                adm.config(text="관리자 ▸")

        adm.bind("<Button-1>", toggle)
        for ent in (self.g_org, self.g_name):
            ent.bind("<Return>", lambda e: self.gate_request())

    def gate_pick_dev(self, d):
        T = self.T
        self._gate_dev = d
        for k, lb in self.g_dev.items():
            on = k == d
            lb.config(bg=T["accent_soft"] if on else T["field"], fg=T["accent"] if on else T["sub"])

    def gate_request(self):
        if self._gate_busy:
            return
        o, n = self.g_org.get().strip(), self.g_name.get().strip()
        if not o or not n:
            return self.gate_say("소속과 이름을 모두 적어 주세요")
        if not self.access.get("id"):
            self.access["id"] = hwp_access.new_id()
        dev = self._gate_dev
        self.access["who"] = {"o": o, "n": n, "d": dev, "s": "?"}
        self._gate_busy = True
        self.gate_say("요청을 보내는 중…")
        aid = self.access["id"]
        self.acc_call(lambda: hwp_access.request(aid, o, n, dev), self._gate_req_done, self._gate_fail)

    def _gate_req_done(self, d):
        self._gate_busy = False
        if d.get("e"):
            return self.gate_say("요청이 가득 찼습니다. 관리자에게 문의하세요" if d.get("e") == "full" else "요청하지 못했습니다. 잠시 뒤 다시 눌러 주세요")
        st = d.get("s")
        self.access["who"]["s"] = st
        self.save_now()
        self.gate_result(st)

    def _gate_fail(self, e):
        self._gate_busy = False
        self.gate_say("서버에 연결하지 못했습니다. 회사 보안 프로그램이 script.google.com 을 막았을 수 있습니다. "
                      "다른 인터넷(휴대폰 핫스팟)으로 해 보시거나 관리자에게 문의하세요.")

    def gate_result(self, st):
        if st == "ok":
            return self.gate_open()
        self.gate_poll_stop() if st in ("no", "none") else None
        if st == "no":
            return self.gate_say("승인이 거절되었습니다. 관리자(이재욱)에게 문의해 주세요")
        if st == "none":
            return self.gate_say("요청 기록이 없습니다. 다시 요청해 주세요")
        self.gate_say("승인 대기 중입니다. 관리자가 승인하면 자동으로 열립니다. 승인이 되지 않으면 관리자(이재욱)에게 문의해 주세요.")
        self.gate_poll_start()

    def gate_poll_start(self):
        if self._gate_poll:
            return
        busy = {"v": False}

        def done(d):
            busy["v"] = False
            if not self.gate:
                return
            st = d.get("s")
            if st == "ok":
                self.gate_open()
            elif st == "no":
                self.gate_poll_stop()
                self.gate_say("승인이 거절되었습니다. 관리자(이재욱)에게 문의해 주세요")

        def tick():
            self._gate_poll = None
            if not self.gate:
                return
            if not busy["v"] and self.access.get("id"):
                busy["v"] = True
                aid = self.access["id"]
                self.acc_call(lambda: hwp_access.status(aid), done, lambda e: busy.update(v=False))
            self._gate_poll = self.after(4000, tick)

        self._gate_poll = self.after(4000, tick)

    def gate_poll_stop(self):
        if self._gate_poll:
            try:
                self.after_cancel(self._gate_poll)
            except Exception:
                pass
            self._gate_poll = None

    def gate_admin(self):
        k = self.g_key.get().strip()
        if not k or self._gate_busy:
            return
        self._gate_busy = True
        self.gate_say("확인 중…")
        self.acc_call(lambda: hwp_access.check_admin(k), self._gate_admin_done, self._gate_fail)

    def _gate_admin_done(self, ok):
        self._gate_busy = False
        if not ok:
            return self.gate_say("관리자 키가 맞지 않습니다")
        self.access["admin"] = int(time.time())  # 키 자체는 저장하지 않는다
        self.gate_open()

    def gate_open(self):
        self.access["ok"] = int(time.time())
        self.gate = False
        self.gate_poll_stop()
        self._gate_msg = ""
        self.save_now()
        self.build_ui()
        if self.manual:
            self.geometry("%dx%d" % self.manual)
        else:
            self.geometry("")
        self.set_status("승인되었습니다", "ok")
        if hwp_access is not None and not self.access.get("admin"):
            self.after(30 * 60 * 1000, self.access_recheck)

    def access_recheck(self):
        """켜 둔 동안 30분마다 승인이 취소되지 않았는지 본다(연결이 안 되면 그냥 계속 쓴다)"""
        if hwp_access is None or self.access.get("admin"):
            return
        if not self.gate and self.access.get("id"):
            aid = self.access["id"]

            def done(d):
                st = d.get("s")
                if st == "ok":
                    self.access["ok"] = int(time.time())
                    self.save_now()
                elif st in ("no", "none"):
                    self.access["ok"] = None
                    self.gate = True
                    self.collapsed = False
                    self._gate_msg = "이 기기의 접속이 차단되었습니다. 관리자에게 문의하세요" if st == "no" else "다시 승인을 요청해 주세요"
                    self.save_now()
                    self.hide_flyout()
                    self.geometry("")
                    self.build_ui()

            self.acc_call(lambda: hwp_access.status(aid), done, lambda e: None)
        self.after(30 * 60 * 1000, self.access_recheck)

    # ---- 자동 업데이트 ----
    def set_repo(self):
        txt = simpledialog.askstring("업데이트 저장소", "GitHub 저장소 주소 (예: 계정이름/저장소이름)\n비워 두면 자동 확인을 끕니다.",
                                     initialvalue=self.update_repo, parent=self)
        if txt is None:
            return
        txt = txt.strip()
        if txt == "":
            self.update_repo = ""
            self.save_now()
            self.set_status("업데이트 확인을 껐습니다", "ok")
            return
        repo = hwp_updater.normalize_repo(txt) if hwp_updater else ""
        if not repo:
            self.set_status("주소 형식이 아닙니다 (계정/저장소)", "err")
            return
        self.update_repo = repo
        self.save_now()
        self.start_update_check(silent=False)

    def start_update_check(self, silent=True):
        if hwp_updater is None:
            if not silent:
                self.set_status("hwp_updater.py 파일이 없습니다", "err")
            return
        if not self.update_repo:
            if not silent:
                self.set_status("먼저 메뉴에서 업데이트 저장소를 설정하세요", "err")
            return
        if self._upd_busy:
            return
        self._upd_busy = True
        if not silent:
            self.set_status("새 버전 확인 중…", "info")
        box = self._upd_box = {}
        repo, br = self.update_repo, self.update_branch

        def work():
            box["res"] = hwp_updater.check(repo, br, APP_VERSION)
            try:  # 글꼴(Pretendard)이 없으면 조용히 받아 둔다 — 다음에 프로그램을 켤 때부터 적용
                if box["res"].get("ok") and hasattr(hwp_updater, "fetch_fonts"):
                    hwp_updater.fetch_fonts(BASE_DIR, repo, br, box["res"]["manifest"])
            except Exception:
                pass

        threading.Thread(target=work, daemon=True).start()
        self.after(300, lambda: self._poll_update(silent, 0))

    def _poll_update(self, silent, n):
        res = self._upd_box.get("res")
        if res is None:
            if n < 60:
                self.after(300, lambda: self._poll_update(silent, n + 1))
                return
            res = {"ok": False, "error": "응답 없음"}
        self._upd_busy = False
        if not res["ok"]:
            if not silent:
                self.set_status("확인하지 못했습니다: " + res["error"][:60], "err")
            return
        newdocs = hwp_updater.missing_docs(BASE_DIR, res["manifest"], self.docs_seen)
        if res["newer"]:
            self.upd = {"version": res["version"], "notes": res["notes"], "manifest": res["manifest"]}
            self.upd_docs = None
            self.build_ui()  # 제목줄에 '새 버전' 표시
            self.set_status("새 버전 %s 이 있습니다" % res["version"], "ok")
        elif newdocs:  # 프로그램은 같아도 새 표 양식이 올라왔으면 따로 알린다
            self.upd_docs = {"keys": newdocs, "manifest": res["manifest"]}
            self.build_ui()
            self.set_status("새 양식 %d개가 있습니다" % len(newdocs), "ok")
        else:
            if self.docs_seen is None:  # 처음 확인: 지금 있는 양식은 '받아 본 것'으로 기록
                self.docs_seen = set(hwp_updater.doc_keys(res["manifest"]))
                self.save_now()
            if not silent:
                self.set_status("최신 버전입니다 (v%s)" % APP_VERSION, "ok")

    def do_update(self):
        from tkinter import messagebox

        if not self.upd or hwp_updater is None:
            return
        if getattr(sys, "frozen", False):
            messagebox.showinfo("업데이트", "exe 로 실행 중이면 자동 교체가 아직 되지 않습니다.\n새 exe 를 받아 직접 바꿔 주세요.", parent=self)
            return
        msg = "v%s 로 업데이트합니다." % self.upd["version"]
        if self.upd.get("notes"):
            msg += "\n\n" + self.upd["notes"][:300]
        msg += "\n\n끝나면 프로그램이 다시 시작됩니다. 계속할까요?"
        if not messagebox.askyesno("업데이트", msg, parent=self):
            return
        self.set_status("내려받는 중…", "info")
        self.update_idletasks()
        res = hwp_updater.apply(BASE_DIR, self.update_repo, self.update_branch, self.upd["manifest"], APP_VERSION)
        if not res["ok"]:
            self.set_status("업데이트 실패: " + res["error"][:60], "err")
            return
        self.docs_seen = set(hwp_updater.doc_keys(self.upd["manifest"]))
        self.save_now()
        self.restart()

    def do_docs(self):
        from tkinter import messagebox

        if not self.upd_docs or hwp_updater is None:
            return
        keys = self.upd_docs["keys"]
        names = [k.split("/", 1)[1].rsplit(".", 1)[0] for k in keys]
        shown = "\n".join("· " + n for n in names[:8]) + ("\n… 외 %d개" % (len(names) - 8) if len(names) > 8 else "")
        if not messagebox.askyesno("새 양식", "새 표 양식 %d개를 추가합니다.\n\n%s\n\n(프로그램은 다시 시작하지 않습니다)" % (len(keys), shown), parent=self):
            return
        self.set_status("양식을 받는 중…", "info")
        self.update_idletasks()
        res = hwp_updater.apply_docs(BASE_DIR, self.update_repo, self.update_branch, self.upd_docs["manifest"], keys)
        self.docs_seen = set(hwp_updater.doc_keys(self.upd_docs["manifest"]))
        self.upd_docs = None
        self.save_now()
        self.build_ui()
        self.refresh()
        if res["warn"]:
            self.set_status("%d개 추가, 못 받은 것 %d개" % (len(res["added"]), len(res["warn"])), "err")
        else:
            self.set_status("양식 %d개를 추가했습니다" % len(res["added"]), "ok")

    def restart(self):
        exe = sys.executable
        if os.name == "nt":
            w = os.path.join(os.path.dirname(exe), "pythonw.exe")  # 검은 창 없는 실행기
            if os.path.exists(w):
                exe = w
        flags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW
        try:
            subprocess.Popen([exe, os.path.join(BASE_DIR, "hwp_table_inserter.py")], cwd=BASE_DIR, creationflags=flags)
        except Exception as e:
            self.set_status("다시 시작하지 못했습니다. 직접 다시 실행하세요: %s" % e, "err")
            return
        self.destroy()

    def open_dir(self, path):
        os.makedirs(path, exist_ok=True)
        try:
            os.startfile(path)
        except AttributeError:
            pass

    def on_close(self):
        r, c = self.counts()
        g = self.geometry()
        pos = "+" + g.split("+", 1)[1] if "+" in g else ""
        self.save_now()
        self.destroy()


def _log_error():
    """창이 없는 실행에서는 오류가 보이지 않으므로 파일로 남기고 팝업으로 알린다"""
    import traceback
    from tkinter import messagebox

    text = traceback.format_exc()
    try:
        with open(os.path.join(BASE_DIR, "error_log.txt"), "a", encoding="utf-8") as f:
            f.write(text + "\n")
    except Exception:
        pass
    try:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("표 삽입기 시작 실패", text[-600:] + "\n\n(error_log.txt에도 저장했습니다)")
    except Exception:
        pass


def _hide_console():
    """run_inserter.bat 로 열 때 생기는 검은 창을 숨긴다.
    이 프로그램 혼자 쓰는 콘솔일 때만 숨긴다(터미널에서 직접 실행했다면 터미널은 그대로 둔다)."""
    try:
        import ctypes

        k32 = ctypes.windll.kernel32
        hwnd = k32.GetConsoleWindow()
        if not hwnd:
            return
        procs = (ctypes.c_uint * 4)()
        if k32.GetConsoleProcessList(procs, 4) == 1:
            ctypes.windll.user32.ShowWindow(hwnd, 0)
    except Exception:
        pass


if __name__ == "__main__":
    _hide_console()
    try:
        App().mainloop()
    except Exception:
        _log_error()
