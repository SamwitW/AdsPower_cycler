# -*- coding: utf-8 -*-
"""
AdsPower Cycler (v2) + Google Sheets

Что делает:
- Загружает профили AdsPower через Local API (авто при старте приложения).
- RUN по выбранным профилям (serial_number):
    1) Стартует профиль через API
    2) Подключается Selenium к ws.selenium (remote debugging)
    3) Гарантирует >=2 вкладок и переключается на 2-ю вкладку (без Ctrl+2/кликов)
    4) Ждёт решения пользователя:
        →  OK      (зелёный)
        ←  BAD     (красный)
        ↓  PROXY   (красный + текст "прокси слетел")
        ESC STOP
    5) Красит ячейку D/E/F (Server 1/2/3) в строке, где A == serial_number
    6) Закрывает профиль через API stop
- Ускорение: предзапуск следующего профиля в фоне (prefetch=1), окно минимизируется,
  а когда ты закрыл текущий — следующий поднимается мгновенно.

Зависимости:
    pip install requests selenium google-api-python-client google-auth

Важно:
- AdsPower должен быть запущен, Local API доступен.
- Таблица Google должна быть расшарена на service-account email из JSON.
"""
import ctypes
import queue
import re
import threading
import time
from dataclasses import dataclass
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ===================== DEFAULTS =====================
DEFAULT_ADSPOWER_API_URL = "http://local.adspower.net:50325"
DEFAULT_SHEETS_URL = "https://docs.google.com/spreadsheets/d/1Hb3vPAOetPlvpS5nDM3TtWU_NjPiu9_rWC2o_LKtJ9I/edit?gid=0#gid=0"
DEFAULT_SHEET_NAME = "Tg"

OK_HEX = "#34a853"
BAD_HEX = "#ff0000"

SPREADSHEET_ID_FROM_URL = re.compile(r"/spreadsheets/d/([a-zA-Z0-9-_]+)")
RANGE_TOKEN_RE = re.compile(r"^\s*(\d+)\s*(?:-\s*(\d+)\s*)?$")
# ====================================================

# ------------------------- Utils -------------------------
def hex_to_google_rgb(hex_color: str):
    s = (hex_color or "").strip().lstrip("#")
    if len(s) != 6:
        raise ValueError(f"Неверный HEX: {hex_color}")
    r = int(s[0:2], 16) / 255.0
    g = int(s[2:4], 16) / 255.0
    b = int(s[4:6], 16) / 255.0
    return {"red": r, "green": g, "blue": b}

def normalize_spreadsheet_id(s: str) -> str:
    s = (s or "").strip()
    m = SPREADSHEET_ID_FROM_URL.search(s)
    return m.group(1) if m else s

def parse_serial_selector(text: str):
    out = set()
    if not text:
        return out
    for part in text.split(","):
        part = part.strip()
        if not part:
            continue
        m = RANGE_TOKEN_RE.match(part)
        if not m:
            continue
        a = int(m.group(1))
        b = int(m.group(2)) if m.group(2) else a
        if b < a:
            a, b = b, a
        out.update(range(a, b + 1))
    return out

def find_default_json_near_script():
    try:
        base = Path(__file__).resolve().parent
    except Exception:
        base = Path.cwd()
    candidates = sorted(base.glob("*gen-lang-client*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
    return str(candidates[0]) if candidates else ""

def human_bool(ok: bool):
    return "подключено" if ok else "не подключено"

# ------------------------- WinAPI (minimize/restore) -------------------------
user32 = ctypes.WinDLL("user32", use_last_error=True)

BOOL = ctypes.c_int
UINT = ctypes.c_uint
DWORD = ctypes.c_uint32
HWND = ctypes.c_void_p
LPARAM = ctypes.c_ssize_t

WNDENUMPROC = ctypes.WINFUNCTYPE(BOOL, HWND, LPARAM)

EnumWindows = user32.EnumWindows
EnumWindows.argtypes = [WNDENUMPROC, LPARAM]
EnumWindows.restype = BOOL

IsWindowVisible = user32.IsWindowVisible
IsWindowVisible.argtypes = [HWND]
IsWindowVisible.restype = BOOL

GetWindowThreadProcessId = user32.GetWindowThreadProcessId
GetWindowThreadProcessId.argtypes = [HWND, ctypes.c_void_p]
GetWindowThreadProcessId.restype = DWORD

GetClassNameW = user32.GetClassNameW
GetClassNameW.argtypes = [HWND, ctypes.c_wchar_p, ctypes.c_int]
GetClassNameW.restype = ctypes.c_int

ShowWindow = user32.ShowWindow
ShowWindow.argtypes = [HWND, ctypes.c_int]
ShowWindow.restype = BOOL

SetForegroundWindow = user32.SetForegroundWindow
SetForegroundWindow.argtypes = [HWND]
SetForegroundWindow.restype = BOOL

BringWindowToTop = user32.BringWindowToTop
BringWindowToTop.argtypes = [HWND]
BringWindowToTop.restype = BOOL

SW_MINIMIZE = 6
SW_RESTORE = 9

def _get_class(hwnd_int: int) -> str:
    buf = ctypes.create_unicode_buffer(256)
    GetClassNameW(HWND(hwnd_int), buf, 256)
    return (buf.value or "").strip()

def find_main_window_by_pid(pid: int):
    """
    Ищем верхнеуровневое окно Chrome по PID.
    В AdsPower профиле это обычно Chrome_WidgetWin_1.
    """
    found = []
    pid_c = DWORD(pid)

    @WNDENUMPROC
    def cb(hwnd, lparam):
        if not IsWindowVisible(hwnd):
            return True
        cur = DWORD(0)
        GetWindowThreadProcessId(hwnd, ctypes.byref(cur))
        if cur.value != pid_c.value:
            return True
        hwnd_val = int(ctypes.cast(hwnd, ctypes.c_void_p).value or 0)
        if hwnd_val == 0:
            return True
        cls = _get_class(hwnd_val)
        if cls == "Chrome_WidgetWin_1":
            found.append(hwnd_val)
        return True

    EnumWindows(cb, 0)
    # обычно один, берём первый
    return found[0] if found else None

def minimize_hwnd(hwnd_int: int):
    if hwnd_int:
        ShowWindow(HWND(hwnd_int), SW_MINIMIZE)

def restore_foreground(hwnd_int: int):
    if hwnd_int:
        ShowWindow(HWND(hwnd_int), SW_RESTORE)
        SetForegroundWindow(HWND(hwnd_int))
        BringWindowToTop(HWND(hwnd_int))

# ------------------------- AdsPower Local API -------------------------
class AdsPowerAPI:
    def __init__(self):
        self.base_url = DEFAULT_ADSPOWER_API_URL
        self.api_key = ""
        self.ok = False

    def _headers(self):
        if self.api_key.strip():
            return {"Authorization": f"Bearer {self.api_key.strip()}"}
        return {}

    def _get(self, path: str, params: dict | None = None, timeout=15):
        import requests
        url = self.base_url.rstrip("/") + path
        r = requests.get(url, params=params or {}, headers=self._headers(), timeout=timeout)
        r.raise_for_status()
        data = r.json()
        if isinstance(data, dict) and data.get("code", 0) != 0:
            raise RuntimeError(data.get("msg", "AdsPower API error"))
        return data

    def ping(self):
        self._get("/api/v1/group/list", timeout=8)
        self.ok = True

    def list_profiles(self, group_id: str | None = None, page_size=100, max_pages=200):
        all_rows = []
        page = 1
        while page <= max_pages:
            params = {"page": page, "page_size": page_size}
            if group_id:
                params["group_id"] = str(group_id)
            data = self._get("/api/v1/user/list", params=params)
            block = data.get("data", {}) or {}
            rows = block.get("list", []) or []
            all_rows.extend(rows)
            if len(rows) < page_size:
                break
            page += 1
            time.sleep(1.05)  # безопасно для rate-limit
        return all_rows

    def start_browser(self, user_id: str, ip_tab: int = 1, open_tabs: int = 0, new_first_tab: int = 0):
        params = {"user_id": user_id, "ip_tab": int(ip_tab), "open_tabs": int(open_tabs), "new_first_tab": int(new_first_tab)}
        data = self._get("/api/v1/browser/start", params=params, timeout=60)
        return data.get("data", {}) or {}

    def stop_browser(self, user_id: str):
        self._get("/api/v1/browser/stop", params={"user_id": user_id}, timeout=20)

# ------------------------- Google Sheets -------------------------
class SheetsClient:
    def __init__(self):
        self.service = None
        self.spreadsheet_id = None
        self.sheet_name = None
        self.sheet_id = None
        self._colA_cache = None
        self._colA_cache_at = 0.0

    def connect(self, credentials_json_path: str, spreadsheet_id_or_url: str, sheet_name: str):
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds = service_account.Credentials.from_service_account_file(credentials_json_path, scopes=scopes)
        self.service = build("sheets", "v4", credentials=creds, cache_discovery=False)

        self.spreadsheet_id = normalize_spreadsheet_id(spreadsheet_id_or_url)
        self.sheet_name = (sheet_name or "").strip()

        meta = self.service.spreadsheets().get(spreadsheetId=self.spreadsheet_id).execute()
        sid = None
        for sh in meta.get("sheets", []):
            props = sh.get("properties", {})
            if props.get("title") == self.sheet_name:
                sid = props.get("sheetId")
                break
        if sid is None:
            raise RuntimeError(f"Не нашёл лист '{self.sheet_name}'.")
        self.sheet_id = sid
        self._colA_cache = None

    def _read_colA(self, max_rows=10000, cache_seconds=6):
        now = time.time()
        if self._colA_cache is not None and (now - self._colA_cache_at) < cache_seconds:
            return self._colA_cache
        rng = f"'{self.sheet_name}'!A1:A{max_rows}"
        resp = self.service.spreadsheets().values().get(
            spreadsheetId=self.spreadsheet_id, range=rng, majorDimension="COLUMNS"
        ).execute()
        values = resp.get("values", [[]])
        col = values[0] if values else []
        self._colA_cache = col
        self._colA_cache_at = now
        return col

    @staticmethod
    def _find_row_index(colA_values, key_str: str):
        ks = str(key_str).strip()
        for i0, v in enumerate(colA_values):
            if str(v).strip() == ks:
                return i0 + 1
        return None

    def update_status(self, key_str: str, server: int, status: str, ok_color, bad_color):
        if not self.service:
            raise RuntimeError("Sheets: нет подключения.")
        col_letter = {1: "D", 2: "E", 3: "F"}.get(int(server))
        if not col_letter:
            raise ValueError("Server должен быть 1/2/3.")

        colA = self._read_colA()
        row = self._find_row_index(colA, key_str)
        if not row:
            raise RuntimeError(f"Не нашёл '{key_str}' в колонке A.")

        color = ok_color if status == "OK" else bad_color
        col_index = {"D": 3, "E": 4, "F": 5}[col_letter]

        cell = {"userEnteredFormat": {"backgroundColor": color}}
        fields = ["userEnteredFormat.backgroundColor"]
        if status == "PROXY":
            cell["userEnteredValue"] = {"stringValue": "прокси слетел"}
            fields.append("userEnteredValue")

        req = {
            "requests": [{
                "repeatCell": {
                    "range": {
                        "sheetId": self.sheet_id,
                        "startRowIndex": row - 1,
                        "endRowIndex": row,
                        "startColumnIndex": col_index,
                        "endColumnIndex": col_index + 1
                    },
                    "cell": cell,
                    "fields": ",".join(fields)
                }
            }]
        }
        self.service.spreadsheets().batchUpdate(spreadsheetId=self.spreadsheet_id, body=req).execute()
        return f"{col_letter}{row} = {status} (key={key_str})"

# ------------------------- Selenium attach + tab logic -------------------------
def attach_selenium(webdriver_path: str, debugger_addr: str):
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    try:
        from selenium.webdriver.chrome.service import Service
        svc = Service(executable_path=webdriver_path)
        opts = Options()
        opts.add_experimental_option("debuggerAddress", debugger_addr)
        driver = webdriver.Chrome(service=svc, options=opts)
    except Exception:
        opts = Options()
        opts.add_experimental_option("debuggerAddress", debugger_addr)
        driver = webdriver.Chrome(webdriver_path, options=opts)
    return driver

def close_translate_popup_best_effort(driver):
    """
    Chrome translate bubble/infobar часто не DOM-доступен.
    Лучшее, что можно сделать без кликов: ESC несколько раз + фокус на документ.
    """
    try:
        from selenium.webdriver.common.action_chains import ActionChains
        from selenium.webdriver.common.keys import Keys
        actions = ActionChains(driver)
        for _ in range(3):
            actions.send_keys(Keys.ESCAPE).perform()
            time.sleep(0.15)
    except Exception:
        pass
    try:
        driver.execute_script("window.focus();")
    except Exception:
        pass

def switch_to_second_tab(driver, timeout=14.0):
    """
    Надёжно: ждём handles, если <2 — создаём 2-ю вкладку, потом switch на index 1.
    Перед/после — пытаемся закрыть translate popup.
    """
    t0 = time.time()
    while time.time() - t0 < timeout:
        try:
            hs = driver.window_handles
            if len(hs) >= 2:
                break
        except Exception:
            pass
        time.sleep(0.25)

    try:
        hs = driver.window_handles
    except Exception:
        hs = []

    if len(hs) < 2:
        try:
            driver.execute_script("window.open('about:blank','_blank');")
            time.sleep(0.5)
            hs = driver.window_handles
        except Exception:
            return False, ""

    # сначала на первую: закрыть переводчик, чтобы не мешал window focus
    try:
        driver.switch_to.window(hs[0])
        close_translate_popup_best_effort(driver)
    except Exception:
        pass

    # теперь на вторую
    try:
        hs2 = driver.window_handles
        if len(hs2) < 2:
            return False, ""
        driver.switch_to.window(hs2[1])
        close_translate_popup_best_effort(driver)
        title = ""
        try:
            title = driver.title or ""
        except Exception:
            title = ""
        return True, title
    except Exception:
        return False, ""

# ------------------------- Global keyboard hook (ctypes) -------------------------
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

WPARAM = ctypes.c_size_t
HINSTANCE = ctypes.c_void_p
HHOOK = ctypes.c_void_p
LRESULT = ctypes.c_ssize_t

VK_LEFT = 0x25
VK_RIGHT = 0x27
VK_DOWN = 0x28
VK_ESCAPE = 0x1B

WH_KEYBOARD_LL = 13
WM_KEYDOWN = 0x0100
WM_SYSKEYDOWN = 0x0104
WM_QUIT = 0x0012

GetModuleHandleW = kernel32.GetModuleHandleW
GetModuleHandleW.argtypes = [ctypes.c_wchar_p]
GetModuleHandleW.restype = HINSTANCE

GetCurrentThreadId = kernel32.GetCurrentThreadId
GetCurrentThreadId.argtypes = []
GetCurrentThreadId.restype = DWORD

PostThreadMessageW = user32.PostThreadMessageW
PostThreadMessageW.argtypes = [DWORD, UINT, WPARAM, LPARAM]
PostThreadMessageW.restype = BOOL

class POINT(ctypes.Structure):
    _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

class MSG(ctypes.Structure):
    _fields_ = [("hwnd", ctypes.c_void_p), ("message", UINT), ("wParam", WPARAM), ("lParam", LPARAM),
                ("time", DWORD), ("pt", POINT)]

GetMessageW = user32.GetMessageW
GetMessageW.argtypes = [ctypes.POINTER(MSG), ctypes.c_void_p, UINT, UINT]
GetMessageW.restype = BOOL

SetWindowsHookExW = user32.SetWindowsHookExW
SetWindowsHookExW.argtypes = [ctypes.c_int, ctypes.c_void_p, HINSTANCE, DWORD]
SetWindowsHookExW.restype = HHOOK

UnhookWindowsHookEx = user32.UnhookWindowsHookEx
UnhookWindowsHookEx.argtypes = [HHOOK]
UnhookWindowsHookEx.restype = BOOL

CallNextHookEx = user32.CallNextHookEx
CallNextHookEx.argtypes = [HHOOK, ctypes.c_int, WPARAM, LPARAM]
CallNextHookEx.restype = LRESULT

class KBDLLHOOKSTRUCT(ctypes.Structure):
    _fields_ = [("vkCode", DWORD), ("scanCode", DWORD), ("flags", DWORD), ("time", DWORD), ("dwExtraInfo", ctypes.c_void_p)]

LowLevelKeyboardProc = ctypes.WINFUNCTYPE(LRESULT, ctypes.c_int, WPARAM, LPARAM)

class GlobalHook:
    def __init__(self, q_out: queue.Queue, enabled_getter):
        self.q = q_out
        self.enabled_getter = enabled_getter
        self.hook = None
        self.thread = None
        self.tid = 0
        self._proc = None

    def start(self):
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()

    def stop(self):
        if self.tid:
            PostThreadMessageW(self.tid, WM_QUIT, 0, 0)

    def _run(self):
        self.tid = int(GetCurrentThreadId())

        @LowLevelKeyboardProc
        def proc(nCode, wParam, lParam):
            if nCode == 0 and (wParam == WM_KEYDOWN or wParam == WM_SYSKEYDOWN):
                if not self.enabled_getter():
                    return CallNextHookEx(self.hook, nCode, wParam, lParam)
                kb = ctypes.cast(lParam, ctypes.POINTER(KBDLLHOOKSTRUCT)).contents
                vk = int(kb.vkCode)
                if vk == VK_RIGHT:
                    self.q.put(("OK", None)); return 1
                if vk == VK_LEFT:
                    self.q.put(("BAD", None)); return 1
                if vk == VK_DOWN:
                    self.q.put(("PROXY", None)); return 1
                if vk == VK_ESCAPE:
                    self.q.put(("STOP", None)); return 1
            return CallNextHookEx(self.hook, nCode, wParam, lParam)

        self._proc = proc
        hmod = GetModuleHandleW(None)
        self.hook = SetWindowsHookExW(WH_KEYBOARD_LL, self._proc, hmod, 0)

        msg = MSG()
        while GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
            pass

        if self.hook:
            UnhookWindowsHookEx(self.hook)
            self.hook = None

# ------------------------- Data models -------------------------
@dataclass
class ProfileRow:
    serial_number: int
    user_id: str
    name: str
    group_name: str

@dataclass
class Session:
    profile: ProfileRow
    driver: object
    ws: str
    webdriver_path: str
    pid: int | None
    hwnd: int | None
    tab2_title: str

# ------------------------- Collapsible UI section -------------------------
class Collapsible(ttk.Frame):
    def __init__(self, master, title: str, status_var: tk.StringVar, initially_open=False):
        super().__init__(master)
        self._open = initially_open
        self.status_var = status_var

        self.header = ttk.Frame(self)
        self.header.pack(fill="x")

        self.btn = ttk.Button(self.header, text=("▾" if self._open else "▸"), width=2, command=self.toggle)
        self.btn.pack(side="left", padx=(0, 6))

        self.lbl = ttk.Label(self.header, text=title, font=("Segoe UI", 10, "bold"))
        self.lbl.pack(side="left")

        self.badge = ttk.Label(self.header, textvariable=self.status_var, foreground="#666")
        self.badge.pack(side="right")

        self.body = ttk.Frame(self)
        if self._open:
            self.body.pack(fill="x", pady=(6, 0))

    def toggle(self):
        self._open = not self._open
        self.btn.configure(text=("▾" if self._open else "▸"))
        if self._open:
            self.body.pack(fill="x", pady=(6, 0))
        else:
            self.body.pack_forget()

# ------------------------- App -------------------------
class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("AdsPower Cycler — Google Sheets")
        self.root.geometry("980x600")
        self.root.minsize(900, 560)

        # core
        self.ads = AdsPowerAPI()
        self.sheets = SheetsClient()
        self.ok_color = hex_to_google_rgb(OK_HEX)
        self.bad_color = hex_to_google_rgb(BAD_HEX)

        # state
        self.running = False
        self.busy = False
        self.run_list: list[ProfileRow] = []
        self.idx = -1

        self.current: Session | None = None
        self.prefetch: Session | None = None
        self.prefetch_enabled = tk.BooleanVar(value=True)

        # comms
        self.hotkey_q = queue.Queue()
        self.api_q = queue.Queue()

        # vars
        self.v_ads_status = tk.StringVar(value="не подключено")
        self.v_sheets_status = tk.StringVar(value="не подключено")
        self.v_stage = tk.StringVar(value="Готово к настройке.")
        self.v_now = tk.StringVar(value="—")
        self.v_tab2 = tk.StringVar(value="—")
        self.v_id = tk.StringVar(value="—")

        self.v_ads_url = tk.StringVar(value=DEFAULT_ADSPOWER_API_URL)
        self.v_ads_key = tk.StringVar(value="")

        # Tabs behavior (AdsPower start params)
        # open_tabs: 0 = Open (сохранённые вкладки профиля), 1 = Close (пустой) — чаще нужен 0
        self.v_ip_tab = tk.IntVar(value=1)
        self.v_open_tabs = tk.IntVar(value=0)
        self.v_new_first_tab = tk.IntVar(value=0)

        self.v_json_path = tk.StringVar(value=find_default_json_near_script())
        self.v_sheet_url = tk.StringVar(value=DEFAULT_SHEETS_URL)
        self.v_sheet_name = tk.StringVar(value=DEFAULT_SHEET_NAME)
        self.v_server = tk.IntVar(value=1)

        self.v_group = tk.StringVar(value="(все)")
        self.v_search = tk.StringVar(value="")
        self.v_quick = tk.StringVar(value="")

        # data
        self.profiles: list[ProfileRow] = []
        self.filtered: list[ProfileRow] = []
        self.group_names: list[str] = ["(все)"]

        self._ui()

        # hook: активен только когда RUN и не busy
        self.hook = GlobalHook(self.hotkey_q, enabled_getter=lambda: bool(self.running and not self.busy))
        self.hook.start()

        # loops
        self.root.after(60, self._poll_hotkeys)
        self.root.after(120, self._poll_apiq)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        # autostart: try connect ads + load profiles + connect sheets (if json exists)
        self.root.after(200, self._auto_bootstrap)

    # ---------- UI ----------
    def _ui(self):
        outer = ttk.Frame(self.root, padding=10)
        outer.pack(fill="both", expand=True)

        ttk.Label(
            outer,
            text="Клавиши (когда RUN):  → OK   ← BAD   ↓ прокси слетел   ESC стоп",
            foreground="#666"
        ).pack(anchor="w")

        # AdsPower section
        self.sec_ads = Collapsible(outer, "AdsPower Local API", self.v_ads_status, initially_open=True)
        self.sec_ads.pack(fill="x", pady=(8, 0))
        f = self.sec_ads.body

        r1 = ttk.Frame(f); r1.pack(fill="x")
        ttk.Label(r1, text="API URL:").pack(side="left")
        ttk.Entry(r1, textvariable=self.v_ads_url).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(r1, text="Проверить", command=self._ads_check).pack(side="right")

        r2 = ttk.Frame(f); r2.pack(fill="x", pady=(6, 0))
        ttk.Label(r2, text="API key:").pack(side="left")
        ttk.Entry(r2, textvariable=self.v_ads_key).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Label(r2, text="(если требуется)", foreground="#666").pack(side="left")

        r3 = ttk.Frame(f); r3.pack(fill="x", pady=(6, 0))
        ttk.Checkbutton(r3, text="IP-tab (ip_tab=1)", variable=self.v_ip_tab).pack(side="left")
        ttk.Label(r3, text="Tabs:", foreground="#666").pack(side="left", padx=(12, 0))
        self.cmb_tabs = ttk.Combobox(r3, state="readonly", width=12, values=["Open", "Close"])
        self.cmb_tabs.current(0)
        self.cmb_tabs.pack(side="left", padx=6)
        self.cmb_tabs.bind("<<ComboboxSelected>>", lambda _e: self._on_tabs_mode())
        ttk.Checkbutton(r3, text="new_first_tab", variable=self.v_new_first_tab).pack(side="left", padx=(12, 0))
        ttk.Checkbutton(r3, text="Prefetch next", variable=self.prefetch_enabled).pack(side="left", padx=(12, 0))
        ttk.Button(r3, text="Обновить профили", command=self._load_profiles).pack(side="right")

        # Sheets section
        self.sec_sheets = Collapsible(outer, "Google Sheets", self.v_sheets_status, initially_open=False)
        self.sec_sheets.pack(fill="x", pady=(10, 0))
        f = self.sec_sheets.body

        rr0 = ttk.Frame(f); rr0.pack(fill="x")
        ttk.Button(rr0, text="JSON…", command=self._pick_json).pack(side="left")
        ttk.Entry(rr0, textvariable=self.v_json_path).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(rr0, text="Подключиться", command=self._sheets_connect).pack(side="right")

        rr1 = ttk.Frame(f); rr1.pack(fill="x", pady=(6, 0))
        ttk.Label(rr1, text="Spreadsheet URL/ID:").pack(side="left")
        ttk.Entry(rr1, textvariable=self.v_sheet_url).pack(side="left", fill="x", expand=True, padx=6)

        rr2 = ttk.Frame(f); rr2.pack(fill="x", pady=(6, 0))
        ttk.Label(rr2, text="Sheet:").pack(side="left")
        ttk.Entry(rr2, textvariable=self.v_sheet_name, width=12).pack(side="left", padx=6)
        ttk.Label(rr2, text="Server:").pack(side="left", padx=(10, 0))
        ttk.Combobox(rr2, values=[1, 2, 3], width=3, state="readonly", textvariable=self.v_server).pack(side="left", padx=6)

        # Profiles box
        box = ttk.LabelFrame(outer, text="Профили (выдели нужные)")
        box.pack(fill="both", expand=True, pady=(10, 0))

        top = ttk.Frame(box); top.pack(fill="x", padx=8, pady=(8, 6))
        ttk.Label(top, text="Группа:").pack(side="left")
        self.cmb_group = ttk.Combobox(top, state="readonly", values=self.group_names, textvariable=self.v_group, width=22)
        self.cmb_group.pack(side="left", padx=6)
        self.cmb_group.bind("<<ComboboxSelected>>", lambda _e: self._apply_filter())

        ttk.Label(top, text="Поиск:").pack(side="left", padx=(12, 0))
        ent = ttk.Entry(top, textvariable=self.v_search, width=24)
        ent.pack(side="left", padx=6)
        ent.bind("<KeyRelease>", lambda _e: self._apply_filter())

        ttk.Label(top, text="serial:").pack(side="left", padx=(12, 0))
        ttk.Entry(top, textvariable=self.v_quick, width=16).pack(side="left", padx=6)
        ttk.Button(top, text="Выбрать", command=self._quick_select).pack(side="left")

        ttk.Button(top, text="Выбрать всё", command=self._select_all).pack(side="right")
        ttk.Button(top, text="Снять", command=self._clear_sel).pack(side="right", padx=(0, 6))

        self.tree = ttk.Treeview(box, columns=("serial", "name", "group", "user_id"), show="headings", selectmode="extended")
        for col, text, w, anchor in [
            ("serial", "№", 60, "center"),
            ("name", "Name", 260, "w"),
            ("group", "Group", 180, "w"),
            ("user_id", "user_id", 160, "w"),
        ]:
            self.tree.heading(col, text=text)
            self.tree.column(col, width=w, anchor=anchor)
        self.tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=(0, 8))
        sb = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y", padx=8, pady=(0, 8))
        self.tree.configure(yscrollcommand=sb.set)

        # RUN box
        run = ttk.LabelFrame(outer, text="RUN")
        run.pack(fill="x", pady=(10, 0))
        rr = ttk.Frame(run); rr.pack(fill="x", padx=8, pady=8)

        self.btn_start = ttk.Button(rr, text="Старт", command=self.start)
        self.btn_stop = ttk.Button(rr, text="Стоп", command=self.stop, state="disabled")
        self.btn_ok = ttk.Button(rr, text="OK →", command=lambda: self._handle_decision("OK"), state="disabled")
        self.btn_bad = ttk.Button(rr, text="BAD ←", command=lambda: self._handle_decision("BAD"), state="disabled")
        self.btn_proxy = ttk.Button(rr, text="PROXY ↓", command=lambda: self._handle_decision("PROXY"), state="disabled")

        self.btn_start.pack(side="left")
        self.btn_stop.pack(side="left", padx=8)
        self.btn_ok.pack(side="left", padx=(18, 6))
        self.btn_bad.pack(side="left", padx=6)
        self.btn_proxy.pack(side="left", padx=6)

        info = ttk.Frame(run); info.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Label(info, text="Текущее:").pack(side="left")
        ttk.Label(info, textvariable=self.v_now, foreground="#444").pack(side="left", padx=6)
        ttk.Label(info, text="ID:").pack(side="left", padx=(16, 0))
        ttk.Label(info, textvariable=self.v_id, foreground="#444").pack(side="left", padx=6)
        ttk.Label(info, text="Tab2:").pack(side="left", padx=(16, 0))
        ttk.Label(info, textvariable=self.v_tab2, foreground="#666").pack(side="left", padx=6)

        # Status
        st = ttk.LabelFrame(outer, text="Статус")
        st.pack(fill="x", pady=(10, 0))
        ttk.Label(st, textvariable=self.v_stage, wraplength=920, justify="left").pack(anchor="w", padx=8, pady=8)

    def _on_tabs_mode(self):
        self.v_open_tabs.set(0 if self.cmb_tabs.get() == "Open" else 1)

    # ---------- bootstrap ----------
    def _auto_bootstrap(self):
        # 1) AdsPower ping -> profiles auto load
        self._ads_check(auto_load_profiles=True)
        # 2) Sheets auto connect if json exists
        jp = self.v_json_path.get().strip()
        if jp and Path(jp).exists():
            self._sheets_connect()

    # ---------- AdsPower ----------
    def _ads_check(self, auto_load_profiles=False):
        def worker():
            try:
                self._stage("AdsPower: проверяю API…")
                self.ads.base_url = self.v_ads_url.get().strip()
                self.ads.api_key = self.v_ads_key.get().strip()
                self.ads.ping()
                self.api_q.put(("ADS_OK", auto_load_profiles))
            except Exception as e:
                self.api_q.put(("ADS_ERR", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def _load_profiles(self):
        if not self.ads.ok:
            self._stage("AdsPower: сначала нажми «Проверить».")
            return

        def worker():
            try:
                self._stage("AdsPower: загружаю профили…")
                rows = self.ads.list_profiles(group_id=None)
                self.api_q.put(("PROFILES", rows))
            except Exception as e:
                self.api_q.put(("PROFILES_ERR", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    # ---------- Sheets ----------
    def _pick_json(self):
        p = filedialog.askopenfilename(title="Service account JSON", filetypes=[("JSON", "*.json"), ("All", "*.*")])
        if p:
            self.v_json_path.set(p)

    def _sheets_connect(self):
        def worker():
            try:
                self._stage("Sheets: подключаю…")
                jp = self.v_json_path.get().strip()
                url = self.v_sheet_url.get().strip()
                name = self.v_sheet_name.get().strip()
                if not jp:
                    raise RuntimeError("Выбери JSON.")
                if not url:
                    raise RuntimeError("Впиши URL/ID таблицы.")
                if not name:
                    raise RuntimeError("Впиши имя листа.")
                self.sheets.connect(jp, url, name)
                self.api_q.put(("SHEETS_OK", None))
            except Exception as e:
                self.api_q.put(("SHEETS_ERR", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    # ---------- Profiles filter/select ----------
    def _apply_filter(self):
        q = (self.v_search.get() or "").strip().lower()
        grp = self.v_group.get()

        base = self.profiles
        if grp and grp != "(все)":
            base = [p for p in base if p.group_name == grp]

        if q:
            base = [p for p in base if (
                q in p.name.lower() or q in p.user_id.lower() or q in p.group_name.lower() or q in str(p.serial_number)
            )]

        self.filtered = base
        self._render_tree()

    def _render_tree(self):
        self.tree.delete(*self.tree.get_children())
        for p in self.filtered:
            self.tree.insert("", "end", iid=p.user_id, values=(p.serial_number, p.name, p.group_name, p.user_id))

    def _quick_select(self):
        want = parse_serial_selector(self.v_quick.get())
        if not want:
            return
        self.tree.selection_remove(self.tree.selection())
        for p in self.filtered:
            if p.serial_number in want:
                self.tree.selection_add(p.user_id)
        for p in self.filtered:
            if p.serial_number in want:
                self.tree.see(p.user_id)
                break

    def _select_all(self):
        self.tree.selection_set([p.user_id for p in self.filtered])

    def _clear_sel(self):
        self.tree.selection_remove(self.tree.selection())

    def _selected_profiles(self):
        sel = list(self.tree.selection())
        by_id = {p.user_id: p for p in self.filtered}
        out = [by_id[uid] for uid in sel if uid in by_id]
        out.sort(key=lambda x: x.serial_number)
        return out

    # ---------- RUN ----------
    def start(self):
        if self.running or self.busy:
            return
        if not self.ads.ok:
            messagebox.showwarning("AdsPower", "AdsPower API не подключен. Нажми «Проверить».")
            return
        if not self.sheets.service:
            messagebox.showwarning("Google Sheets", "Google Sheets не подключен.")
            return
        sel = self._selected_profiles()
        if not sel:
            messagebox.showwarning("Профили", "Выдели профили в списке.")
            return

        self.run_list = sel
        self.idx = -1
        self.running = True
        self._set_run_buttons(running=True)
        self._stage("RUN: готовлю первый профиль…")
        self._open_next(promote_prefetch=False)

    def stop(self):
        if not self.running:
            return
        self.running = False
        self._set_run_buttons(running=False)
        self._stage("Остановлено.")
        self._cleanup_session_async(self.current)
        self._cleanup_session_async(self.prefetch)
        self.current = None
        self.prefetch = None
        self._set_current_ui(None)

    def _set_run_buttons(self, running: bool):
        self.btn_start.configure(state=("disabled" if running else "normal"))
        self.btn_stop.configure(state=("normal" if running else "disabled"))
        state = ("normal" if running else "disabled")
        self.btn_ok.configure(state=state)
        self.btn_bad.configure(state=state)
        self.btn_proxy.configure(state=state)

    def _set_current_ui(self, sess: Session | None):
        if not sess:
            self.v_now.set("—")
            self.v_id.set("—")
            self.v_tab2.set("—")
            return
        p = sess.profile
        self.v_now.set(f"#{p.serial_number}  [{p.user_id}]")
        self.v_id.set(str(p.serial_number))
        self.v_tab2.set((sess.tab2_title or "—")[:80])

    def _stage(self, text: str):
        # одно поле, всегда заменяет предыдущее
        self.v_stage.set(text)

    def _open_next(self, promote_prefetch: bool):
        """
        Открыть следующий профиль.
        Если promote_prefetch=True и prefetch готов — поднимаем его мгновенно.
        """
        if not self.running:
            return

        # если есть готовый prefetch и он следующий
        if promote_prefetch and self.prefetch:
            self.current = self.prefetch
            self.prefetch = None
            self._stage("RUN: поднимаю предзапущенный профиль…")
            if self.current.hwnd:
                restore_foreground(self.current.hwnd)
            self.busy = False
            self._set_current_ui(self.current)
            self._stage("Готово. Смотри 2-ю вкладку. → / ← / ↓")
            # запустить следующий prefetch
            self._prefetch_next_async()
            return

        self.busy = True
        self.idx += 1
        if self.idx >= len(self.run_list):
            self.busy = False
            self.running = False
            self._set_run_buttons(False)
            self._stage("Готово: профили закончились.")
            self._set_current_ui(None)
            return

        prof = self.run_list[self.idx]
        self._stage(f"RUN: запускаю профиль #{prof.serial_number}…")

        def worker():
            try:
                # закрыть текущий (на всякий)
                self._cleanup_session_sync(self.current)
                self.current = None

                sess = self._start_session(prof, minimize=False)
                self.api_q.put(("RUN_READY", sess))
            except Exception as e:
                self.api_q.put(("RUN_ERR", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def _prefetch_next_async(self):
        """
        Предзапуск следующего профиля: старт + attach selenium + switch tab2, затем minimize окно.
        Чтобы не мешал текущему — после minimize возвращаем фокус текущему.
        """
        if not self.running:
            return
        if not self.prefetch_enabled.get():
            return
        if self.prefetch is not None:
            return
        nxt = self.idx + 1
        if nxt >= len(self.run_list):
            return

        prof = self.run_list[nxt]
        cur_hwnd = self.current.hwnd if self.current else None
        self._stage(f"Prefetch: запускаю #{prof.serial_number} в фоне…")

        def worker():
            try:
                sess = self._start_session(prof, minimize=True)
                # вернуть фокус на текущий
                if cur_hwnd:
                    restore_foreground(cur_hwnd)
                self.api_q.put(("PREFETCH_READY", sess))
            except Exception as e:
                self.api_q.put(("PREFETCH_ERR", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def _start_session(self, prof: ProfileRow, minimize: bool) -> Session:
        data = self.ads.start_browser(
            prof.user_id,
            ip_tab=int(self.v_ip_tab.get()),
            open_tabs=int(self.v_open_tabs.get()),
            new_first_tab=int(self.v_new_first_tab.get()),
        )
        ws = (data.get("ws", {}) or {}).get("selenium")
        webdriver_path = data.get("webdriver")
        pid = None
        try:
            pid = int(data.get("pid")) if data.get("pid") else None
        except Exception:
            pid = None

        if not ws or not webdriver_path:
            raise RuntimeError("AdsPower start: не вернул ws.selenium или webdriver.")

        driver = attach_selenium(webdriver_path, ws)

        ok, tab2_title = switch_to_second_tab(driver, timeout=16.0)
        if not ok:
            # как запасной вариант — попробуем ещё раз после паузы (иногда вкладки подтягиваются позже)
            time.sleep(1.0)
            ok2, tab2_title2 = switch_to_second_tab(driver, timeout=10.0)
            if not ok2:
                try:
                    driver.quit()
                except Exception:
                    pass
                raise RuntimeError("Не удалось переключиться на 2-ю вкладку (мешает попап/вкладки не открылись).")

            tab2_title = tab2_title2

        hwnd = None
        if pid:
            # даём чуть времени появиться окну
            t0 = time.time()
            while time.time() - t0 < 6.0 and hwnd is None:
                hwnd = find_main_window_by_pid(pid)
                if hwnd:
                    break
                time.sleep(0.25)

        if minimize and hwnd:
            minimize_hwnd(hwnd)

        return Session(profile=prof, driver=driver, ws=ws, webdriver_path=webdriver_path, pid=pid, hwnd=hwnd, tab2_title=tab2_title)

    def _cleanup_session_sync(self, sess: Session | None):
        if not sess:
            return
        try:
            if sess.driver:
                try:
                    sess.driver.quit()
                except Exception:
                    pass
        finally:
            try:
                self.ads.stop_browser(sess.profile.user_id)
            except Exception:
                pass

    def _cleanup_session_async(self, sess: Session | None):
        if not sess:
            return
        threading.Thread(target=lambda: self._cleanup_session_sync(sess), daemon=True).start()

    def _handle_decision(self, decision: str):
        if not self.running or self.busy:
            return
        if not self.current:
            return
        self.busy = True

        sess = self.current
        key = str(sess.profile.serial_number)
        server = int(self.v_server.get())

        self._stage(f"{decision}: обновляю Google Sheets для {key}…")

        def worker():
            try:
                info = self.sheets.update_status(
                    key_str=key,
                    server=server,
                    status=decision,
                    ok_color=self.ok_color,
                    bad_color=self.bad_color,
                )
                # закрываем текущий профиль
                self._stage("Закрываю профиль…")
                self._cleanup_session_sync(sess)
                self.api_q.put(("DECISION_DONE", info))
            except Exception as e:
                self.api_q.put(("DECISION_ERR", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    # ---------- Hotkeys / api queue ----------
    def _poll_hotkeys(self):
        try:
            while True:
                evt, _ = self.hotkey_q.get_nowait()
                if evt == "STOP":
                    self.stop()
                elif evt == "OK":
                    self._handle_decision("OK")
                elif evt == "BAD":
                    self._handle_decision("BAD")
                elif evt == "PROXY":
                    self._handle_decision("PROXY")
        except queue.Empty:
            pass
        self.root.after(60, self._poll_hotkeys)

    def _poll_apiq(self):
        try:
            while True:
                kind, payload = self.api_q.get_nowait()

                if kind == "ADS_OK":
                    self.ads.ok = True
                    self.v_ads_status.set(human_bool(True))
                    self._stage("AdsPower OK.")
                    if payload:  # auto load
                        self._load_profiles()

                elif kind == "ADS_ERR":
                    self.ads.ok = False
                    self.v_ads_status.set(human_bool(False))
                    self._stage(f"AdsPower ошибка: {payload}")
                    # не спамим модалкой при автозапуске, только если пользователь явно просил — но тут проще показать
                    messagebox.showerror("AdsPower API", payload)

                elif kind == "PROFILES":
                    rows = payload or []
                    profs = []
                    for r in rows:
                        try:
                            sn = int(r.get("serial_number") or 0)
                        except Exception:
                            continue
                        uid = str(r.get("user_id") or "").strip()
                        if not uid or sn <= 0:
                            continue
                        profs.append(ProfileRow(
                            serial_number=sn,
                            user_id=uid,
                            name=str(r.get("name") or ""),
                            group_name=str(r.get("group_name") or ""),
                        ))
                    profs.sort(key=lambda x: x.serial_number)
                    self.profiles = profs
                    self.group_names = ["(все)"] + sorted({p.group_name for p in profs if p.group_name})
                    self.cmb_group.configure(values=self.group_names)
                    self.v_group.set("(все)")
                    self._apply_filter()
                    self._stage(f"Профили загружены: {len(self.profiles)}. Выдели нужные и нажми Старт.")

                elif kind == "PROFILES_ERR":
                    self._stage(f"Ошибка профилей: {payload}")
                    messagebox.showerror("Profiles", payload)

                elif kind == "SHEETS_OK":
                    self.v_sheets_status.set(human_bool(True))
                    self._stage("Google Sheets подключен ✅")

                elif kind == "SHEETS_ERR":
                    self.v_sheets_status.set(human_bool(False))
                    self._stage(f"Sheets ошибка: {payload}")
                    messagebox.showerror("Google Sheets", payload)

                elif kind == "RUN_READY":
                    self.current = payload
                    self.busy = False
                    # вывести окно
                    if self.current.hwnd:
                        restore_foreground(self.current.hwnd)
                    self._set_current_ui(self.current)
                    self._stage("Готово. Смотри 2-ю вкладку. → OK / ← BAD / ↓ прокси слетел")
                    # запуск prefetch
                    self._prefetch_next_async()

                elif kind == "RUN_ERR":
                    self.busy = False
                    self._stage(f"RUN ошибка: {payload}")
                    messagebox.showerror("RUN", payload)

                elif kind == "PREFETCH_READY":
                    # если во время prefetch остановили — просто закрыть
                    if not self.running:
                        self._cleanup_session_async(payload)
                    else:
                        self.prefetch = payload
                        self._stage("Prefetch готов (следующий профиль уже запущен).")

                elif kind == "PREFETCH_ERR":
                    # не критично — просто продолжим без prefetch
                    self.prefetch = None
                    self._stage(f"Prefetch не удался: {payload}")

                elif kind == "DECISION_DONE":
                    info = payload
                    self.busy = False
                    self.current = None
                    # мгновенно поднять предзапуск, если он есть
                    self._stage(f"Обновлено: {info}. Открываю следующий…")
                    self._open_next(promote_prefetch=True)

                elif kind == "DECISION_ERR":
                    self.busy = False
                    self._stage(f"Ошибка обновления: {payload} (профиль не закрыт)")
                    messagebox.showerror("Update error", payload)

        except queue.Empty:
            pass
        self.root.after(120, self._poll_apiq)

    def _on_close(self):
        try:
            self.hook.stop()
        except Exception:
            pass
        self.running = False
        self._cleanup_session_async(self.current)
        self._cleanup_session_async(self.prefetch)
        self.root.destroy()


def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
