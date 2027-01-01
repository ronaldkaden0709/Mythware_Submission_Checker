# -*- coding: utf-8 -*-
"""
極域提交檢查工具 (Mythware Submission Checker) v3.1
重寫版：保留原有全部功能，重新設計介面排版。
"""

import os
import sys
import json
import re
import ssl
import csv
import shutil
import subprocess
import tempfile
import threading
import urllib.request
import urllib.parse
from collections import defaultdict
from datetime import datetime, timedelta

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

from i18n import tr, set_lang, get_lang


APP_NAME = "極域提交檢查工具"
APP_VERSION = "3.8"
EXE_NAME = "Mythware_Submission_Checker.exe"
SETTINGS_FILE = "submission_checker_settings.json"

# 粵華中學視覺識別：深藍盾牌、紅色十字與木棉、黃紅校旗、校訓「德修學講」
SCHOOL_NAME = {"zh": "粵華中學", "en": "YUET WAH COLLEGE"}
SCHOOL_MOTTO = {
    "zh": "德修學講  ·  IN VIRTUTE SCIENTIA",
    "en": "IN VIRTUTE SCIENTIA  ·  Virtue & Learning",
}
SCHOOL_SUB = {
    "zh": "極域提交檢查工具  ·  Mythware Submission Checker",
    "en": "Mythware Submission Checker  ·  Yuet Wah College",
}

PRESET_EXTS = (
    ("Word", ".docx,.doc"),
    ("Excel", ".xlsx,.xls"),
    ("PPT", ".pptx,.ppt"),
    ("PDF", ".pdf"),
    (tr("圖片"), ".jpg,.png"),
    (tr("壓縮"), ".zip,.rar"),
    ("TXT", ".txt"),
)

# 測考規則預設值（老師可自行修改，中英分開儲存）
DEFAULT_EXAM_RULES_ZH = "\n".join([
    "電腦必須保持靜音，違者按測考違規處理。",
    "禁止偷看他人屏幕或交頭接耳，違者按測考違規處理。",
    "禁止使用手機、智能手錶或其他電子通訊裝置，違者按測考違規處理。",
    "禁止攜帶或查閱未經許可的書籍、筆記及任何資料，違者按測考違規處理。",
    "必須獨立作答，不得抄襲、傳遞答案或協助他人作答，違者按測考違規處理。",
    "不得擅自離開座位；如有需要，請舉手示意監考老師。",
    "未經許可不得使用 USB 手指、雲端硬碟或其他檔案傳輸工具，違者按測考違規處理。",
    "請按指定檔名格式及時提交檔案，格式錯誤或逾期提交可能視為未交並按0分處理。",
    "考試時間結束後請立即停止作答，留在原位等候老師指示，未及時停筆者，一律按測考違規處理。",
    "必須遵守監考老師的一切指示。",
])

DEFAULT_EXAM_RULES_EN = "\n".join([
    "All computers must remain muted. Violators will be dealt with as exam misconduct.",
    "Do not look at other students' screens or whisper. Violators will be dealt with as exam misconduct.",
    "Mobile phones, smartwatches and other electronic communication devices are prohibited. Violators will be dealt with as exam misconduct.",
    "Unauthorised books, notes and reference materials are prohibited. Violators will be dealt with as exam misconduct.",
    "Work independently. Copying, sharing answers or helping others is prohibited and will be dealt with as exam misconduct.",
    "Do not leave your seat without permission. Raise your hand if you need assistance.",
    "USB drives, cloud storage and other file-transfer tools are prohibited unless authorised. Violators will be dealt with as exam misconduct.",
    "Submit your file on time using the required filename format. Incorrect or late submissions may be treated as missing and awarded zero marks.",
    "Stop writing immediately when time is up and remain seated until instructed. Failure to stop on time will be dealt with as exam misconduct.",
    "Follow all instructions given by the invigilating teacher.",
])

# v3.6 舊版預設規則，用於自動升級尚未自訂規則的舊設定檔
OLD_DEFAULT_RULES_ZH = DEFAULT_EXAM_RULES_ZH.replace(
    "格式錯誤或逾期提交可能視為未交並按0分處理。",
    "格式錯誤或逾期提交可能視為未交並按測考違規處理。",
).replace(
    "考試時間結束後請立即停止作答，留在原位等候老師指示，未及時停筆者，一律按測考違規處理。",
    "考試時間結束後請立即停止作答，留在原位等候老師指示。",
)
OLD_DEFAULT_RULES_EN = DEFAULT_EXAM_RULES_EN.replace(
    "treated as missing and awarded zero marks.",
    "treated as missing or as exam misconduct.",
).replace(
    " Failure to stop on time will be dealt with as exam misconduct.",
    "",
)

DEFAULT_SETTINGS = {
    "folder": "",
    "machines": "",
    "check_format": True,
    "allowed_exts": ".docx,.doc",
    "update_source": "https://github.com/ronaldkaden0709/Mythware_Submission_Checker",
    "update_mode": "github",
    "auto_check_update": True,
    "alert_unknown": True,
    "sound_alert": False,
    "language": "zh",
    "exam_mode": False,
    "exam_minutes": 60,
    "machine_letter": "A",
    "machine_range_start": 1,
    "machine_range_end": 30,
    "exam_rules_zh": DEFAULT_EXAM_RULES_ZH,
    "exam_rules_en": DEFAULT_EXAM_RULES_EN,
}


# ---------------------------------------------------------------------------
# 基礎工具
# ---------------------------------------------------------------------------
def app_dir():
    """程式所在資料夾（exe 模式回傳 exe 目錄，腳本模式回傳腳本目錄）。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def settings_path():
    return os.path.join(app_dir(), SETTINGS_FILE)


def load_settings():
    settings = dict(DEFAULT_SETTINGS)
    path = settings_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                settings.update(data)
            # 舊版預設規則自動升級；若老師已自訂規則則保留不改
            if settings.get("exam_rules_zh") == OLD_DEFAULT_RULES_ZH:
                settings["exam_rules_zh"] = DEFAULT_EXAM_RULES_ZH
            if settings.get("exam_rules_en") == OLD_DEFAULT_RULES_EN:
                settings["exam_rules_en"] = DEFAULT_EXAM_RULES_EN
        except Exception:
            pass
    return settings


def save_settings(settings):
    try:
        with open(settings_path(), "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False


def parse_exts(text):
    """把 '.docx,.doc' / 'docx doc' / '*.pdf' 解析成 ['.docx', '.doc']。"""
    result = []
    for part in re.split(r"[,;\s]+", (text or "").strip()):
        part = part.strip()
        if not part:
            continue
        part = part.replace("*", "")
        if not part.startswith("."):
            part = "." + part
        part = part.lower()
        if part != "." and part not in result:
            result.append(part)
    return result


def get_file_ext(filename):
    return os.path.splitext(filename)[1].lower()


def extract_machine_name(filename):
    """
    從檔案名稱中提取機器名稱。
    格式: ***(機器名稱)_檔案名稱.格式
      ***(PC01)_作業.docx   -> PC01
      xxx(PC02)_報告.pptx   -> PC02
      (PC03)_test.txt       -> PC03
    """
    stem = os.path.splitext(os.path.basename(filename))[0]
    head = stem.split("_", 1)[0] if "_" in stem else stem
    m = re.search(r"[（(]([^）)]*)[）)]", head)
    if m:
        return m.group(1).strip()
    return re.sub(r"^[*\\s]+", "", head).strip()


def scan_folder(folder_path, expected_machines, allowed_exts):
    expected = set(m.strip() for m in expected_machines if m and m.strip())
    allowed = set(parse_exts(allowed_exts)) if allowed_exts else set()

    submitted = defaultdict(list)
    wrong_format = defaultdict(list)
    unknown_files = []

    try:
        names = os.listdir(folder_path)
    except Exception:
        names = []

    for fn in names:
        full = os.path.join(folder_path, fn)
        if not os.path.isfile(full):
            continue
        if allowed and get_file_ext(fn) not in allowed:
            machine = extract_machine_name(fn) or tr("（無法識別）")
            wrong_format[machine].append(fn)
            continue
        machine = extract_machine_name(fn)
        if not machine or machine not in expected:
            unknown_files.append(fn)
            continue
        submitted[machine].append(fn)

    not_submitted = sorted(expected - set(submitted))
    wrong_only = [m for m in not_submitted if m in wrong_format]

    return {
        "submitted": dict(submitted),
        "wrong_format": dict(wrong_format),
        "not_submitted": not_submitted,
        "wrong_only": wrong_only,
        "unknown_files": unknown_files,
    }


def get_folder_signature(folder_path):
    """資料夾特徵值（檔名 + 修改時間），用於偵測是否有新檔案。"""
    try:
        items = []
        for fn in os.listdir(folder_path):
            full = os.path.join(folder_path, fn)
            if os.path.isfile(full):
                items.append((fn, os.path.getmtime(full)))
        return tuple(sorted(items))
    except Exception:
        return ()


# ---------------------------------------------------------------------------
# 網路 / 更新
# ---------------------------------------------------------------------------
def build_ssl_context():
    try:
        return ssl.create_default_context(cafile=None)
    except Exception:
        try:
            return ssl._create_unverified_context()
        except Exception:
            return None


def get_system_proxy():
    """讀取 Windows 系統代理設定。"""
    if os.name != "nt":
        return {}
    try:
        import winreg
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Internet Settings",
        )
        enabled, _ = winreg.QueryValueEx(key, "ProxyEnable")
        server, _ = winreg.QueryValueEx(key, "ProxyServer")
        winreg.CloseKey(key)
        if not enabled:
            return {}
        proxies = {}
        for part in str(server).split(";"):
            if "=" in part:
                scheme, addr = part.split("=", 1)
                addr = addr if "://" in addr else "http://" + addr
                proxies[scheme.strip()] = addr
            else:
                addr = part if "://" in part else "http://" + part
                proxies["http"] = addr
                proxies["https"] = addr
        return proxies
    except Exception:
        return {}


def build_opener(ctx=None, proxies=None):
    """建立帶 SSL context 與系統代理的 opener（context 必須放在 HTTPSHandler）。"""
    handlers = [urllib.request.ProxyHandler(proxies if proxies else {})]
    if ctx is not None:
        handlers.append(urllib.request.HTTPSHandler(context=ctx))
    return urllib.request.build_opener(*handlers)


def url_get(url, timeout=10, headers=None):
    req = urllib.request.Request(url, headers=headers or {"User-Agent": "MythwareChecker/" + APP_VERSION})
    ctx = build_ssl_context()
    proxies = get_system_proxy()
    opener = build_opener(ctx, proxies)
    with opener.open(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8", errors="replace")


def parse_version(text):
    nums = re.findall(r"\d+", text or "")
    return tuple(int(n) for n in nums) if nums else (0,)


def is_newer(remote, local):
    r, l = parse_version(remote), parse_version(local)
    n = max(len(r), len(l))
    r = r + (0,) * (n - len(r))
    l = l + (0,) * (n - len(l))
    return r > l


def parse_github_repo(text):
    text = (text or "").strip()
    if not text:
        return None
    m = re.search(r"github\.com[/:]([^/]+)/([^/\s]+?)(?:\.git)?$", text)
    if m:
        return m.group(1), m.group(2)
    m = re.match(r"^([A-Za-z0-9_.-]+)/([A-Za-z0-9_.-]+)$", text)
    if m:
        return m.group(1), m.group(2)
    return None


def resolve_update_source(source, mode="auto"):
    source = (source or "").strip().strip('"')
    mode = (mode or "auto").lower()
    if not source:
        return None
    repo = parse_github_repo(source)
    if repo and mode in ("auto", "github"):
        return {"kind": "github", "owner": repo[0], "repo": repo[1]}
    if mode == "github":
        return None
    if mode == "folder" or os.path.isdir(source):
        return {"kind": "folder", "base": source}
    if mode == "url" or source.startswith(("http://", "https://")):
        base = source
        if base.endswith("/version.txt"):
            base = base[:-len("/version.txt")]
        return {"kind": "url", "base": base}
    return None


def github_headers():
    return {
        "Accept": "application/vnd.github+json",
        "User-Agent": "MythwareChecker/" + APP_VERSION,
    }


def get_github_release_info(info):
    last_err = None
    url = "https://api.github.com/repos/%s/%s/releases/latest" % (info["owner"], info["repo"])
    try:
        raw = url_get(url, timeout=12, headers=github_headers())
        data = json.loads(raw)
        exe_url = ""
        for asset in data.get("assets", []):
            if asset.get("name", "").lower().endswith(".exe"):
                exe_url = asset.get("browser_download_url", "")
                break
        version = data.get("name") or data.get("tag_name") or ""
        if exe_url:
            return version, exe_url
    except Exception as e:
        last_err = e
    try:
        url = "https://api.github.com/repos/%s/%s/tags" % (info["owner"], info["repo"])
        data = json.loads(url_get(url, timeout=12, headers=github_headers()))
        if isinstance(data, list) and data:
            return data[0].get("name", ""), ""
    except Exception as e:
        last_err = e
    if last_err is not None:
        raise RuntimeError(tr("無法連線至 GitHub：") + str(last_err)[:120])
    raise RuntimeError(tr("GitHub 倉庫沒有任何 release 或 tag。"))


def fetch_remote_version(info):
    if info["kind"] == "github":
        return get_github_release_info(info)
    if info["kind"] == "folder":
        path = os.path.join(info["base"], "version.txt")
        if not os.path.exists(path):
            raise RuntimeError(tr("找不到 version.txt：") + path)
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            version = f.read().strip()
        exe_path = os.path.join(info["base"], EXE_NAME)
        return version, exe_path if os.path.exists(exe_path) else ""
    url = info["base"].rstrip("/") + "/version.txt"
    version = url_get(url, timeout=12).strip()
    return version, ""


def prepare_update(info, progress_cb=None):
    version, target = fetch_remote_version(info)
    if progress_cb:
        progress_cb(tr("遠端版本: ") + version)
    ts = datetime.now().strftime("%H%M%S")
    tmp = os.path.join(tempfile.gettempdir(), "MSC_update_%s.exe" % ts)

    if info["kind"] == "folder":
        if not target or not os.path.exists(target):
            candidates = [f for f in os.listdir(info["base"]) if f.lower().endswith(".exe")]
            if not candidates:
                raise RuntimeError(tr("更新資料夾內找不到 exe：") + info["base"])
            target = os.path.join(info["base"], candidates[0])
        shutil.copy2(target, tmp)
    else:
        if not target:
            raise RuntimeError("找不到可下載的 exe。\n請在 GitHub Release 中上傳 " + EXE_NAME + tr(" 作為附件。"))
        if progress_cb:
            progress_cb(tr("正在下載新版本..."))
        req = urllib.request.Request(target, headers={"User-Agent": "MythwareChecker/" + APP_VERSION})
        ctx = build_ssl_context()
        proxies = get_system_proxy()
        opener = urllib.request.build_opener(
            urllib.request.ProxyHandler(proxies) if proxies else urllib.request.ProxyHandler({})
        )
        with opener.open(req, timeout=180, context=ctx) as resp, open(tmp, "wb") as f:
            while True:
                chunk = resp.read(100000)
                if not chunk:
                    break
                f.write(chunk)
        if os.path.getsize(tmp) < 100000:
            raise RuntimeError(tr("下載的檔案太小，可能不是有效的 exe。"))
    return tmp, version


def apply_update(new_exe_path):
    if not getattr(sys, "frozen", False):
        return False
    current = os.path.abspath(sys.executable)
    ts = datetime.now().strftime("%H%M%S")
    bat = os.path.join(tempfile.gettempdir(), "msc_update_%s.bat" % ts)
    lines = [
        "@echo off",
        "chcp 65001 >nul",
        "timeout /t 2 /nobreak >nul",
        'copy /y "%s" "%s" >nul' % (new_exe_path, current),
        'if exist "%s" start "" "%s"' % (current, current),
        'del /f /q "%s" >nul 2>nul' % new_exe_path,
        'del /f /q "%%~f0" >nul 2>nul',
    ]
    with open(bat, "w", encoding="mbcs", errors="ignore") as f:
        f.write("\r\n".join(lines) + "\r\n")
    subprocess.Popen(["cmd", "/c", bat], creationflags=8)
    return True


# ---------------------------------------------------------------------------
# 介面
# ---------------------------------------------------------------------------
class SubmissionCheckerApp:
    def __init__(self, root):
        self.root = root
        self.settings = load_settings()
        set_lang(self.settings.get("language", "zh"))
        self.last_result = None
        self.auto_running = False
        self.auto_timer = None
        self.last_signature = None
        self.busy = False
        self.update_info = None

        self.folder_var = tk.StringVar(value=self.settings.get("folder", ""))
        machines = self.settings.get("machines", "")
        if isinstance(machines, list):
            machines = "\n".join(machines)
        self.machine_text_value = tk.StringVar(value=machines)
        self.check_format_var = tk.BooleanVar(value=bool(self.settings.get("check_format", True)))
        self.ext_var = tk.StringVar(value=self.settings.get("allowed_exts", ".docx,.doc"))
        self.auto_var = tk.BooleanVar(value=False)
        self.auto_update_interval = tk.IntVar(value=3)
        self.update_source_var = tk.StringVar(value=self.settings.get("update_source", ""))
        self.update_mode_var = tk.StringVar(value=self.settings.get("update_mode", "github"))
        self.auto_check_update_var = tk.BooleanVar(value=bool(self.settings.get("auto_check_update", True)))
        self.language_var = tk.StringVar(value="English" if get_lang() == "en" else "中文")
        self.alert_unknown_var = tk.BooleanVar(value=bool(self.settings.get("alert_unknown", True)))
        self.sound_alert_var = tk.BooleanVar(value=bool(self.settings.get("sound_alert", False)))
        self.exam_mode_var = tk.BooleanVar(value=bool(self.settings.get("exam_mode", False)))
        self.exam_minutes_var = tk.IntVar(value=int(self.settings.get("exam_minutes", 60) or 60))
        self.machine_letter_var = tk.StringVar(value=self.settings.get("machine_letter", "A") or "A")
        self.machine_start_var = tk.IntVar(value=int(self.settings.get("machine_range_start", 1) or 1))
        self.machine_end_var = tk.IntVar(value=int(self.settings.get("machine_range_end", 30) or 30))
        # 考試計時狀態
        self.exam_running = False
        self.exam_end_time = None
        self.exam_timer = None
        self.exam_countdown_var = tk.StringVar(value="")
        self.exam_rules = {
            "zh": str(self.settings.get("exam_rules_zh") or DEFAULT_EXAM_RULES_ZH),
            "en": str(self.settings.get("exam_rules_en") or DEFAULT_EXAM_RULES_EN),
        }
        self.rules_overlay = None
        self.status_var = tk.StringVar(value=tr("就緒"))
        self.banner_var = tk.StringVar(value=tr("尚未檢查"))
        self.count_vars = {
            "expected": tk.StringVar(value="0"),
            "submitted": tk.StringVar(value="0"),
            "missing": tk.StringVar(value="0"),
            "wrong": tk.StringVar(value="0"),
            "rate": tk.StringVar(value="0%"),
        }

        root.title("%s · %s  v%s" % (SCHOOL_NAME[get_lang()], tr(APP_NAME), APP_VERSION))
        root.geometry("1240x900")
        root.minsize(1060, 760)
        self._center_root()
        self._build_ui()
        # 啟動即全視窗（Windows zoomed，非瀏覽器 F11）
        try:
            root.state("zoomed")
        except Exception:
            pass
        root.protocol("WM_DELETE_WINDOW", self.on_close)

        if self.auto_check_update_var.get() and self.update_source_var.get().strip():
            root.after(1200, self._ask_startup_update)

    def _center_root(self):
        self.root.update_idletasks()
        w, h = 1240, 900
        x = (self.root.winfo_screenwidth() - w) // 2
        y = (self.root.winfo_screenheight() - h) // 2
        self.root.geometry("%dx%d+%d+%d" % (w, h, max(0, x), max(0, y)))

    # ------------------------------------------------------------------
    def _build_ui(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        BG = "#f7f4ec"
        CARD = "#ffffff"
        NAVY = "#14315b"
        NAVY2 = "#1e4072"
        BLUE = "#1e4072"
        GOLD = "#d4a017"
        GOLD_LIGHT = "#f5df9e"
        GOLD_PALE = "#f3ebd8"
        RED = "#b22222"
        TEXT = "#1f2937"
        MUTED = "#6b7280"
        ORANGE = "#b06000"
        GREEN = "#1e7d4f"

        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD, relief="flat")
        style.configure("TLabel", background=BG, foreground=TEXT, font=("Microsoft JhengHei", 10))
        style.configure("Card.TLabel", background=CARD, foreground=TEXT, font=("Microsoft JhengHei", 10))
        style.configure("Muted.TLabel", background=BG, foreground=MUTED, font=("Microsoft JhengHei", 9))
        style.configure("Section.TLabel", background=CARD, foreground=NAVY,
                        font=("Microsoft JhengHei", 11, "bold"))
        style.configure("Header.TLabel", background=NAVY, foreground="white",
                        font=("Microsoft JhengHei", 18, "bold"))
        style.configure("SubHeader.TLabel", background=NAVY, foreground=GOLD_LIGHT,
                        font=("Microsoft JhengHei", 9))
        style.configure("Version.TLabel", background=NAVY2, foreground=GOLD_LIGHT,
                        font=("Consolas", 10, "bold"))
        style.configure("Status.TLabel", background=NAVY, foreground="#a7f3d0",
                        font=("Microsoft JhengHei", 10))
        style.configure("TButton", font=("Microsoft JhengHei", 10), padding=6)
        style.configure("Primary.TButton", font=("Microsoft JhengHei", 11, "bold"),
                        foreground="white", background=NAVY, padding=(10, 8))
        style.map("Primary.TButton", background=[("active", RED)])
        style.configure("Ghost.TButton", font=("Microsoft JhengHei", 10),
                        foreground=NAVY, background=GOLD_PALE, padding=(8, 6))
        style.map("Ghost.TButton", background=[("active", GOLD_LIGHT)])
        style.configure("TCheckbutton", background=CARD, foreground=TEXT,
                        font=("Microsoft JhengHei", 10))
        style.configure("TRadiobutton", background=CARD, foreground=TEXT,
                        font=("Microsoft JhengHei", 10))
        style.configure("TEntry", padding=5, font=("Microsoft JhengHei", 10))
        style.configure("TCombobox", padding=4, font=("Microsoft JhengHei", 10))
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", font=("Microsoft JhengHei", 10, "bold"),
                        padding=(14, 8), background=GOLD_PALE, foreground=NAVY)
        style.map("TNotebook.Tab", background=[("selected", NAVY)],
                  foreground=[("selected", GOLD_LIGHT)])
        style.configure("Treeview", font=("Microsoft JhengHei", 10), rowheight=27,
                        background=CARD, fieldbackground=CARD, foreground=TEXT)
        style.configure("Treeview.Heading", font=("Microsoft JhengHei", 10, "bold"),
                        background=GOLD_PALE, foreground=NAVY)
        style.map("Treeview", background=[("selected", "#f5df9e")])

        self.root.configure(background=BG)

        # ----- 頂部紅金校旗飾帶 -----
        tk.Frame(self.root, bg=RED, height=4).pack(fill="x", side="top")
        tk.Frame(self.root, bg=GOLD, height=3).pack(fill="x", side="top")

        # ----- 頂部標題列（粵華中學風格，最大化時自動重排） -----
        header = tk.Frame(self.root, bg=NAVY, height=112)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)
        lang = get_lang()

        # 左：校徽 + 校名 + 校訓
        title_box = tk.Frame(header, bg=NAVY)
        title_box.pack(side="left", fill="y", padx=(18, 0), pady=12)
        tk.Label(title_box, image=self._crest_photo(4), bg=NAVY, bd=0).pack(side="left", padx=(0, 12))
        brand_box = tk.Frame(title_box, bg=NAVY)
        brand_box.pack(side="left", fill="y")
        tk.Label(brand_box, text=SCHOOL_NAME[lang], bg=NAVY, fg="white",
                 font=("Microsoft JhengHei", 17, "bold")).pack(anchor="w")
        tk.Label(brand_box, text=SCHOOL_SUB[lang], bg=NAVY, fg=GOLD_LIGHT,
                 font=("Microsoft JhengHei", 9)).pack(anchor="w", pady=(1, 0))
        tk.Label(brand_box, text=SCHOOL_MOTTO[lang], bg=NAVY, fg="#cbd5e1",
                 font=("Microsoft JhengHei", 8)).pack(anchor="w", pady=(3, 0))

        # 中：未交機器 banner（金色左飾條，自動填充剩餘寬度）
        banner_box = tk.Frame(header, bg=NAVY2)
        banner_box.pack(side="left", fill="both", expand=True, padx=20, pady=14)
        tk.Frame(banner_box, bg=GOLD, width=4).pack(side="left", fill="y")
        banner_inner = tk.Frame(banner_box, bg=NAVY2)
        banner_inner.pack(side="left", fill="both", expand=True)
        tk.Label(banner_inner, text=tr("未交機器"), bg=NAVY2, fg=GOLD_LIGHT,
                 font=("Microsoft JhengHei", 9, "bold")).pack(anchor="w", padx=10, pady=(4, 0))
        self.banner_label = tk.Label(banner_inner, textvariable=self.banner_var, bg=NAVY2,
                                     fg="#fecaca", font=("Microsoft JhengHei", 12, "bold"),
                                     anchor="w", padx=10, pady=3, wraplength=600, justify="left")
        self.banner_label.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        banner_inner.bind("<Configure>", lambda e: self.banner_label.configure(wraplength=max(200, e.width - 24)))

        # 右：考試倒數 + 語言 + 版本 + 狀態
        status_box = tk.Frame(header, bg=NAVY)
        status_box.pack(side="right", fill="y", padx=(0, 20), pady=14)
        self.exam_countdown_label = tk.Label(status_box, textvariable=self.exam_countdown_var,
                                             bg="#8c1d18", fg=GOLD_LIGHT,
                                             font=("Consolas", 16, "bold"), padx=10, pady=2,
                                             highlightbackground=GOLD, highlightthickness=1)
        self.exam_countdown_label.pack(anchor="e", pady=(0, 4))
        self.exam_countdown_label.pack_forget()
        lang_box = tk.Frame(status_box, bg=NAVY)
        self.lang_box_ref = lang_box
        lang_box.pack(anchor="e", pady=(0, 4))
        tk.Label(lang_box, text="語言 / Language", bg=NAVY, fg=GOLD_LIGHT,
                 font=("Microsoft JhengHei", 9)).pack(side="left", padx=(0, 6))
        lang_combo = ttk.Combobox(lang_box, textvariable=self.language_var,
                                  values=("中文", "English"), state="readonly", width=8)
        lang_combo.pack(side="left")
        lang_combo.bind("<<ComboboxSelected>>", self.change_language)
        self.version_badge = tk.Label(status_box, text="  v%s  " % APP_VERSION,
                                      bg=NAVY2, fg=GOLD_LIGHT, font=("Consolas", 10, "bold"))
        self.version_badge.pack(anchor="e")
        self.status_badge = tk.Label(status_box, textvariable=self.status_var,
                                     bg=NAVY, fg="#a7f3d0", font=("Microsoft JhengHei", 10),
                                     wraplength=260, justify="right")
        self.status_badge.pack(anchor="e", pady=(6, 0))

        # ----- 主體：左控制台 : 右結果 = 3 : 7 -----
        main = ttk.Frame(self.root, padding=(14, 12, 14, 14))
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=3)
        main.columnconfigure(1, weight=7)
        main.rowconfigure(0, weight=1)

        left_outer = ttk.Frame(main)
        left_outer.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        left_outer.columnconfigure(0, weight=1)
        left_outer.rowconfigure(0, weight=1)

        left_canvas = tk.Canvas(left_outer, bg=BG, highlightthickness=0, bd=0)
        left_scroll = ttk.Scrollbar(left_outer, orient="vertical", command=left_canvas.yview)
        left_canvas.grid(row=0, column=0, sticky="nsew")
        left_scroll.grid(row=0, column=1, sticky="ns")
        left = ttk.Frame(left_canvas, style="TFrame")
        left_window = left_canvas.create_window((0, 0), window=left, anchor="nw")
        left.bind("<Configure>", lambda e: left_canvas.configure(scrollregion=left_canvas.bbox("all")))
        left_canvas.configure(yscrollcommand=left_scroll.set)
        left_canvas.bind("<MouseWheel>", lambda e: left_canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        # 寬度跟隨左欄（3:7）自動調整
        left_canvas.bind("<Configure>",
                         lambda e: left_canvas.itemconfig(left_window, width=e.width - 18))

        # 固定在底部的動作列
        action = ttk.Frame(left_outer, style="Card.TFrame")
        action.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        sep = tk.Frame(action, bg="#e5e7eb", height=1)
        sep.pack(fill="x", pady=(0, 8))

        right = ttk.Frame(main)
        right.grid(row=0, column=1, sticky="nsew")

        self._build_controls(left, CARD, NAVY, BLUE, MUTED, RED, ORANGE, GREEN, action)
        self._build_results(right, CARD, NAVY, BLUE, TEXT, MUTED, RED, ORANGE, GREEN)

    # ------------------------------------------------------------------
    def _crest_photo(self, subsample=5):
        """載入內嵌的粵華中學正式校徽（透明底 PNG，支援 PyInstaller 單檔）。"""
        if not hasattr(self, "_crest_cache"):
            self._crest_cache = {}
        key = ("crest", subsample)
        if key not in self._crest_cache:
            base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
            path = os.path.join(base, "crest.png")
            try:
                img = tk.PhotoImage(file=path).subsample(subsample, subsample)
            except Exception:
                img = None
            self._crest_cache[key] = img
        return self._crest_cache[key]

    def _card(self, parent, title, CARD, NAVY):
        """學院風卡片：深藍標題列＋金色飾條。"""
        GOLD = "#d4a017"
        frame = ttk.Frame(parent, style="Card.TFrame")
        frame.pack(fill="x", pady=(0, 10))
        bar = tk.Frame(frame, bg=NAVY, height=34)
        bar.pack(fill="x")
        tk.Label(bar, text=title, bg=NAVY, fg="#f5df9e",
                 font=("Microsoft JhengHei", 11, "bold")).pack(side="left", padx=12, pady=7)
        row = tk.Frame(frame, bg=CARD)
        row.pack(fill="both", expand=True)
        tk.Frame(row, bg=GOLD, width=4).pack(side="left", fill="y")
        body = ttk.Frame(row, style="Card.TFrame", padding=(12, 10, 12, 12))
        body.pack(side="left", fill="both", expand=True)
        return body

    def _build_controls(self, parent, CARD, NAVY, BLUE, MUTED, RED, ORANGE, GREEN, action):
        # 1. 提交資料夾（只讀，必須用「選擇資料夾」對話框）
        body = self._card(parent, tr("① 提交資料夾"), CARD, NAVY)
        row = ttk.Frame(body, style="Card.TFrame")
        row.pack(fill="x")
        self.folder_entry = ttk.Entry(row, textvariable=self.folder_var, width=42, state="readonly")
        self.folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(row, text=tr("選擇資料夾"), style="Ghost.TButton",
                   command=self.browse_folder).pack(side="left")
        hint = ttk.Frame(body, style="Card.TFrame")
        hint.pack(fill="x", pady=(5, 0))
        tk.Label(hint, text=tr("（請按「選擇資料夾」挑選，不可直接輸入路徑）"),
                 bg=CARD, fg=MUTED, font=("Microsoft JhengHei", 9)).pack(anchor="w")

        # 2. 機器清單
        body = self._card(parent, tr("② 機器名稱清單（每行一個）"), CARD, NAVY)
        txt_frame = tk.Frame(body, bg=CARD, bd=1, relief="solid", highlightbackground="#d1d5db")
        txt_frame.pack(fill="both", expand=True)
        self.machine_text = tk.Text(txt_frame, height=7, width=46, font=("Consolas", 9),
                                    bg="#fbfcfe", fg="#1f2937", relief="flat", wrap="none",
                                    bd=0, padx=8, pady=6)
        scroll = ttk.Scrollbar(txt_frame, orient="vertical", command=self.machine_text.yview)
        self.machine_text.configure(yscrollcommand=scroll.set)
        self.machine_text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        value = self.machine_text_value.get()
        if value:
            self.machine_text.insert("1.0", value)
        self.machine_text.config(undo=True)

        # 產生器：A-Z 字母 + 數字範圍
        gen_box = ttk.Frame(body, style="Card.TFrame")
        gen_box.pack(fill="x", pady=(8, 0))
        tk.Label(gen_box, text=tr("產生機器名稱："), bg=CARD, fg="#374151",
                 font=("Microsoft JhengHei", 9)).pack(anchor="w", pady=(0, 4))
        gen_row = ttk.Frame(gen_box, style="Card.TFrame")
        gen_row.pack(fill="x")
        self.machine_letter_combo = ttk.Combobox(
            gen_row, textvariable=self.machine_letter_var,
            values=[chr(c) for c in range(ord("A"), ord("Z") + 1)],
            state="readonly", width=3)
        self.machine_letter_combo.pack(side="left")
        tk.Label(gen_row, text=tr("從"), bg=CARD, fg="#374151",
                 font=("Microsoft JhengHei", 9)).pack(side="left", padx=(6, 2))
        ttk.Spinbox(gen_row, from_=0, to=999, width=5,
                    textvariable=self.machine_start_var).pack(side="left")
        tk.Label(gen_row, text=tr("到"), bg=CARD, fg="#374151",
                 font=("Microsoft JhengHei", 9)).pack(side="left", padx=(6, 2))
        ttk.Spinbox(gen_row, from_=0, to=999, width=5,
                    textvariable=self.machine_end_var).pack(side="left")
        ttk.Button(gen_row, text=tr("產生"), style="Ghost.TButton",
                   command=self.generate_machine_names).pack(side="left", padx=(8, 0))

        machine_row = ttk.Frame(body, style="Card.TFrame")
        machine_row.pack(fill="x", pady=(8, 0))
        ttk.Button(machine_row, text=tr("從檔案載入"), style="Ghost.TButton",
                   command=self.load_from_file).pack(side="left")
        tk.Label(machine_row, text=tr("檔名格式：***(機器)_檔案.格式"),
                 bg=CARD, fg=MUTED, font=("Microsoft JhengHei", 9)).pack(side="left", padx=8)

        # 3. 格式檢查
        body = self._card(parent, tr("③ 檔案格式檢查"), CARD, NAVY)
        ttk.Checkbutton(body, text=tr("檢查檔案格式（格式錯誤視為未交）"),
                        variable=self.check_format_var,
                        command=self._toggle_format).pack(anchor="w")
        fmt_row = ttk.Frame(body, style="Card.TFrame")
        fmt_row.pack(fill="x", pady=(8, 0))
        tk.Label(fmt_row, text=tr("允許格式："), bg=CARD, fg="#374151",
                 font=("Microsoft JhengHei", 10)).pack(side="left")
        self.ext_entry = ttk.Entry(fmt_row, textvariable=self.ext_var, width=26, state="normal")
        self.ext_entry.pack(side="left", padx=(4, 8))
        preset_row = ttk.Frame(body, style="Card.TFrame")
        preset_row.pack(fill="x", pady=(8, 0))
        tk.Label(preset_row, text=tr("快速選擇："), bg=CARD, fg=MUTED,
                 font=("Microsoft JhengHei", 9)).pack(side="top", anchor="w")
        preset_btns = ttk.Frame(body, style="Card.TFrame")
        preset_btns.pack(fill="x", pady=(4, 0))
        for i, (label, exts) in enumerate(PRESET_EXTS):
            row = i // 5
            col = i % 5
            ttk.Button(preset_btns, text=tr(label), width=7,
                       command=lambda e=exts: self._apply_preset(e)).grid(row=row, column=col, padx=(0, 4), pady=2, sticky="w")

        # 4. 自動刷新
        body = self._card(parent, tr("④ 自動刷新"), CARD, NAVY)
        auto_row = ttk.Frame(body, style="Card.TFrame")
        auto_row.pack(fill="x")
        ttk.Checkbutton(auto_row, text=tr("自動刷新"), variable=self.auto_var,
                        command=self.toggle_auto_update).pack(side="left")
        ttk.Spinbox(auto_row, from_=1, to=60, width=5, textvariable=self.auto_update_interval,
                    command=self.on_interval_change).pack(side="left", padx=(12, 4))
        tk.Label(auto_row, text=tr("秒"), bg=CARD, fg="#374151",
                 font=("Microsoft JhengHei", 10)).pack(side="left")
        alert_row = ttk.Frame(body, style="Card.TFrame")
        alert_row.pack(fill="x", pady=(10, 0))
        ttk.Checkbutton(alert_row, text=tr("發現無法識別檔案時通知老師"),
                        variable=self.alert_unknown_var).pack(anchor="w")
        self.sound_alert_cb = ttk.Checkbutton(alert_row, text=tr("同時發出提示音"),
                                              variable=self.sound_alert_var)
        self.sound_alert_cb.pack(anchor="w", pady=(4, 0))
        tk.Label(alert_row, text=tr("（無法識別 = 檔名沒有正確的 (機器名稱)_ 格式）"),
                 bg=CARD, fg=MUTED, font=("Microsoft JhengHei", 9)).pack(anchor="w", pady=(4, 0))

        # 5. 考試計時模式
        body = self._card(parent, tr("⑤ 考試計時模式"), CARD, NAVY)
        ttk.Checkbutton(body, text=tr("啟用考試模式"),
                        variable=self.exam_mode_var,
                        command=self.toggle_exam_mode).pack(anchor="w")
        tk.Label(body, text=tr("（考試模式下不會發出無法識別提示音）"),
                 bg=CARD, fg=MUTED, font=("Microsoft JhengHei", 9)).pack(anchor="w", pady=(2, 0))
        exam_row = ttk.Frame(body, style="Card.TFrame")
        exam_row.pack(fill="x", pady=(8, 0))
        tk.Label(exam_row, text=tr("考試時長（分鐘）："), bg=CARD, fg="#374151",
                 font=("Microsoft JhengHei", 10)).pack(side="left")
        ttk.Spinbox(exam_row, from_=1, to=300, width=6,
                    textvariable=self.exam_minutes_var).pack(side="left", padx=(4, 8))
        self.exam_start_btn = ttk.Button(exam_row, text=tr("開始計時"),
                                         style="Ghost.TButton", command=self.start_exam_timer)
        self.exam_start_btn.pack(side="left", padx=(0, 4))
        self.exam_stop_btn = ttk.Button(exam_row, text=tr("停止計時"),
                                        style="Ghost.TButton", command=self.stop_exam_timer,
                                        state="disabled")
        self.exam_stop_btn.pack(side="left")
        rules_row = ttk.Frame(body, style="Card.TFrame")
        rules_row.pack(fill="x", pady=(8, 0))
        ttk.Button(rules_row, text=tr("顯示測考規則"), style="Ghost.TButton",
                   command=self.show_rules_overlay).pack(side="left", padx=(0, 6))
        ttk.Button(rules_row, text=tr("編輯規則"), style="Ghost.TButton",
                   command=self.focus_rules_tab).pack(side="left")

        # 6. 軟體更新
        body = self._card(parent, tr("⑥ 軟件更新"), CARD, NAVY)
        src_row = ttk.Frame(body, style="Card.TFrame")
        src_row.pack(fill="x")
        tk.Label(src_row, text=tr("來源："), bg=CARD, fg="#374151",
                 font=("Microsoft JhengHei", 10)).pack(side="left")
        ttk.Entry(src_row, textvariable=self.update_source_var, width=28).pack(side="left", fill="x", expand=True, padx=(4, 6))
        ttk.Button(src_row, text=tr("檢查更新"), style="Ghost.TButton",
                   command=lambda: self.check_program_update(silent=False)).pack(side="left")
        mode_row = ttk.Frame(body, style="Card.TFrame")
        mode_row.pack(fill="x", pady=(8, 0))
        for text, val in (("GitHub", "github"), (tr("網址"), "url"), (tr("資料夾"), "folder")):
            ttk.Radiobutton(mode_row, text=text, value=val, variable=self.update_mode_var).pack(side="left", padx=(0, 10))
        ttk.Checkbutton(body, text=tr("啟動時自動檢查更新"), variable=self.auto_check_update_var,
                        command=self.toggle_auto_update_setting).pack(anchor="w", pady=(8, 0))
        tk.Label(body, text=tr("GitHub 填法：用戶名/倉庫名"),
                 bg=CARD, fg=MUTED, font=("Microsoft JhengHei", 9)).pack(anchor="w")

        # 動作按鈕（由 _build_ui 傳入，固定在底部）
        btn = ttk.Button(action, text=tr("▶  檢查誰沒交"), style="Primary.TButton", command=self.run_check)
        btn.pack(fill="x", pady=(0, 6))
        btn2 = ttk.Button(action, text=tr("匯出 CSV"), style="Ghost.TButton", command=self.export_results)
        btn3 = ttk.Button(action, text=tr("儲存設定"), style="Ghost.TButton", command=self.save_settings_btn)
        btn2.pack(side="left", fill="x", expand=True, padx=(0, 4))
        btn3.pack(side="left", fill="x", expand=True, padx=(4, 0))

    # ------------------------------------------------------------------
    def _build_results(self, parent, CARD, NAVY, BLUE, TEXT, MUTED, RED, ORANGE, GREEN):
        # 摘要帶（深藍底＋金色分隔，呼應校徽與校旗）
        GOLD = "#d4a017"
        GOLD_LIGHT = "#f5df9e"
        summary = tk.Frame(parent, bg=NAVY)
        summary.pack(fill="x", pady=(0, 12))

        cards = [
            (tr("應提交"), "expected", "white"),
            (tr("已提交"), "submitted", "#86efac"),
            (tr("未提交"), "missing", "#fca5a5"),
            (tr("格式錯誤"), "wrong", "#fcd34d"),
            (tr("提交率"), "rate", "#fde68a"),
        ]
        for i, (label, key, color) in enumerate(cards):
            if i:
                tk.Frame(summary, bg=GOLD, width=1).pack(side="left", fill="y", pady=10)
            box = tk.Frame(summary, bg=NAVY)
            box.pack(side="left", fill="x", expand=True)
            tk.Label(box, text=label, bg=NAVY, fg=GOLD_LIGHT,
                     font=("Microsoft JhengHei", 10)).pack(pady=(10, 0))
            tk.Label(box, textvariable=self.count_vars[key], bg=NAVY, fg=color,
                     font=("Consolas", 22, "bold")).pack(pady=(2, 10))

        # 分頁
        self.notebook = ttk.Notebook(parent)
        self.notebook.pack(fill="both", expand=True)

        # 統計報告（第一頁）
        report_frame = ttk.Frame(self.notebook)
        self.notebook.add(report_frame, text=tr("  統計報告  "))
        self.report_text = ScrolledText(report_frame, font=("Consolas", 10),
                                        bg="#fbfcfe", fg="#1f2937", relief="flat",
                                        padx=12, pady=10, wrap="word")
        self.report_text.pack(fill="both", expand=True)
        self.report_text.tag_configure("title", font=("Consolas", 14, "bold"), foreground=NAVY)
        self.report_text.tag_configure("section", font=("Consolas", 11, "bold"), foreground=BLUE)
        self.report_text.tag_configure("ok", foreground=GREEN)
        self.report_text.tag_configure("warn", foreground=ORANGE)
        self.report_text.tag_configure("bad", foreground=RED)
        self.report_text.tag_configure("dim", foreground=MUTED)
        self.report_text.configure(state="disabled")

        # 未提交
        tab1 = ttk.Frame(self.notebook)
        self.notebook.add(tab1, text=tr("  未提交  "))
        self.ns_tree = self._make_tree(
            tab1,
            [("idx", "#", 52, "center"), ("name", tr("未提交的機器名稱"), 220, "w"),
             ("reason", tr("原因 / 交錯的檔案"), 560, "w")],
            {"bad": RED, "warn": ORANGE},
        )

        # 格式錯誤
        tab2 = ttk.Frame(self.notebook)
        self.notebook.add(tab2, text=tr("  格式錯誤  "))
        self.wf_tree = self._make_tree(
            tab2,
            [("name", tr("機器名稱"), 180, "w"), ("count", tr("錯誤檔數"), 90, "center"),
             ("files", tr("交錯格式的檔案"), 540, "w")],
            {"warn": ORANGE},
        )

        # 已提交
        tab3 = ttk.Frame(self.notebook)
        self.notebook.add(tab3, text=tr("  已提交  "))
        self.s_tree = self._make_tree(
            tab3,
            [("name", tr("機器名稱"), 160, "w"), ("count", tr("檔案數"), 80, "center"),
             ("files", tr("已提交的檔案"), 620, "w")],
            {"ok": GREEN},
        )

        # 測考規則（老師可自行設定）
        rules_tab = ttk.Frame(self.notebook)
        self.notebook.add(rules_tab, text=tr("  測考規則  "))
        rules_bar = ttk.Frame(rules_tab, style="Card.TFrame", padding=(12, 8, 12, 4))
        rules_bar.pack(fill="x")
        tk.Label(rules_bar, text=tr("測考規則"), bg=CARD, fg=NAVY,
                 font=("Microsoft JhengHei", 12, "bold")).pack(side="left")
        ttk.Button(rules_bar, text=tr("投屏顯示規則"), style="Ghost.TButton",
                   command=self.show_rules_overlay).pack(side="right", padx=(6, 0))
        ttk.Button(rules_bar, text=tr("恢復預設規則"), style="Ghost.TButton",
                   command=self.restore_default_rules).pack(side="right", padx=(6, 0))
        ttk.Button(rules_bar, text=tr("儲存規則"), style="Ghost.TButton",
                   command=self.save_exam_rules).pack(side="right", padx=(6, 0))
        tk.Label(rules_bar,
                 text=tr("每行一條規則，可直接修改；按「儲存規則」或「儲存設定」保存。"),
                 bg=CARD, fg=MUTED, font=("Microsoft JhengHei", 9)).pack(side="left", padx=(14, 0))
        self.rules_text = ScrolledText(rules_tab, font=("Microsoft JhengHei", 12),
                                       bg="#fbfcfe", fg="#1f2937", relief="flat",
                                       padx=14, pady=12, wrap="word")
        self.rules_text.pack(fill="both", expand=True)
        self.rules_text.insert("1.0", self.exam_rules.get(get_lang(), DEFAULT_EXAM_RULES_ZH))

    def _make_tree(self, parent, columns, tags):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings", height=18)
        vs = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hs = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        for key, text, width, anchor in columns:
            tree.heading(key, text=text, anchor=anchor)
            tree.column(key, width=width, anchor=anchor, stretch=(key == columns[-1][0]))
        for name, color in tags.items():
            tree.tag_configure(name, foreground=color)
        return tree

    # ------------------------------------------------------------------
    # 事件
    # ------------------------------------------------------------------
    def _toggle_format(self):
        state = "normal" if self.check_format_var.get() else "disabled"
        self.ext_entry.configure(state=state)

    def toggle_auto_update_setting(self):
        self.settings["auto_check_update"] = bool(self.auto_check_update_var.get())

    def change_language(self, event=None):
        """切換介面語言並即時重建介面。"""
        old_lang = get_lang()
        try:
            self.exam_rules[old_lang] = self.rules_text.get("1.0", "end").strip()
        except Exception:
            pass
        if self.rules_overlay is not None:
            try:
                self.rules_overlay.destroy()
            except Exception:
                pass
            self.rules_overlay = None
        lang = "en" if self.language_var.get() == "English" else "zh"
        set_lang(lang)
        self.settings["language"] = lang
        save_settings(self.settings)
        # 保存目前狀態
        last = self.last_result
        machines = self.machine_text.get("1.0", "end").strip()
        folder = self.folder_var.get().strip()
        allowed_text = self.ext_var.get()
        check_fmt = bool(self.check_format_var.get())
        was_auto = self.auto_running
        # 考試計時狀態：切換語言時保留剩餘時間
        exam_was_running = self.exam_running
        exam_remaining = (self.exam_end_time - datetime.now()).total_seconds() if exam_was_running and self.exam_end_time else None
        if self.exam_timer:
            try:
                self.root.after_cancel(self.exam_timer)
            except Exception:
                pass
            self.exam_timer = None
        if was_auto:
            self.stop_auto_update()
        # 銷毀所有子控件並重建
        for w in self.root.winfo_children():
            w.destroy()
        self.root.title("%s · %s  v%s" % (SCHOOL_NAME[get_lang()], tr(APP_NAME), APP_VERSION))
        self._build_ui()
        # 還原資料
        self.folder_var.set(folder)
        self.ext_var.set(allowed_text)
        self.check_format_var.set(check_fmt)
        if machines:
            self.machine_text.insert("1.0", machines)
        self._toggle_format()
        self.toggle_exam_mode()  # 重建後重新套用考試模式（停用提示音 checkbox）
        if exam_was_running and exam_remaining is not None:
            self.exam_running = True
            self.exam_end_time = datetime.now() + timedelta(seconds=exam_remaining)
            self.exam_countdown_label.pack(anchor="e", before=getattr(self, "lang_box_ref", None), pady=(0, 4))
            self.exam_start_btn.configure(state="disabled")
            self.exam_stop_btn.configure(state="normal")
            self._exam_tick()
        if last:
            self.last_result = last
            self._update_trees(last)
            self._update_report(last, [m.strip() for m in machines.splitlines() if m.strip()],
                                parse_exts(allowed_text) if check_fmt else [])
        self.status_var.set(tr("就緒"))
        if was_auto:
            self.auto_var.set(True)
            self.start_auto_update()

    # ---- 機器名稱產生器 ----
    def generate_machine_names(self):
        """依 A-Z 字母 + 數字範圍產生機器清單（寫入文字框，可再手動修改）。"""
        letter = (self.machine_letter_var.get() or "A").strip().upper()[:1]
        try:
            start = int(self.machine_start_var.get())
            end = int(self.machine_end_var.get())
        except (ValueError, tk.TclError):
            messagebox.showwarning(tr("警告"), tr("起始數字不能大於結束數字。"))
            return
        if start > end:
            messagebox.showwarning(tr("警告"), tr("起始數字不能大於結束數字。"))
            return
        width = max(2, len(str(end)))
        names = ["%s%s" % (letter, str(i).zfill(width)) for i in range(start, end + 1)]
        names_text = "\n".join(names)
        self.machine_text.delete("1.0", "end")
        self.machine_text.insert("1.0", names_text)
        self.machine_text_value.set(names_text)
        self.status_var.set(tr("已產生 %d 個機器名稱：%s ~ %s") % (len(names), names[0], names[-1]))

    # ---- 考試計時模式 ----
    def toggle_exam_mode(self):
        """考試模式：停用提示音（強制靜音），關閉時復原。"""
        if self.exam_mode_var.get():
            self.sound_alert_var.set(False)
            try:
                self.sound_alert_cb.configure(state="disabled")
            except Exception:
                pass
            self.status_var.set(tr("考試模式已開啟（提示音已停用）"))
        else:
            self.stop_exam_timer()
            try:
                self.sound_alert_cb.configure(state="normal")
            except Exception:
                pass
            self.status_var.set(tr("考試模式已關閉"))

    def start_exam_timer(self):
        if not self.exam_mode_var.get():
            messagebox.showwarning(tr("警告"), tr("請先啟用考試模式。"))
            return
        try:
            minutes = int(self.exam_minutes_var.get())
        except (ValueError, tk.TclError):
            minutes = 60
        minutes = max(1, min(300, minutes))
        self.exam_minutes_var.set(minutes)
        self.exam_end_time = datetime.now() + timedelta(minutes=minutes)
        self.exam_running = True
        self.exam_countdown_label.pack(anchor="e", before=getattr(self, "lang_box_ref", None), pady=(0, 4))
        self.exam_start_btn.configure(state="disabled")
        self.exam_stop_btn.configure(state="normal")
        self.status_var.set(tr("考試已開始：%d 分鐘") % minutes)
        self._exam_tick()

    def stop_exam_timer(self):
        self.exam_running = False
        self.exam_end_time = None
        if self.exam_timer:
            try:
                self.root.after_cancel(self.exam_timer)
            except Exception:
                pass
            self.exam_timer = None
        self.exam_countdown_var.set("")
        try:
            self.exam_countdown_label.pack_forget()
            self.exam_start_btn.configure(state="normal")
            self.exam_stop_btn.configure(state="disabled")
        except Exception:
            pass
        self.status_var.set(tr("考試計時已停止"))

    def _exam_tick(self):
        if not self.exam_running or self.exam_end_time is None:
            return
        remaining = (self.exam_end_time - datetime.now()).total_seconds()
        if remaining <= 0:
            self.exam_countdown_var.set("00:00")
            self.exam_running = False
            if self.exam_timer:
                try:
                    self.root.after_cancel(self.exam_timer)
                except Exception:
                    pass
                self.exam_timer = None
            try:
                self.exam_start_btn.configure(state="normal")
                self.exam_stop_btn.configure(state="disabled")
            except Exception:
                pass
            messagebox.showinfo(tr("考試計時"), tr("考試時間結束！"))
            return
        mins = int(remaining // 60)
        secs = int(remaining % 60)
        self.exam_countdown_var.set("%02d:%02d" % (mins, secs))
        self.exam_timer = self.root.after(500, self._exam_tick)

    # ---- 測考規則（老師自行設定） ----
    def _current_rules_text(self):
        try:
            return self.rules_text.get("1.0", "end").strip()
        except Exception:
            return ""

    def _collect_rules(self):
        """讀取目前規則分頁，每行一條，並存入對應語言。"""
        lines = [ln.strip() for ln in self._current_rules_text().splitlines() if ln.strip()]
        self.exam_rules[get_lang()] = "\n".join(lines)
        return lines

    def _rules_key(self):
        return "exam_rules_en" if get_lang() == "en" else "exam_rules_zh"

    def save_exam_rules(self):
        lines = self._collect_rules()
        if not lines:
            messagebox.showwarning(tr("警告"), tr("規則為空，請至少輸入一條規則。"))
            return
        self.settings[self._rules_key()] = "\n".join(lines)
        save_settings(self.settings)
        self.status_var.set(tr("規則已儲存"))

    def restore_default_rules(self):
        default = DEFAULT_EXAM_RULES_EN if get_lang() == "en" else DEFAULT_EXAM_RULES_ZH
        self.exam_rules[get_lang()] = default
        self.rules_text.delete("1.0", "end")
        self.rules_text.insert("1.0", default)
        self.settings[self._rules_key()] = default
        save_settings(self.settings)
        self.status_var.set(tr("已恢復預設測考規則"))

    def focus_rules_tab(self):
        """切到「測考規則」分頁並聚焦文字框。"""
        for i in range(self.notebook.index("end")):
            if tr("測考規則") in self.notebook.tab(i, "text"):
                self.notebook.select(i)
                break
        self.rules_text.focus_set()

    def show_rules_overlay(self):
        """獨立全視窗顯示測考規則，方便投屏給學生看。"""
        lines = self._collect_rules()
        if not lines:
            messagebox.showwarning(tr("警告"), tr("規則為空，請至少輸入一條規則。"))
            return
        self._close_rules_overlay()
        NAVY = "#14315b"
        GOLD = "#d4a017"
        GOLD_LIGHT = "#f5df9e"
        RED = "#b22222"
        lang = get_lang()
        win = tk.Toplevel(self.root)
        self.rules_overlay = win
        win.title(tr("測考規則（投屏）") + "  ·  " + SCHOOL_NAME[lang])
        win.configure(bg=NAVY)
        try:
            win.state("zoomed")
        except Exception:
            win.geometry("1100x760")
        win.transient(self.root)

        tk.Frame(win, bg=RED, height=5).pack(fill="x", side="top")
        tk.Frame(win, bg=GOLD, height=3).pack(fill="x", side="top")

        top = tk.Frame(win, bg=NAVY)
        top.pack(fill="x", padx=(36, 24), pady=(22, 10))
        tk.Label(top, image=self._crest_photo(5), bg=NAVY, bd=0).pack(side="left", padx=(0, 14))
        brand = tk.Frame(top, bg=NAVY)
        brand.pack(side="left")
        tk.Label(brand, text=SCHOOL_NAME[lang], bg=NAVY, fg="white",
                 font=("Microsoft JhengHei", 18, "bold")).pack(anchor="w")
        tk.Label(brand, text=SCHOOL_MOTTO[lang], bg=NAVY, fg=GOLD_LIGHT,
                 font=("Microsoft JhengHei", 9)).pack(anchor="w", pady=(2, 0))
        tk.Label(top, text=tr("測考規則"), bg=NAVY, fg=GOLD_LIGHT,
                 font=("Microsoft JhengHei", 26, "bold")).pack(side="left", padx=(40, 0))
        ttk.Button(top, text=tr("關閉"), style="Ghost.TButton",
                   command=self._close_rules_overlay).pack(side="right")

        footer = tk.Frame(win, bg=NAVY)
        footer.pack(fill="x", side="bottom", padx=36, pady=(0, 12))
        tk.Label(footer, text=SCHOOL_MOTTO[lang], bg=NAVY, fg=GOLD_LIGHT,
                 font=("Microsoft JhengHei", 10)).pack(side="right")

        body = tk.Frame(win, bg="#f7f4ec")
        body.pack(fill="both", expand=True, padx=36, pady=(0, 10))
        box = ScrolledText(body, font=("Microsoft JhengHei", 20),
                           bg="white", fg="#1f2937", relief="flat",
                           padx=28, pady=24, wrap="word")
        box.pack(fill="both", expand=True)
        box.tag_configure("num", foreground=RED, font=("Microsoft JhengHei", 20, "bold"))
        box.tag_configure("rule", foreground=NAVY, spacing3=16)
        for idx, rule in enumerate(lines, 1):
            box.insert("end", "%d.  " % idx, "num")
            box.insert("end", rule + "\n", "rule")
        box.configure(state="disabled")
        win.bind("<Escape>", lambda e: self._close_rules_overlay())
        win.protocol("WM_DELETE_WINDOW", self._close_rules_overlay)

    def _close_rules_overlay(self, event=None):
        if self.rules_overlay is not None:
            try:
                self.rules_overlay.destroy()
            except Exception:
                pass
            self.rules_overlay = None

    def _apply_preset(self, exts):
        self.ext_var.set(exts)
        self.check_format_var.set(True)
        self._toggle_format()

    def toggle_auto_update(self):
        if self.auto_var.get():
            self.start_auto_update()
        else:
            self.stop_auto_update()

    def start_auto_update(self):
        if not self.folder_var.get().strip() or not os.path.isdir(self.folder_var.get().strip()):
            messagebox.showwarning(tr("警告"), tr("請先設定有效的提交資料夾路徑。"))
            self.auto_var.set(False)
            return
        if not self.machine_text.get("1.0", "end").strip():
            messagebox.showwarning(tr("警告"), tr("請先輸入機器名稱清單。"))
            self.auto_var.set(False)
            return
        self.auto_running = True
        self.status_var.set(tr("自動刷新已開啟（每 %d 秒）") % self.auto_update_interval.get())
        self.run_check(silent=True)
        self._schedule_next_update()

    def stop_auto_update(self):
        self.auto_running = False
        if self.auto_timer:
            try:
                self.root.after_cancel(self.auto_timer)
            except Exception:
                pass
            self.auto_timer = None
        self.status_var.set(tr("自動刷新已關閉"))

    def on_interval_change(self):
        if self.auto_running:
            self.status_var.set(tr("自動刷新已開啟（每 %d 秒）") % self.auto_update_interval.get())

    def _schedule_next_update(self):
        if not self.auto_running:
            return
        ms = max(1, self.auto_update_interval.get()) * 1000
        self.auto_timer = self.root.after(ms, self._auto_update_tick)

    def _auto_update_tick(self):
        if not self.auto_running:
            return
        sig = get_folder_signature(self.folder_var.get().strip())
        if sig != self.last_signature:
            self.last_signature = sig
            self.run_check(silent=True)
            self.status_var.set(tr("自動刷新已開啟（每 %d 秒） — %s 已更新") % (
                self.auto_update_interval.get(), datetime.now().strftime("%H:%M:%S")))
        self._schedule_next_update()

    def browse_folder(self):
        folder = filedialog.askdirectory(title=tr("選擇提交資料夾"), initialdir=self.folder_var.get() or None)
        if folder:
            self.folder_var.set(folder)
            self.last_signature = None

    def load_from_file(self):
        path = filedialog.askopenfilename(
            title=tr("選擇機器名稱清單檔案"),
            filetypes=((tr("文字檔"), "*.txt"), (tr("CSV 檔"), "*.csv"), (tr("所有檔案"), "*.*")),
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
                content = f.read()
            self.machine_text.delete("1.0", "end")
            self.machine_text.insert("1.0", content)
            self.status_var.set(tr("已載入: ") + os.path.basename(path))
        except Exception as e:
            messagebox.showerror(tr("錯誤"), "無法讀取檔案:\n" + str(e))

    # ------------------------------------------------------------------
    def _alert_sound_path(self):
        """取得內建提示音檔的路徑（支援 PyInstaller 單檔模式）。"""
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        return os.path.join(base, "alert.mp3")

    def _play_alert_sound(self):
        """播放內建 mp3 提示音（Windows MCI，不需額外套件）。考試模式一律靜音。"""
        if self.exam_mode_var.get():
            return
        path = self._alert_sound_path()
        if not os.path.isfile(path):
            return
        try:
            import ctypes
            alias = "mythware_alert"
            mci = ctypes.windll.winmm.mciSendStringW
            # 若上一次還在播放，先關閉再重新開啟，確保每次都響
            mci("close %s" % alias, None, 0, None)
            ret = mci('open "%s" type mpegvideo alias %s' % (path, alias), None, 0, None)
            if ret == 0:
                mci("play %s" % alias, None, 0, None)
                return
        except Exception:
            pass
        # 後備：系統提示音
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except Exception:
            pass

    def _notify_unknown(self, unknown_files):
        """通知老師檢查無法識別的檔案，可選提示音。考試模式不發出提示音。"""
        if self.sound_alert_var.get() and not self.exam_mode_var.get():
            self._play_alert_sound()
        sample = "\n".join("  • " + f for f in unknown_files[:12])
        more = tr("\n  … 還有 %d 個") % (len(unknown_files) - 12) if len(unknown_files) > 12 else ""
        msg = tr("發現 %d 個檔案無法識別機器名稱，可能檔名格式不正確：\n\n%s%s\n\n") % (
            len(unknown_files), sample, more)
        msg += tr("正確格式：***(機器名稱)_檔案名稱.格式\n")
        msg += tr("例：**(A01)_作業.docx\n\n")
        msg += tr("請在「統計報告」分頁查看完整清單。")
        messagebox.showwarning(tr("請老師檢查：無法識別的檔案"), msg)

    def run_check(self, silent=False):
        if self.busy:
            return
        folder = self.folder_var.get().strip()
        if not folder:
            if not silent:
                messagebox.showwarning(tr("警告"), tr("請設定提交資料夾路徑。"))
            return
        if not os.path.isdir(folder):
            if not silent:
                messagebox.showwarning(tr("警告"), "資料夾不存在:\n" + folder)
            return
        machines = [m.strip() for m in self.machine_text.get("1.0", "end").splitlines() if m.strip()]
        if not machines:
            if not silent:
                messagebox.showwarning(tr("警告"), tr("請輸入機器名稱清單。"))
            return
        allowed = parse_exts(self.ext_var.get()) if self.check_format_var.get() else []
        if self.check_format_var.get() and not allowed:
            if not silent:
                messagebox.showwarning(tr("警告"), tr("已啟用格式檢查，但未設定允許的格式。"))
            return

        self.busy = True
        if not silent:
            self.status_var.set(tr("正在檢查..."))
        self.root.update_idletasks()
        try:
            result = scan_folder(folder, machines, self.ext_var.get() if self.check_format_var.get() else "")
            self.last_result = result
            self.last_signature = get_folder_signature(folder)
            self._update_trees(result)
            self._update_report(result, machines, allowed)
            submitted = len(result["submitted"])
            missing_names = result["not_submitted"]
            missing = len(missing_names)
            wrong = len(result["wrong_only"])
            self.status_var.set(tr("完成: %d 已交, %d 未交 (其中 %d 個格式錯誤) — 共 %d 台") % (
                submitted, missing, wrong, len(machines)))
            # banner 顯示未交機器名稱
            if missing_names:
                self.banner_var.set(", ".join(missing_names))
                self.banner_label.configure(fg="#fecaca")
            else:
                self.banner_var.set(tr("全部已交 ✓"))
                self.banner_label.configure(fg="#a7f3d0")
            # 無法識別檔案：通知老師檢查
            if self.alert_unknown_var.get() and result["unknown_files"]:
                self._notify_unknown(result["unknown_files"])
        except Exception as e:
            self.status_var.set(tr("檢查失敗: ") + str(e))
        finally:
            self.busy = False

    def _update_trees(self, result):
        for tree in (self.ns_tree, self.wf_tree, self.s_tree):
            for item in tree.get_children():
                tree.delete(item)

        wrong_map = {k: list(v) for k, v in result["wrong_format"].items()}
        for idx, name in enumerate(result["not_submitted"], 1):
            files = wrong_map.get(name, [])
            if files:
                reason = tr("格式錯誤 → ") + ", ".join(files)
                tag = "warn"
            else:
                reason = tr("沒有提交任何檔案")
                tag = "bad"
            self.ns_tree.insert("", "end", values=(idx, name, reason), tags=(tag,))

        for name in sorted(wrong_map):
            files = wrong_map[name]
            self.wf_tree.insert("", "end", values=(name, len(files), ", ".join(files)), tags=("warn",))

        for name in sorted(result["submitted"]):
            files = result["submitted"][name]
            self.s_tree.insert("", "end", values=(name, len(files), ", ".join(files)), tags=("ok",))

        for tree in (self.ns_tree, self.wf_tree, self.s_tree):
            for item in tree.get_children():
                tree.item(item, open=False)

    def _update_report(self, result, expected, allowed):
        submitted = len(result["submitted"])
        missing = len(result["not_submitted"])
        wrong = len(result["wrong_only"])
        total = max(1, len(expected))
        rate = submitted / total * 100

        self.count_vars["expected"].set(str(len(expected)))
        self.count_vars["submitted"].set(str(submitted))
        self.count_vars["missing"].set(str(missing))
        self.count_vars["wrong"].set(str(wrong))
        self.count_vars["rate"].set("%.1f%%" % rate)

        lines = []
        lines.append(("title", tr("  極域提交檢查報告")))
        lines.append(("dim", "  " + "=" * 58))
        lines.append(("dim", tr("  時間: ") + datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        lines.append(("dim", tr("  資料夾: ") + self.folder_var.get().strip()))
        lines.append(("dim", tr("  格式要求: ") + (", ".join(allowed) if allowed else tr("不檢查格式"))))
        lines.append(("", ""))
        lines.append(("section", tr("  【統計摘要】")))
        lines.append(("dim", "  " + "-" * 58))
        lines.append(("", tr("  應提交機器數: %d") % len(expected)))
        lines.append(("ok", tr("  已提交（格式正確）: %d") % submitted))
        lines.append(("bad", tr("  未提交: %d") % missing))
        lines.append(("warn", tr("    其中格式錯誤: %d") % wrong))
        lines.append(("section", tr("  提交率: %.1f%%") % rate))
        lines.append(("", ""))
        lines.append(("dim", "  " + "-" * 58))
        if not result["not_submitted"]:
            lines.append(("ok", tr("  全部已提交！（格式皆正確）")))
        else:
            lines.append(("section", tr("  未提交的機器:")))
            wrong_map = {k: list(v) for k, v in result["wrong_format"].items()}
            for name in result["not_submitted"]:
                files = wrong_map.get(name, [])
                if files:
                    lines.append(("warn", tr("    %s   ← 格式錯誤: %s") % (name, ", ".join(files))))
                else:
                    lines.append(("bad", "    " + name))
        if result["wrong_format"]:
            lines.append(("", ""))
            lines.append(("section", tr("  格式錯誤的檔案明細:")))
            for name in sorted(result["wrong_format"]):
                files = result["wrong_format"][name]
                lines.append(("warn", "    %s: %s" % (name, ", ".join(files))))
                lines.append(("dim", tr("      (副檔名 %s)") % ", ".join(sorted(set(get_file_ext(f) for f in files)))))
        if result["unknown_files"]:
            lines.append(("", ""))
            lines.append(("dim", tr("  無法識別機器名稱的檔案 (%d 個):") % len(result["unknown_files"])))
            for fn in result["unknown_files"]:
                lines.append(("dim", "    " + fn))

        self.report_text.configure(state="normal")
        self.report_text.delete("1.0", "end")
        for tag, text in lines:
            if text:
                self.report_text.insert("end", text + "\n", tag if tag else None)
            else:
                self.report_text.insert("end", "\n")
        self.report_text.configure(state="disabled")

    def export_results(self):
        if not self.last_result:
            messagebox.showwarning(tr("警告"), tr("請先執行檢查。"))
            return
        path = filedialog.asksaveasfilename(
            title=tr("匯出結果"),
            defaultextension=".csv",
            filetypes=((tr("CSV 檔"), "*.csv"), (tr("所有檔案"), "*.*")),
            initialfile="report_%s.csv" % datetime.now().strftime("%Y%m%d_%H%M%S"),
        )
        if not path:
            return
        try:
            wrong_map = {k: list(v) for k, v in self.last_result["wrong_format"].items()}
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow([tr("機器名稱"), tr("狀態"), tr("檔案數"), tr("已提交檔案"), tr("備註")])
                for name in sorted(set(
                    list(self.last_result["submitted"]) +
                    list(self.last_result["not_submitted"]) +
                    list(wrong_map)
                )):
                    if name in self.last_result["submitted"]:
                        files = self.last_result["submitted"][name]
                        w.writerow([name, tr("已交"), len(files), "; ".join(files), ""])
                    elif name in wrong_map:
                        files = wrong_map[name]
                        note = tr("格式錯誤: ") + "; ".join(files)
                        w.writerow([name, tr("未交"), 0, "", note])
                    else:
                        w.writerow([name, tr("未交"), 0, "", tr("沒有提交任何檔案")])
            self.status_var.set(tr("已匯出: ") + os.path.basename(path))
            messagebox.showinfo(tr("成功"), "已匯出到:\n" + path)
        except Exception as e:
            messagebox.showerror(tr("錯誤"), "匯出失敗:\n" + str(e))

    def save_settings_btn(self):
        machines = self.machine_text.get("1.0", "end").strip()
        data = {
            "folder": self.folder_var.get().strip(),
            "machines": machines,
            "check_format": bool(self.check_format_var.get()),
            "allowed_exts": self.ext_var.get().strip(),
            "update_source": self.update_source_var.get().strip(),
            "update_mode": self.update_mode_var.get(),
            "auto_check_update": bool(self.auto_check_update_var.get()),
            "alert_unknown": bool(self.alert_unknown_var.get()),
            "sound_alert": bool(self.sound_alert_var.get()),
            "language": "en" if get_lang() == "en" else "zh",
            "exam_mode": bool(self.exam_mode_var.get()),
            "exam_minutes": int(self.exam_minutes_var.get()),
            "machine_letter": self.machine_letter_var.get(),
            "machine_range_start": int(self.machine_start_var.get()),
            "machine_range_end": int(self.machine_end_var.get()),
            "exam_rules_zh": self.exam_rules.get("zh", DEFAULT_EXAM_RULES_ZH),
            "exam_rules_en": self.exam_rules.get("en", DEFAULT_EXAM_RULES_EN),
        }
        self._collect_rules()
        data[self._rules_key()] = "\n".join(self.exam_rules[get_lang()].splitlines())
        if save_settings(data):
            self.settings = data
            self.status_var.set(tr("設定已儲存"))
            messagebox.showinfo(tr("成功"), tr("設定已儲存。"))
        else:
            messagebox.showerror(tr("錯誤"), tr("無法儲存設定。"))

    # ------------------------------------------------------------------
    # 更新
    # ------------------------------------------------------------------
    def _ask_startup_update(self):
        """啟動時檢查更新；發現新版本才詢問是否更新（可選「否」略過）。"""
        if self.busy:
            return
        source = self.update_source_var.get().strip()
        info = resolve_update_source(source, self.update_mode_var.get())
        if not info:
            return

        def worker():
            try:
                version, exe_url = fetch_remote_version(info)
                self.root.after(0, lambda: self._startup_update_result(version, exe_url, info))
            except Exception:
                pass  # 啟動檢查失敗不打擾用家

        threading.Thread(target=worker, daemon=True).start()

    def _startup_update_result(self, version, exe_url, info):
        if not is_newer(version, APP_VERSION):
            self.status_var.set(tr("已是最新版本 v%s") % APP_VERSION)
            return
        self.update_info = info
        self.remote_version = version
        self.status_var.set(tr("發現新版本 ") + version)
        if messagebox.askyesno(
            tr("發現新版本"),
            tr("目前版本 v%s，發現新版本 %s。\n\n是否現在更新至最新版？\n（選「否」可稍後在「軟件更新」中手動更新）")
            % (APP_VERSION, version),
        ):
            self._do_update(exe_url)

    def check_program_update(self, silent=False):
        if self.busy:
            return
        source = self.update_source_var.get().strip()
        if not source:
            if not silent:
                messagebox.showwarning(tr("警告"),
                    tr("尚未設定更新來源。\n\nGitHub：填 用戶名/倉庫名\n網址：填 version.txt 的完整網址\n資料夾：選擇內含 version.txt 與 exe 的資料夾"))
            return
        info = resolve_update_source(source, self.update_mode_var.get())
        if not info:
            if not silent:
                messagebox.showwarning(tr("警告"), tr("更新來源格式不正確。"))
            return
        if info["kind"] == "folder" and not os.path.isdir(info["base"]):
            if not silent:
                messagebox.showwarning(tr("警告"), "更新資料夾不存在:\n" + info["base"])
            return
        self.update_info = info
        if not silent:
            self.status_var.set(tr("正在檢查更新..."))
        self.busy = True

        def worker():
            try:
                version, url = fetch_remote_version(info)
                self.root.after(0, lambda: self._update_result(version, url, silent))
            except Exception as e:
                self.root.after(0, lambda m=str(e): self._update_failed(m))
            finally:
                self.root.after(0, lambda: setattr(self, "busy", False))

        threading.Thread(target=worker, daemon=True).start()

    def _update_result(self, version, exe_url, silent):
        if is_newer(version, APP_VERSION):
            self.remote_version = version
            self.status_var.set(tr("發現新版本 ") + version)
            if messagebox.askyesno(tr("發現新版本"),
                tr("發現新版本 %s（目前 v%s）。\n\n是否立即下載並更新？（更新後程式會自動重新啟動）") % (version, APP_VERSION)):
                self._do_update(exe_url)
        elif not silent:
            messagebox.showinfo(tr("檢查更新"), tr("目前已是最新版本 v%s。（遠端版本: %s）") % (APP_VERSION, version))

    def _do_update(self, exe_url=None):
        if not self.update_info:
            return
        self.status_var.set(tr("正在下載新版本..."))
        self.busy = True

        def worker():
            try:
                info = dict(self.update_info)
                if exe_url and info["kind"] == "github":
                    tmp = os.path.join(tempfile.gettempdir(),
                                       "MSC_update_%s.exe" % datetime.now().strftime("%H%M%S"))
                    req = urllib.request.Request(exe_url, headers=github_headers())
                    ctx = build_ssl_context()
                    proxies = get_system_proxy()
                    opener = build_opener(ctx, proxies)
                    with opener.open(req, timeout=180) as resp, open(tmp, "wb") as f:
                        while True:
                            chunk = resp.read(100000)
                            if not chunk:
                                break
                            f.write(chunk)
                    new_exe, ver = tmp, getattr(self, "remote_version", "")
                else:
                    new_exe, ver = prepare_update(info)
                self.root.after(0, lambda: self._finish_update(new_exe, ver))
            except Exception as e:
                self.root.after(0, lambda m=str(e): self._update_failed(m))
            finally:
                self.root.after(0, lambda: setattr(self, "busy", False))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_update(self, new_exe, ver):
        self.status_var.set(tr("更新完成"))
        if apply_update(new_exe):
            messagebox.showinfo(tr("更新完成"), tr("已更新至 %s，程式將重新啟動。") % ver)
        else:
            messagebox.showinfo(tr("更新已下載"),
                tr("新版本已下載到:\n%s\n\n（腳本模式下不會自動替換）") % new_exe)

    def _update_failed(self, msg):
        self.status_var.set(tr("更新失敗: ") + msg[:40])
        messagebox.showerror(tr("更新失敗"), msg)

    def on_close(self):
        self.auto_running = False
        self.exam_running = False
        self._close_rules_overlay()
        if self.auto_timer:
            try:
                self.root.after_cancel(self.auto_timer)
            except Exception:
                pass
        if self.exam_timer:
            try:
                self.root.after_cancel(self.exam_timer)
            except Exception:
                pass
        self.root.destroy()


def main():
    root = tk.Tk()
    app = SubmissionCheckerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
