# -*- coding: utf-8 -*-
import ctypes
import hashlib
import json
import locale
import os
import subprocess
import sys
import threading
import time
import tkinter as tk
import tempfile
import webbrowser
import winsound
from ctypes import wintypes
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from tkinter import filedialog, messagebox
from urllib.parse import urlparse

from PIL import Image, ImageTk
import win32com.client
import win32con
import win32gui
import win32ui

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:
    DND_FILES = None
    TkinterDnD = None


APP_NAME = "App Netblocker"
RULE_PREFIX = "AppNetBlocker"
CONTROL_PORT = 18888
def app_base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = app_base_dir()
STATE_FILE = os.path.join(BASE_DIR, "blocked_apps_v3.json")
EXTENSION_DIR = os.path.join(BASE_DIR, "browser_extension")
APP_ICON = os.path.join(BASE_DIR, "app_netblocker.ico")
WM_DROPFILES = 0x0233
GWL_WNDPROC = -4
LRESULT = ctypes.c_ssize_t


TEXT = {
    "ready": "就绪。拖入应用或点击添加应用开始。",
    "title": "应用断网器 V3",
    "subtitle": "阻止指定应用访问网络，可随时恢复",
    "drop": "拖入应用图标、快捷方式或 .exe 文件",
    "drop_hint": "松开后自动阻止该应用联网",
    "drop_hover": "松开即可添加",
    "drop_active": "松开即可阻断联网",
    "manual_choose": "手动选择应用",
    "choose": "添加应用",
    "unblock": "恢复选中",
    "unblock_all": "恢复全部联网",
    "browser_on": "阻断 Chrome / Edge 联网",
    "browser_off": "恢复 Chrome / Edge 联网",
    "open_ext": "打开扩展目录",
    "siren": "播放警报声",
    "voice": "播放语音提示",
    "need_admin": "需要管理员权限才能添加或删除 Windows 防火墙规则。",
}

LANGUAGES = {
    "auto": "跟随系统",
    "zh_cn": "简体中文",
    "zh_tw": "繁體中文",
    "en": "English",
    "ja": "日本語",
    "ko": "한국어",
}

I18N = {
    "zh_cn": {
        "title": "App Netblocker",
        "subtitle": "阻止指定应用访问网络，可随时恢复",
        "ready": "就绪。拖入应用或点击添加应用开始。",
        "idle": "空闲",
        "blocked_badge": "已阻断 {count} 个应用",
        "idle_detail": "当前未阻断任何应用",
        "blocked_detail": "已阻断 {count} 个应用联网",
        "browser_status": "浏览器阻断：{browser}    扩展状态：{extension}",
        "browser_none": "未启用",
        "ext_connected": "已连接",
        "ext_open": "已打开扩展页面",
        "ext_read": "扩展读取：http://127.0.0.1:{port}/status",
        "drop": "拖入应用图标、快捷方式或 .exe 文件",
        "drop_hint": "松开后自动阻止该应用联网",
        "drop_hover": "松开即可添加",
        "drop_active": "松开即可阻断联网",
        "choose": "添加应用",
        "restore_selected": "恢复选中",
        "restore_all": "恢复全部联网",
        "browser_title": "浏览器扩展",
        "browser_desc": "用于辅助控制 Chrome / Edge 的联网状态",
        "browser_on": "阻断 Chrome / Edge 联网",
        "browser_off": "恢复 Chrome / Edge 联网",
        "open_ext": "打开扩展目录",
        "settings": "设置",
        "languages": "Languages",
        "options": "选项",
        "force_close": "阻断后关闭进程",
        "siren": "播放警报声",
        "voice": "播放语音提示",
        "display_mode": "拖入窗口排列方式",
        "list_view": "列表视图",
        "icon_view": "图标横排视图",
        "status_col": "状态",
        "app_col": "应用名称",
        "path_col": "路径",
        "action_col": "操作",
        "blocked": "已阻断",
        "exe_count": "{count} 个 exe",
        "restore": "恢复",
        "empty_title": "暂无已阻断应用",
        "empty_desc": "拖入应用或点击“添加应用”开始",
        "icon_stats": "当前已阻断 {apps} 个应用，共 {exes} 个 exe",
        "tooltip": "应用名称：{name}\n完整路径：{path}\n当前状态：已阻断 {count} 个 exe",
        "no_apps_title": "当前没有已阻断的应用",
        "no_apps_desc": "无需恢复联网",
        "not_selected": "未选择应用",
        "not_selected_desc": "请先在列表或图标视图中选择一个应用",
        "add_ok": "添加应用成功",
        "add_ok_desc": "已阻断 {name} 联网",
        "restore_ok": "恢复成功",
        "restore_ok_desc": "已恢复 {name} 联网",
        "restore_all_ok": "恢复全部成功",
        "restore_all_ok_desc": "已恢复全部应用联网",
        "invalid_file": "无法添加该文件",
        "invalid_file_desc": "仅支持 .exe、快捷方式或应用图标",
        "network_fault": "{name} 网络故障",
        "voice_fault": "网络故障 网络故障",
        "desktop_shortcut": "创建桌面快捷方式",
        "shortcut_ok": "已创建桌面快捷方式",
        "shortcut_fail": "创建桌面快捷方式失败",
    },
    "zh_tw": {
        "title": "App Netblocker",
        "subtitle": "阻止指定應用程式存取網路，可隨時恢復",
        "ready": "就緒。拖入應用程式或點擊新增應用開始。",
        "idle": "閒置",
        "blocked_badge": "已阻斷 {count} 個應用",
        "idle_detail": "目前未阻斷任何應用",
        "blocked_detail": "已阻斷 {count} 個應用聯網",
        "browser_status": "瀏覽器阻斷：{browser}    擴充狀態：{extension}",
        "browser_none": "未啟用",
        "ext_connected": "已連線",
        "ext_open": "已開啟擴充頁面",
        "ext_read": "擴充讀取：http://127.0.0.1:{port}/status",
        "drop": "拖入應用圖示、捷徑或 .exe 檔案",
        "drop_hint": "放開後自動阻止該應用聯網",
        "drop_hover": "放開即可新增",
        "drop_active": "放開即可阻斷聯網",
        "choose": "新增應用",
        "restore_selected": "恢復選取",
        "restore_all": "恢復全部聯網",
        "browser_title": "瀏覽器擴充",
        "browser_desc": "用於輔助控制 Chrome / Edge 的聯網狀態",
        "browser_on": "阻斷 Chrome / Edge 聯網",
        "browser_off": "恢復 Chrome / Edge 聯網",
        "open_ext": "開啟擴充目錄",
        "settings": "設定",
        "languages": "Languages",
        "options": "選項",
        "force_close": "阻斷後關閉程序",
        "siren": "播放警報聲",
        "voice": "播放語音提示",
        "display_mode": "拖入視窗排列方式",
        "list_view": "列表視圖",
        "icon_view": "圖示橫排視圖",
        "status_col": "狀態",
        "app_col": "應用名稱",
        "path_col": "路徑",
        "action_col": "操作",
        "blocked": "已阻斷",
        "exe_count": "{count} 個 exe",
        "restore": "恢復",
        "empty_title": "暫無已阻斷應用",
        "empty_desc": "拖入應用或點擊「新增應用」開始",
        "icon_stats": "目前已阻斷 {apps} 個應用，共 {exes} 個 exe",
        "tooltip": "應用名稱：{name}\n完整路徑：{path}\n目前狀態：已阻斷 {count} 個 exe",
        "no_apps_title": "目前沒有已阻斷的應用",
        "no_apps_desc": "無需恢復聯網",
        "not_selected": "未選擇應用",
        "not_selected_desc": "請先在列表或圖示視圖中選擇一個應用",
        "add_ok": "新增應用成功",
        "add_ok_desc": "已阻斷 {name} 聯網",
        "restore_ok": "恢復成功",
        "restore_ok_desc": "已恢復 {name} 聯網",
        "restore_all_ok": "恢復全部成功",
        "restore_all_ok_desc": "已恢復全部應用聯網",
        "invalid_file": "無法新增該檔案",
        "invalid_file_desc": "僅支援 .exe、捷徑或應用圖示",
        "network_fault": "{name} 網路故障",
        "voice_fault": "網路故障 網路故障",
        "desktop_shortcut": "建立桌面捷徑",
        "shortcut_ok": "已建立桌面捷徑",
        "shortcut_fail": "建立桌面捷徑失敗",
    },
}

I18N["en"] = {
    "title": "App Netblocker",
    "subtitle": "Block selected apps from network access and restore anytime",
    "ready": "Ready. Drop an app or click Add App to begin.",
    "idle": "Idle",
    "blocked_badge": "{count} apps blocked",
    "idle_detail": "No apps are currently blocked",
    "blocked_detail": "{count} apps are blocked from network access",
    "browser_status": "Browser block: {browser}    Extension: {extension}",
    "browser_none": "Off",
    "ext_connected": "Connected",
    "ext_open": "Extension page opened",
    "ext_read": "Extension reads: http://127.0.0.1:{port}/status",
    "drop": "Drop an app icon, shortcut, or .exe file",
    "drop_hint": "Release to block this app automatically",
    "drop_hover": "Release to add",
    "drop_active": "Release to block network access",
    "choose": "Add App",
    "restore_selected": "Restore Selected",
    "restore_all": "Restore All Network",
    "browser_title": "Browser Extension",
    "browser_desc": "Helps control Chrome / Edge network status",
    "browser_on": "Block Chrome / Edge Network",
    "browser_off": "Restore Chrome / Edge Network",
    "open_ext": "Open Extension Folder",
    "settings": "Settings",
    "languages": "Languages",
    "options": "Options",
    "force_close": "Close process after blocking",
    "siren": "Play alarm sound",
    "voice": "Play voice prompt",
    "display_mode": "Drop window layout",
    "list_view": "List View",
    "icon_view": "Icon Row View",
    "status_col": "Status",
    "app_col": "App Name",
    "path_col": "Path",
    "action_col": "Action",
    "blocked": "Blocked",
    "exe_count": "{count} exe",
    "restore": "Restore",
    "empty_title": "No blocked apps",
    "empty_desc": "Drop an app or click Add App to begin",
    "icon_stats": "{apps} apps blocked, {exes} exe total",
    "tooltip": "App: {name}\nFull path: {path}\nStatus: blocked {count} exe",
    "no_apps_title": "No blocked apps",
    "no_apps_desc": "No network restore needed",
    "not_selected": "No app selected",
    "not_selected_desc": "Select an app in list or icon view first",
    "add_ok": "App added",
    "add_ok_desc": "Blocked network access for {name}",
    "restore_ok": "Restored",
    "restore_ok_desc": "Restored network access for {name}",
    "restore_all_ok": "All restored",
    "restore_all_ok_desc": "Restored network access for all apps",
    "invalid_file": "Cannot add this file",
    "invalid_file_desc": "Only .exe, shortcuts, or app icons are supported",
    "network_fault": "{name} Network Fault",
    "voice_fault": "Network fault. Network fault.",
    "desktop_shortcut": "Create Desktop Shortcut",
    "shortcut_ok": "Desktop shortcut created",
    "shortcut_fail": "Failed to create desktop shortcut",
}

I18N["ja"] = I18N["en"].copy()
I18N["ja"].update({
    "subtitle": "指定したアプリのネットワーク接続を遮断し、いつでも復元できます",
    "ready": "準備完了。アプリをドロップするか、アプリ追加をクリックしてください。",
    "idle": "待機中",
    "blocked_badge": "{count} 個のアプリを遮断中",
    "idle_detail": "現在遮断中のアプリはありません",
    "choose": "アプリ追加",
    "restore_selected": "選択を復元",
    "restore_all": "すべて復元",
    "settings": "設定",
    "languages": "Languages",
    "list_view": "リスト表示",
    "icon_view": "アイコン横並び",
    "network_fault": "{name} ネットワーク障害",
    "voice_fault": "ネットワーク障害。ネットワーク障害。",
    "desktop_shortcut": "デスクトップショートカットを作成",
    "shortcut_ok": "デスクトップショートカットを作成しました",
    "shortcut_fail": "ショートカットの作成に失敗しました",
})

I18N["ko"] = I18N["en"].copy()
I18N["ko"].update({
    "subtitle": "지정한 앱의 네트워크 접근을 차단하고 언제든 복원합니다",
    "ready": "준비됨. 앱을 끌어오거나 앱 추가를 클릭하세요.",
    "idle": "대기",
    "blocked_badge": "{count}개 앱 차단됨",
    "idle_detail": "현재 차단된 앱이 없습니다",
    "choose": "앱 추가",
    "restore_selected": "선택 복원",
    "restore_all": "전체 네트워크 복원",
    "settings": "설정",
    "languages": "Languages",
    "list_view": "목록 보기",
    "icon_view": "아이콘 가로 보기",
    "network_fault": "{name} 네트워크 오류",
    "voice_fault": "네트워크 오류. 네트워크 오류.",
    "desktop_shortcut": "바탕화면 바로가기 만들기",
    "shortcut_ok": "바탕화면 바로가기를 만들었습니다",
    "shortcut_fail": "바로가기 만들기 실패",
})


BROWSER_EXE_NAMES = ("chrome.exe", "msedge.exe")
BROWSER_COMMON_PATHS = (
    r"%ProgramFiles%\Google\Chrome\Application\chrome.exe",
    r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe",
    r"%LocalAppData%\Google\Chrome\Application\chrome.exe",
    r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe",
    r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe",
    r"%LocalAppData%\Microsoft\Edge\Application\msedge.exe",
)


def is_admin():
    try:
        return ctypes.windll.shell32.IsUserAnAdmin()
    except Exception:
        return False


def relaunch_as_admin():
    if getattr(sys, "frozen", False):
        executable = sys.executable
        params = " ".join(f'"{arg}"' for arg in sys.argv[1:])
    else:
        executable = sys.executable
        script = os.path.abspath(sys.argv[0])
        params = " ".join([f'"{script}"'] + [f'"{arg}"' for arg in sys.argv[1:]])
    return ctypes.windll.shell32.ShellExecuteW(None, "runas", executable, params, None, 1) > 32


class ShellExecuteInfo(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("fMask", ctypes.c_ulong),
        ("hwnd", wintypes.HWND),
        ("lpVerb", wintypes.LPCWSTR),
        ("lpFile", wintypes.LPCWSTR),
        ("lpParameters", wintypes.LPCWSTR),
        ("lpDirectory", wintypes.LPCWSTR),
        ("nShow", ctypes.c_int),
        ("hInstApp", wintypes.HINSTANCE),
        ("lpIDList", ctypes.c_void_p),
        ("lpClass", wintypes.LPCWSTR),
        ("hkeyClass", wintypes.HKEY),
        ("dwHotKey", wintypes.DWORD),
        ("hIconOrMonitor", wintypes.HANDLE),
        ("hProcess", wintypes.HANDLE),
    ]


def run_elevated_helper(args):
    result_file = os.path.join(tempfile.gettempdir(), f"app_net_blocker_{time.time_ns()}.json")
    helper_args = list(args) + ["--result-file", result_file]
    if getattr(sys, "frozen", False):
        executable = sys.executable
        params = subprocess.list2cmdline(helper_args)
    else:
        executable = sys.executable
        script = os.path.abspath(sys.argv[0])
        params = subprocess.list2cmdline([script] + helper_args)

    info = ShellExecuteInfo()
    info.cbSize = ctypes.sizeof(ShellExecuteInfo)
    info.fMask = 0x00000040
    info.hwnd = None
    info.lpVerb = "runas"
    info.lpFile = executable
    info.lpParameters = params
    info.lpDirectory = BASE_DIR
    info.nShow = 0

    if not ctypes.windll.shell32.ShellExecuteExW(ctypes.byref(info)):
        raise RuntimeError("管理员权限请求被取消或失败。")

    ctypes.windll.kernel32.WaitForSingleObject(info.hProcess, 120000)
    exit_code = wintypes.DWORD()
    ctypes.windll.kernel32.GetExitCodeProcess(info.hProcess, ctypes.byref(exit_code))
    ctypes.windll.kernel32.CloseHandle(info.hProcess)

    if os.path.exists(result_file):
        with open(result_file, "r", encoding="utf-8") as handle:
            result = json.load(handle)
        try:
            os.remove(result_file)
        except OSError:
            pass
        if not result.get("ok"):
            raise RuntimeError(result.get("error") or "管理员助手执行失败。")
        return result
    if exit_code.value != 0:
        raise RuntimeError(f"管理员助手退出码：{exit_code.value}")
    return {"ok": True}


def write_helper_result(result_file, ok, error=None):
    if not result_file:
        return
    with open(result_file, "w", encoding="utf-8") as handle:
        json.dump({"ok": ok, "error": error}, handle, ensure_ascii=False)


def firewall_add(path):
    if is_admin():
        add_firewall_block(path)
    else:
        run_elevated_helper(["--add-block", path])


def firewall_remove(path):
    if is_admin():
        remove_firewall_block(path)
    else:
        run_elevated_helper(["--remove-block", path])


def firewall_add_many(paths):
    paths = list(dict.fromkeys(paths))
    if is_admin():
        for path in paths:
            add_firewall_block(path)
    else:
        run_elevated_helper(["--add-many", *paths])


def firewall_remove_many(paths):
    paths = list(dict.fromkeys(paths))
    if is_admin():
        for path in paths:
            remove_firewall_block(path)
    else:
        run_elevated_helper(["--remove-many", *paths])


def discover_related_exes(path):
    path = os.path.abspath(path)
    root = os.path.dirname(path)
    related = [path]
    try:
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [
                name
                for name in dirnames
                if name.lower() not in {"cache", "logs", "log", "temp", "tmp", "uninstall"}
            ]
            for filename in filenames:
                if filename.lower().endswith(".exe"):
                    related.append(os.path.abspath(os.path.join(dirpath, filename)))
            if len(related) > 120:
                break
    except Exception:
        pass

    unique = []
    seen = set()
    for candidate in related:
        key = os.path.normcase(candidate)
        if key not in seen and os.path.exists(candidate):
            seen.add(key)
            unique.append(candidate)
    return unique


def running_processes_by_path():
    command = (
        "Get-CimInstance Win32_Process | "
        "Where-Object { $_.ExecutablePath } | "
        "Select-Object ProcessId,ExecutablePath | ConvertTo-Json -Compress"
    )
    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", command],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        creationflags=subprocess.CREATE_NO_WINDOW,
    )
    if result.returncode != 0 or not result.stdout.strip():
        return []
    try:
        data = json.loads(result.stdout)
        if isinstance(data, dict):
            data = [data]
        return [
            {"pid": int(item["ProcessId"]), "path": os.path.abspath(item["ExecutablePath"])}
            for item in data
            if item.get("ProcessId") and item.get("ExecutablePath")
        ]
    except Exception:
        return []


def terminate_running_paths(paths):
    wanted = {os.path.normcase(os.path.abspath(path)) for path in paths}
    current_pid = os.getpid()
    killed = []
    for process in running_processes_by_path():
        if process["pid"] == current_pid:
            continue
        if os.path.normcase(process["path"]) in wanted:
            subprocess.run(
                ["taskkill", "/PID", str(process["pid"]), "/T", "/F"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
            killed.append(process["path"])
    return killed


def load_state():
    default = {
        "siren": True,
        "voice": True,
        "force_close": True,
        "browser_fault": False,
        "browser_paths": [],
        "apps": [],
        "view_mode": "icons",
        "language": "auto",
    }
    if not os.path.exists(STATE_FILE):
        return default
    try:
        with open(STATE_FILE, "r", encoding="utf-8") as handle:
            state = json.load(handle)
        for key, value in default.items():
            state.setdefault(key, value)
        return state
    except Exception:
        return default


def save_state(state):
    with open(STATE_FILE, "w", encoding="utf-8") as handle:
        json.dump(state, handle, ensure_ascii=False, indent=2)


def app_hash(path):
    return hashlib.sha1(os.path.normcase(os.path.abspath(path)).encode("utf-8")).hexdigest()[:12]


def rule_names(path):
    digest = app_hash(path)
    return f"{RULE_PREFIX} OUT {digest}", f"{RULE_PREFIX} IN {digest}"


def run_hidden(args):
    return subprocess.run(
        args,
        capture_output=True,
        text=True,
        encoding="gbk",
        errors="replace",
        creationflags=subprocess.CREATE_NO_WINDOW,
    )


def delete_rule(name):
    run_hidden(["netsh", "advfirewall", "firewall", "delete", "rule", f"name={name}"])


def add_firewall_block(path):
    out_rule, in_rule = rule_names(path)
    delete_rule(out_rule)
    delete_rule(in_rule)
    for name, direction in ((out_rule, "out"), (in_rule, "in")):
        result = run_hidden(
            [
                "netsh",
                "advfirewall",
                "firewall",
                "add",
                "rule",
                f"name={name}",
                f"dir={direction}",
                "action=block",
                f"program={path}",
                "enable=yes",
                "profile=any",
            ]
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip() or result.stdout.strip() or f"添加防火墙规则失败：{name}")


def remove_firewall_block(path):
    for name in rule_names(path):
        delete_rule(name)


def resolve_shortcut(path):
    shell = win32com.client.Dispatch("WScript.Shell")
    shortcut = shell.CreateShortcut(path)
    return os.path.abspath(shortcut.TargetPath) if shortcut.TargetPath else path


def normalize_target(path):
    path = path.strip().strip('"')
    if path.startswith("{") and path.endswith("}"):
        path = path[1:-1]
    path = os.path.abspath(os.path.expandvars(path))
    if path.lower().endswith(".lnk"):
        path = resolve_shortcut(path)
    if not path.lower().endswith(".exe"):
        raise ValueError("请拖入 .exe 程序，或指向 .exe 的快捷方式。")
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    return path


def discover_browser_paths():
    paths = []
    for raw_path in BROWSER_COMMON_PATHS:
        path = os.path.abspath(os.path.expandvars(raw_path))
        if os.path.exists(path):
            paths.append(path)

    for exe_name in BROWSER_EXE_NAMES:
        result = run_hidden(["where", exe_name])
        if result.returncode == 0:
            for line in result.stdout.splitlines():
                path = line.strip().strip('"')
                if path.lower().endswith(".exe") and os.path.exists(path):
                    paths.append(os.path.abspath(path))

    shortcut_roots = [
        os.path.join(os.environ.get("ProgramData", ""), "Microsoft", "Windows", "Start Menu", "Programs"),
        os.path.join(os.environ.get("AppData", ""), "Microsoft", "Windows", "Start Menu", "Programs"),
        os.path.join(os.environ.get("Public", ""), "Desktop"),
        os.path.join(os.environ.get("UserProfile", ""), "Desktop"),
    ]
    for root in shortcut_roots:
        if not root or not os.path.isdir(root):
            continue
        for dirpath, _, filenames in os.walk(root):
            for filename in filenames:
                if not filename.lower().endswith(".lnk"):
                    continue
                if "chrome" not in filename.lower() and "edge" not in filename.lower():
                    continue
                try:
                    target = resolve_shortcut(os.path.join(dirpath, filename))
                    if os.path.basename(target).lower() in BROWSER_EXE_NAMES and os.path.exists(target):
                        paths.append(os.path.abspath(target))
                except Exception:
                    pass

    unique = []
    seen = set()
    for path in paths:
        key = os.path.normcase(os.path.abspath(path))
        if key not in seen:
            seen.add(key)
            unique.append(os.path.abspath(path))
    return unique


def load_exe_icon(path, size=32):
    try:
        large_icons, small_icons = win32gui.ExtractIconEx(path, 0)
        icons = small_icons or large_icons
        if not icons:
            return None
        hicon = icons[0]
        screen_dc = win32gui.GetDC(0)
        dc = win32ui.CreateDCFromHandle(screen_dc)
        mem_dc = dc.CreateCompatibleDC()
        bitmap = win32ui.CreateBitmap()
        bitmap.CreateCompatibleBitmap(dc, size, size)
        mem_dc.SelectObject(bitmap)
        mem_dc.FillSolidRect((0, 0, size, size), win32api_rgb(23, 25, 34))
        win32gui.DrawIconEx(mem_dc.GetHandleOutput(), 0, 0, hicon, size, size, 0, None, win32con.DI_NORMAL)
        info = bitmap.GetInfo()
        bits = bitmap.GetBitmapBits(True)
        image = Image.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]), bits, "raw", "BGRX", 0, 1)
        photo = ImageTk.PhotoImage(image)
        mem_dc.DeleteDC()
        dc.DeleteDC()
        win32gui.ReleaseDC(0, screen_dc)
        for icon in large_icons + small_icons:
            try:
                win32gui.DestroyIcon(icon)
            except Exception:
                pass
        return photo
    except Exception:
        return None


def win32api_rgb(r, g, b):
    return r | (g << 8) | (b << 16)


def list_running_process_names():
    result = run_hidden(["tasklist", "/FO", "CSV", "/NH"])
    names = set()
    for line in result.stdout.splitlines():
        line = line.strip()
        if line.startswith('"'):
            end = line.find('","')
            if end > 1:
                names.add(line[1:end].lower())
    return names


class ControlHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        return

    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path != "/status":
            self.send_error(404)
            return
        state = self.server.app_state
        body = json.dumps(
            {
                "enabled": bool(state.get("browser_fault")),
                "siren": bool(state.get("siren")),
                "voice": bool(state.get("voice")),
                "ts": time.time(),
            },
            ensure_ascii=False,
        ).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


class LocalControlServer:
    def __init__(self, state):
        self.state = state
        self.server = None
        self.thread = None

    def start(self):
        try:
            self.server = ThreadingHTTPServer(("127.0.0.1", CONTROL_PORT), ControlHandler)
            self.server.app_state = self.state
            self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
            self.thread.start()
            return True
        except OSError:
            return False

    def stop(self):
        if self.server:
            self.server.shutdown()
            self.server.server_close()
            self.server = None


class DropSupport:
    def __init__(self, root, callback):
        self.root = root
        self.callback = callback
        self.hooks = {}
        self._install()

    def _install(self):
        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32
        user32.CallWindowProcW.restype = LRESULT
        user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]

        WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)

        if ctypes.sizeof(ctypes.c_void_p) == 8:
            set_window_long = user32.SetWindowLongPtrW
        else:
            set_window_long = user32.SetWindowLongW
        set_window_long.restype = ctypes.c_void_p
        set_window_long.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]

        self.root.update_idletasks()

        def install_widget(widget):
            try:
                hwnd = widget.winfo_id()
            except tk.TclError:
                return
            if hwnd and hwnd not in self.hooks:
                shell32.DragAcceptFiles(wintypes.HWND(hwnd), True)

                def wndproc(hwnd_value, msg, wparam, lparam, hooked_hwnd=hwnd):
                    if msg == WM_DROPFILES:
                        paths = self._extract_drop_paths(wparam)
                        if paths:
                            self.root.after(0, lambda: self.callback(paths))
                        return 0
                    old_proc = self.hooks.get(hooked_hwnd, {}).get("old_proc")
                    return user32.CallWindowProcW(old_proc, hwnd_value, msg, wparam, lparam)

                new_proc = WNDPROC(wndproc)
                old_proc = set_window_long(wintypes.HWND(hwnd), GWL_WNDPROC, ctypes.cast(new_proc, ctypes.c_void_p))
                self.hooks[hwnd] = {"old_proc": old_proc, "new_proc": new_proc}

            for child in widget.winfo_children():
                install_widget(child)

        install_widget(self.root)

    def _extract_drop_paths(self, hdrop):
        shell32 = ctypes.windll.shell32
        count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
        paths = []
        for index in range(count):
            length = shell32.DragQueryFileW(hdrop, index, None, 0)
            buffer = ctypes.create_unicode_buffer(length + 1)
            shell32.DragQueryFileW(hdrop, index, buffer, length + 1)
            paths.append(buffer.value)
        shell32.DragFinish(hdrop)
        return paths


class AppNetBlocker:
    def __init__(self):
        self.state = load_state()
        self.root = TkinterDnD.Tk() if TkinterDnD else tk.Tk()
        self.root.withdraw()
        self.root.title(APP_NAME)
        self.root.overrideredirect(True)
        if os.path.exists(APP_ICON):
            try:
                self.root.iconbitmap(APP_ICON)
            except tk.TclError:
                pass
        self.root.geometry("900x720")
        self.root.minsize(820, 640)
        self.root.configure(bg="#0f1117")
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.last_alert = {}

        self.siren_var = tk.BooleanVar(value=bool(self.state.get("siren", True)))
        self.voice_var = tk.BooleanVar(value=bool(self.state.get("voice", True)))
        self.force_close_var = tk.BooleanVar(value=bool(self.state.get("force_close", True)))
        self.browser_var = tk.BooleanVar(value=bool(self.state.get("browser_fault", False)))
        self.status = tk.StringVar(value=TEXT["ready"])
        self.block_status = tk.StringVar(value="空闲")
        self.status_detail = tk.StringVar(value="当前未阻断任何应用")
        self.browser_status = tk.StringVar(value="")
        self.drop_hint_var = tk.StringVar(value=TEXT["drop_hint"])
        self.view_mode_var = tk.StringVar(value=self.state.get("view_mode", "list"))
        self.language_var = tk.StringVar(value=self.state.get("language", "auto"))
        self.status.set(self.t("ready"))
        self.block_status.set(self.t("idle"))
        self.status_detail.set(self.t("idle_detail"))
        self.drop_hint_var.set(self.t("drop_hint"))
        self.toast_window = None
        self.tooltip_window = None
        self.pulse_step = 0
        self.pulse_job = None
        self.drag_offset = (0, 0)

        self.control_server = LocalControlServer(self.state)
        if not self.control_server.start():
            self.status.set(f"本机控制端口 {CONTROL_PORT} 被占用，浏览器扩展可能无法联动。")

        self._build_ui()
        self.drop_support = DropSupport(self.root, self.handle_drop)
        self.install_tkinterdnd()
        self.refresh_list()
        self.monitor_running_apps()
        self.root.deiconify()

    def _build_ui(self):
        self.root.option_add("*Font", ("Microsoft YaHei", 10))

        self.title_bar = tk.Frame(self.root, bg="#0f1117", height=42)
        self.title_bar.pack(fill=tk.X)
        self.title_bar.pack_propagate(False)
        self.window_title_label = tk.Label(
            self.title_bar,
            text="App Netblocker",
            font=("Segoe UI", 11, "bold"),
            fg="#f5f5f5",
            bg="#0f1117",
        )
        self.window_title_label.pack(side=tk.LEFT, padx=(18, 0))
        self.close_button = tk.Button(
            self.title_bar,
            text="×",
            command=self.on_close,
            font=("Segoe UI", 13, "bold"),
            bg="#0f1117",
            fg="#a1a1aa",
            activebackground="#3b1f24",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            bd=0,
            width=4,
            cursor="hand2",
        )
        self.close_button.pack(side=tk.RIGHT, fill=tk.Y)
        self.min_button = tk.Button(
            self.title_bar,
            text="—",
            command=self.minimize_window,
            font=("Segoe UI", 12, "bold"),
            bg="#0f1117",
            fg="#a1a1aa",
            activebackground="#20242f",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            bd=0,
            width=4,
            cursor="hand2",
        )
        self.min_button.pack(side=tk.RIGHT, fill=tk.Y)
        for widget in (self.title_bar, self.window_title_label):
            widget.bind("<ButtonPress-1>", self.start_window_drag)
            widget.bind("<B1-Motion>", self.drag_window)

        shell = tk.Frame(self.root, bg="#0f1117")
        shell.pack(fill=tk.BOTH, expand=True, padx=24, pady=(0, 22))

        self.status_card = self._card(shell, padx=22, pady=18)
        self.status_card.pack(fill=tk.X, pady=(0, 14))
        self._enable_card_hover(self.status_card)
        status_grid = tk.Frame(self.status_card, bg="#181b24")
        status_grid.pack(fill=tk.X)
        status_grid.grid_columnconfigure(0, weight=1)
        self.main_title_label = tk.Label(
            status_grid,
            text=self.t("title"),
            font=("Microsoft YaHei", 23, "bold"),
            fg="#ffffff",
            bg="#181b24",
            anchor="w",
        )
        self.main_title_label.grid(row=0, column=0, sticky="w")
        self.status_badge = tk.Label(
            status_grid,
            textvariable=self.block_status,
            font=("Microsoft YaHei", 10, "bold"),
            fg="#111318",
            bg="#facc15",
            padx=14,
            pady=5,
            anchor="e",
        )
        self.status_badge.grid(row=0, column=1, sticky="e", padx=(16, 0))
        self.subtitle_label = tk.Label(
            self.status_card,
            text=self.t("subtitle"),
            font=("Microsoft YaHei", 11),
            fg="#a1a1aa",
            bg="#181b24",
            anchor="w",
        )
        self.subtitle_label.pack(fill=tk.X, pady=(8, 0))
        tk.Label(
            self.status_card,
            textvariable=self.status_detail,
            font=("Microsoft YaHei", 10, "bold"),
            fg="#f5f5f5",
            bg="#181b24",
            anchor="w",
        ).pack(fill=tk.X, pady=(12, 0))

        browser_meta = tk.Frame(self.status_card, bg="#181b24")
        browser_meta.pack(fill=tk.X, pady=(10, 0))
        tk.Label(
            browser_meta,
            textvariable=self.browser_status,
            font=("Microsoft YaHei", 9),
            fg="#a1a1aa",
            bg="#181b24",
            anchor="w",
        ).pack(side=tk.LEFT)
        tk.Label(
            browser_meta,
            text=self.t("ext_read", port=CONTROL_PORT),
            font=("Microsoft YaHei", 9),
            fg="#71717a",
            bg="#181b24",
            anchor="e",
        ).pack(side=tk.RIGHT)
        tk.Label(
            self.status_card,
            textvariable=self.status,
            font=("Microsoft YaHei", 9),
            fg="#71717a",
            bg="#181b24",
            anchor="w",
        ).pack(fill=tk.X, pady=(8, 0))

        main_grid = tk.Frame(shell, bg="#0f1117")
        main_grid.pack(fill=tk.X, pady=(0, 14))
        main_grid.grid_columnconfigure(0, weight=1, uniform="main")
        main_grid.grid_columnconfigure(1, weight=1, uniform="main")

        self.drop_frame = self._card(main_grid, padx=20, pady=18)
        self.drop_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self._enable_card_hover(self.drop_frame)
        self._enable_pulse(self.drop_frame, strength=1.0)
        drop_icon = tk.Label(self.drop_frame, text="+", font=("Segoe UI", 28, "bold"), fg="#facc15", bg="#181b24")
        drop_icon.pack(anchor="w")
        tk.Label(
            self.drop_frame,
            text=self.t("drop"),
            font=("Microsoft YaHei", 15, "bold"),
            fg="#ffffff",
            bg="#181b24",
            anchor="w",
        ).pack(fill=tk.X)
        self.drop_hint_label = tk.Label(
            self.drop_frame,
            textvariable=self.drop_hint_var,
            font=("Microsoft YaHei", 10),
            fg="#a1a1aa",
            bg="#181b24",
            anchor="w",
        )
        self.drop_hint_label.pack(fill=tk.X, pady=(8, 0))
        self.drop_frame.bind("<Enter>", lambda _event: self._set_drop_hover(True))
        self.drop_frame.bind("<Leave>", lambda _event: self._set_drop_hover(False))

        browser_box = self._card(main_grid, padx=20, pady=18)
        browser_box.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        self._enable_card_hover(browser_box)
        self._enable_pulse(browser_box, strength=0.55)
        tk.Label(
            browser_box,
            text=self.t("browser_title"),
            font=("Microsoft YaHei", 15, "bold"),
            fg="#ffffff",
            bg="#181b24",
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            browser_box,
            text=self.t("browser_desc"),
            font=("Microsoft YaHei", 10),
            fg="#a1a1aa",
            bg="#181b24",
            anchor="w",
        ).pack(fill=tk.X, pady=(8, 14))
        browser_actions = tk.Frame(browser_box, bg="#181b24")
        browser_actions.pack(fill=tk.X)
        self.browser_button_pulse = tk.Frame(browser_actions, bg="#303544", padx=2, pady=2)
        self.browser_button_pulse.pack(side=tk.LEFT)
        self._enable_pulse(self.browser_button_pulse, strength=1.0, mode="bg")
        self.browser_button = self._secondary_button(self.browser_button_pulse, self._browser_button_text(), self.toggle_browser_fault)
        self.browser_button.pack()
        self.open_ext_button = self._secondary_button(browser_actions, self.t("open_ext"), self.open_extension_dir)
        self.open_ext_button.pack(side=tk.LEFT, padx=(10, 0))
        tk.Label(
            browser_box,
            text=self.t("ext_read", port=CONTROL_PORT),
            font=("Microsoft YaHei", 9),
            fg="#71717a",
            bg="#181b24",
            anchor="w",
        ).pack(fill=tk.X, pady=(14, 0))

        controls = tk.Frame(shell, bg="#0f1117")
        controls.pack(fill=tk.X, pady=(0, 14))
        self.add_button = self._button(controls, self.t("choose"), self.choose_file)
        self.add_button.pack(side=tk.LEFT)
        self.restore_selected_button = self._secondary_button(controls, self.t("restore_selected"), self.unblock_selected)
        self.restore_selected_button.pack(side=tk.LEFT, padx=(10, 0))
        self.restore_all_button = self._danger_button(controls, self.t("restore_all"), self.unblock_all)
        self.restore_all_button.pack(side=tk.LEFT, padx=(10, 0))
        self.language_button = self._secondary_button(controls, self.t("languages"), self.show_language_menu)
        self.language_button.pack(side=tk.RIGHT)
        self.settings_button = self._secondary_button(controls, self.t("settings"), self.open_settings)
        self.settings_button.pack(side=tk.RIGHT, padx=(0, 10))

        self.list_card = self._card(shell, padx=0, pady=0)
        self.list_card.pack(fill=tk.BOTH, expand=True, pady=(0, 14))
        self._enable_card_hover(self.list_card)
        self.list_header = tk.Frame(self.list_card, bg="#20242f", padx=16, pady=10)
        self.list_header.pack(fill=tk.X)
        for column, (label, width, weight) in enumerate(
            [(self.t("status_col"), 12, 0), (self.t("app_col"), 20, 1), (self.t("path_col"), 44, 3), (self.t("action_col"), 12, 0)]
        ):
            self.list_header.grid_columnconfigure(column, weight=weight, minsize=width * 7)
            tk.Label(
                self.list_header,
                text=label,
                font=("Microsoft YaHei", 9, "bold"),
                fg="#a1a1aa",
                bg="#20242f",
                anchor="w",
            ).grid(row=0, column=column, sticky="ew", padx=(0, 12))

        self.card_frame = tk.Frame(self.list_card, bg="#181b24", padx=10, pady=10)
        self.card_frame.pack(fill=tk.BOTH, expand=True)
        self.card_images = []
        self.row_frames = []
        self.icon_widgets = []
        self.stats_label = tk.Label(self.list_card, text="", font=("Microsoft YaHei", 9), fg="#71717a", bg="#181b24", anchor="w")

        self.listbox = tk.Listbox(
            self.list_card,
            font=("Consolas", 10),
            bg="#181b24",
            fg="#f0f0f4",
            selectbackground="#ffcc00",
            selectforeground="#101115",
            relief=tk.FLAT,
            activestyle="none",
        )

        options = self._card(shell, padx=16, pady=12)
        options.pack(fill=tk.X)
        self._enable_card_hover(options)
        tk.Label(
            options,
            text=self.t("options"),
            font=("Microsoft YaHei", 10, "bold"),
            fg="#a1a1aa",
            bg="#181b24",
        ).pack(side=tk.LEFT, padx=(0, 18))
        self.force_close_check = self._checkbutton(options, self.t("force_close"), self.force_close_var)
        self.force_close_check.pack(side=tk.LEFT, padx=(0, 22))
        self.siren_check = self._checkbutton(options, self.t("siren"), self.siren_var)
        self.siren_check.pack(side=tk.LEFT, padx=(0, 22))
        self.voice_check = self._checkbutton(options, self.t("voice"), self.voice_var)
        self.voice_check.pack(side=tk.LEFT, padx=(0, 28))
        self.list_view_button = None
        self.icon_view_button = None
        self._refresh_view_buttons()
        self._update_block_status()
        if not self.pulse_job:
            self._run_pulse()

    def _button(self, parent, text, command):
        button = tk.Button(
            parent,
            text=text,
            command=command,
            font=("Microsoft YaHei", 11, "bold"),
            bg="#facc15",
            fg="#101115",
            activebackground="#ffe066",
            activeforeground="#101115",
            relief=tk.FLAT,
            bd=0,
            padx=18,
            pady=8,
            height=1,
            cursor="hand2",
        )
        self._enable_button_hover(button, "#facc15", "#fde047", "#101115")
        return button

    def _secondary_button(self, parent, text, command):
        button = tk.Button(
            parent,
            text=text,
            command=command,
            font=("Microsoft YaHei", 10, "bold"),
            bg="#272b36",
            fg="#ffffff",
            activebackground="#343947",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            bd=0,
            padx=16,
            pady=8,
            height=1,
            cursor="hand2",
        )
        self._enable_button_hover(button, "#272b36", "#343947", "#ffffff")
        return button

    def _danger_button(self, parent, text, command):
        button = tk.Button(
            parent,
            text=text,
            command=command,
            font=("Microsoft YaHei", 10, "bold"),
            bg="#272b36",
            fg="#facc15",
            activebackground="#343947",
            activeforeground="#fde047",
            relief=tk.FLAT,
            bd=0,
            padx=16,
            pady=8,
            height=1,
            cursor="hand2",
        )
        self._enable_button_hover(button, "#272b36", "#343947", "#facc15")
        return button

    def _card(self, parent, padx=16, pady=14):
        return tk.Frame(parent, bg="#181b24", padx=padx, pady=pady, highlightthickness=1, highlightbackground="#303544")

    def _checkbutton(self, parent, text, variable):
        check = tk.Checkbutton(
            parent,
            text=text,
            variable=variable,
            command=self.save_settings,
            font=("Microsoft YaHei", 10),
            fg="#f0f0f4",
            bg="#181b24",
            activeforeground="#ffffff",
            activebackground="#20242f",
            selectcolor="#0f1117",
            relief=tk.FLAT,
            bd=0,
            cursor="hand2",
        )
        self._enable_button_hover(check, "#181b24", "#20242f", "#f0f0f4")
        return check

    def _segment_button(self, parent, text, value):
        button = tk.Button(
            parent,
            text=text,
            command=lambda mode=value: self.set_view_mode(mode),
            font=("Microsoft YaHei", 9, "bold"),
            bg="#272b36",
            fg="#a1a1aa",
            activebackground="#343947",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            bd=0,
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self._enable_button_hover(button, "#272b36", "#343947", "#ffffff")
        return button

    def t(self, key, **kwargs):
        code = self.current_language_code()
        template = I18N.get(code, I18N["zh_cn"]).get(key, I18N["zh_cn"].get(key, key))
        return template.format(**kwargs) if kwargs else template

    def current_language_code(self):
        selected = self.language_var.get() if hasattr(self, "language_var") else "auto"
        if selected != "auto":
            return selected
        lang = (locale.getdefaultlocale()[0] or "").lower()
        if lang.startswith("zh_tw") or lang.startswith("zh_hk") or lang.startswith("zh_mo"):
            return "zh_tw"
        if lang.startswith("zh"):
            return "zh_cn"
        if lang.startswith("ja"):
            return "ja"
        if lang.startswith("ko"):
            return "ko"
        return "en"

    def show_language_menu(self):
        menu = tk.Menu(self.root, tearoff=0, bg="#181b24", fg="#f5f5f5", activebackground="#272b36", activeforeground="#facc15")
        for code, label in LANGUAGES.items():
            menu.add_command(label=label, command=lambda value=code: self.set_language(value))
        x = self.language_button.winfo_rootx()
        y = self.language_button.winfo_rooty() + self.language_button.winfo_height()
        menu.tk_popup(x, y)

    def set_language(self, code):
        self.language_var.set(code)
        self.state["language"] = code
        save_state(self.state)
        self.rebuild_ui()

    def rebuild_ui(self):
        if self.pulse_job:
            try:
                self.root.after_cancel(self.pulse_job)
            except tk.TclError:
                pass
            self.pulse_job = None
        for child in self.root.winfo_children():
            child.destroy()
        self.pulse_cards = []
        self._build_ui()
        self.install_tkinterdnd()
        self.refresh_list()

    def open_settings(self):
        dialog = tk.Toplevel(self.root)
        dialog.overrideredirect(True)
        dialog.attributes("-topmost", True)
        dialog.configure(bg="#0f1117")
        frame = tk.Frame(dialog, bg="#181b24", padx=18, pady=16, highlightthickness=1, highlightbackground="#3b4150")
        frame.pack(fill=tk.BOTH, expand=True)
        tk.Label(frame, text=self.t("settings"), font=("Microsoft YaHei", 14, "bold"), fg="#f5f5f5", bg="#181b24").pack(anchor="w")
        tk.Label(frame, text=self.t("display_mode"), font=("Microsoft YaHei", 10), fg="#a1a1aa", bg="#181b24").pack(anchor="w", pady=(14, 8))
        row = tk.Frame(frame, bg="#181b24")
        row.pack(fill=tk.X)
        list_button = self._segment_button(row, self.t("list_view"), "list")
        icon_button = self._segment_button(row, self.t("icon_view"), "icons")
        list_button.configure(command=lambda: self._settings_set_view("list", dialog))
        icon_button.configure(command=lambda: self._settings_set_view("icons", dialog))
        list_button.pack(side=tk.LEFT)
        icon_button.pack(side=tk.LEFT, padx=(8, 0))
        shortcut_button = self._secondary_button(frame, self.t("desktop_shortcut"), self.create_desktop_shortcut)
        shortcut_button.pack(anchor="w", pady=(18, 0))
        close = self._secondary_button(frame, "OK", dialog.destroy)
        close.pack(anchor="e", pady=(18, 0))
        width, height = 420, 245
        x = self.root.winfo_rootx() + int((self.root.winfo_width() - width) / 2)
        y = self.root.winfo_rooty() + int((self.root.winfo_height() - height) / 2)
        dialog.geometry(f"{width}x{height}+{x}+{y}")

    def _settings_set_view(self, mode, dialog=None):
        self.set_view_mode(mode)
        if dialog and dialog.winfo_exists():
            dialog.destroy()

    def create_desktop_shortcut(self):
        try:
            shell = win32com.client.Dispatch("WScript.Shell")
            desktop = shell.SpecialFolders("Desktop")
            shortcut_path = os.path.join(desktop, "App Netblocker.lnk")
            shortcut = shell.CreateShortcut(shortcut_path)
            if getattr(sys, "frozen", False):
                shortcut.TargetPath = sys.executable
                shortcut.WorkingDirectory = os.path.dirname(sys.executable)
                icon_path = sys.executable
            else:
                shortcut.TargetPath = sys.executable
                shortcut.Arguments = f'"{os.path.abspath(__file__)}"'
                shortcut.WorkingDirectory = BASE_DIR
                icon_path = os.path.join(BASE_DIR, "app_netblocker.ico")
            shortcut.IconLocation = f"{icon_path},0"
            shortcut.Description = "App Netblocker"
            shortcut.Save()
            self._show_toast(self.t("shortcut_ok"), shortcut_path, "success")
        except Exception as exc:
            self._show_toast(self.t("shortcut_fail"), str(exc))

    def start_window_drag(self, event):
        self.drag_offset = (event.x_root - self.root.winfo_x(), event.y_root - self.root.winfo_y())

    def drag_window(self, event):
        dx, dy = self.drag_offset
        self.root.geometry(f"+{event.x_root - dx}+{event.y_root - dy}")

    def minimize_window(self):
        self.root.overrideredirect(False)
        self.root.iconify()
        self.root.after(200, lambda: self.root.overrideredirect(True))

    def _enable_button_hover(self, button, normal_bg, hover_bg, fg):
        button.configure(bg=normal_bg, fg=fg)

        def on_enter(_event):
            if str(button.cget("state")) != tk.DISABLED:
                button.configure(bg=hover_bg)

        def on_leave(_event):
            if str(button.cget("state")) != tk.DISABLED:
                button.configure(bg=normal_bg)

        button.bind("<Enter>", on_enter)
        button.bind("<Leave>", on_leave)

    def _enable_card_hover(self, card):
        def paint(widget, bg):
            if widget is getattr(self, "status_badge", None):
                return
            try:
                if isinstance(widget, tk.Label) and widget.cget("bg") == "#facc15":
                    return
            except tk.TclError:
                pass
            try:
                widget.configure(bg=bg)
            except tk.TclError:
                pass
            for child in widget.winfo_children():
                if not isinstance(child, tk.Button):
                    paint(child, bg)

        def enter(_event):
            try:
                card.configure(bg="#20242f", highlightbackground="#4a5163")
                paint(card, "#20242f")
            except tk.TclError:
                pass

        def leave(_event):
            try:
                card.configure(bg="#181b24", highlightbackground="#303544")
                paint(card, "#181b24")
            except tk.TclError:
                pass

        card.bind("<Enter>", enter)
        card.bind("<Leave>", leave)

    def _enable_pulse(self, card, strength=1.0, mode="border"):
        if not hasattr(self, "pulse_cards"):
            self.pulse_cards = []
        self.pulse_cards.append((card, strength, mode))

    def _run_pulse(self):
        def blend(low, high, amount):
            amount = max(0.0, min(1.0, amount))
            channels = []
            for i in (1, 3, 5):
                a = int(low[i : i + 2], 16)
                b = int(high[i : i + 2], 16)
                channels.append(int(a + (b - a) * amount))
            return "#{:02x}{:02x}{:02x}".format(*channels)

        steps = 72
        half = steps // 2
        self.pulse_step = (self.pulse_step + 1) % steps
        phase = self.pulse_step if self.pulse_step <= half else steps - self.pulse_step
        amount = phase / half
        for card, strength, mode in getattr(self, "pulse_cards", []):
            try:
                color = blend("#303544", "#facc15", amount * strength)
                if mode == "bg":
                    card.configure(bg=color)
                else:
                    card.configure(highlightbackground=color, highlightcolor=color)
            except tk.TclError:
                pass
        self.pulse_job = self.root.after(45, self._run_pulse)

    def _set_drop_hover(self, is_hover):
        if is_hover:
            self.drop_hint_var.set(self.t("drop_hover"))
            self.drop_hint_label.configure(fg="#facc15")
        else:
            self.drop_hint_var.set(self.t("drop_hint"))
            self.drop_hint_label.configure(fg="#a1a1aa")

    def _short_path(self, path, limit=62):
        if len(path) <= limit:
            return path
        keep = max(12, (limit - 3) // 2)
        return f"{path[:keep]}...{path[-keep:]}"

    def _show_toast(self, title, message="", kind="info"):
        if self.toast_window and self.toast_window.winfo_exists():
            self.toast_window.destroy()
        toast = tk.Toplevel(self.root)
        self.toast_window = toast
        toast.overrideredirect(True)
        toast.attributes("-topmost", True)
        toast.configure(bg="#0f1117")
        border = "#facc15" if kind != "success" else "#22c55e"
        frame = tk.Frame(toast, bg="#181b24", padx=16, pady=12, highlightthickness=1, highlightbackground=border)
        frame.pack(fill=tk.BOTH, expand=True)
        tk.Label(frame, text=title, font=("Microsoft YaHei", 10, "bold"), fg="#f5f5f5", bg="#181b24", anchor="w").pack(fill=tk.X)
        if message:
            tk.Label(frame, text=message, font=("Microsoft YaHei", 9), fg="#a1a1aa", bg="#181b24", anchor="w").pack(fill=tk.X, pady=(4, 0))
        self.root.update_idletasks()
        width, height = 300, 78 if message else 58
        x = self.root.winfo_rootx() + self.root.winfo_width() - width - 24
        y = self.root.winfo_rooty() + 24
        toast.geometry(f"{width}x{height}+{x}+{y}")
        toast.after(3000, lambda: toast.destroy() if toast.winfo_exists() else None)

    def _show_tooltip(self, widget, text):
        if self.tooltip_window and self.tooltip_window.winfo_exists():
            self.tooltip_window.destroy()
        tip = tk.Toplevel(widget)
        self.tooltip_window = tip
        tip.overrideredirect(True)
        tip.attributes("-topmost", True)
        frame = tk.Frame(tip, bg="#111318", padx=12, pady=10, highlightthickness=1, highlightbackground="#3b4150")
        frame.pack()
        tk.Label(frame, text=text, font=("Microsoft YaHei", 9), fg="#f5f5f5", bg="#111318", justify=tk.LEFT, anchor="w").pack()
        x = widget.winfo_rootx() + 12
        y = widget.winfo_rooty() + widget.winfo_height() + 8
        tip.geometry(f"+{x}+{y}")

    def _hide_tooltip(self):
        if self.tooltip_window and self.tooltip_window.winfo_exists():
            self.tooltip_window.destroy()

    def set_view_mode(self, mode):
        self.view_mode_var.set(mode)
        self.state["view_mode"] = mode
        save_state(self.state)
        self._refresh_view_buttons()
        self.refresh_list()

    def _refresh_view_buttons(self):
        if not getattr(self, "list_view_button", None) or not getattr(self, "icon_view_button", None):
            return
        active = self.view_mode_var.get()
        for button, mode in ((self.list_view_button, "list"), (self.icon_view_button, "icons")):
            if active == mode:
                button.configure(bg="#facc15", fg="#101115", activebackground="#fde047", activeforeground="#101115")
            else:
                button.configure(bg="#272b36", fg="#a1a1aa", activebackground="#343947", activeforeground="#ffffff")

            def enter(_event, b=button, m=mode):
                b.configure(bg="#fde047" if self.view_mode_var.get() == m else "#343947")

            def leave(_event, b=button, m=mode):
                if self.view_mode_var.get() == m:
                    b.configure(bg="#facc15", fg="#101115")
                else:
                    b.configure(bg="#272b36", fg="#a1a1aa")

            button.bind("<Enter>", enter)
            button.bind("<Leave>", leave)

    def _update_block_status(self):
        count = len(self.state.get("apps", []))
        if count:
            self.block_status.set(self.t("blocked_badge", count=count))
            self.status_detail.set(self.t("blocked_detail", count=count))
            if hasattr(self, "status_badge"):
                self.status_badge.configure(bg="#facc15", fg="#111318")
        else:
            self.block_status.set(self.t("idle"))
            self.status_detail.set(self.t("idle_detail"))
            if hasattr(self, "status_badge"):
                self.status_badge.configure(bg="#272b36", fg="#d4d4d8")
        browser_names = []
        for path in self.state.get("browser_paths", []):
            name = os.path.basename(path).lower()
            if name == "chrome.exe":
                browser_names.append("Chrome")
            elif name == "msedge.exe":
                browser_names.append("Edge")
        browser_names = list(dict.fromkeys(browser_names))
        browser_text = "、".join(browser_names) if browser_names else self.t("browser_none")
        extension_text = self.t("ext_connected") if self.control_server else "Offline"
        if self.state.get("browser_fault"):
            extension_text = self.t("ext_open")
        self.browser_status.set(self.t("browser_status", browser=browser_text, extension=extension_text))

    def _browser_button_text(self):
        return self.t("browser_off") if self.state.get("browser_fault") else self.t("browser_on")

    def _bind_row_click(self, widget, index):
        widget.bind("<Button-1>", lambda _event, i=index: self.select_app(i))
        for child in widget.winfo_children():
            if not isinstance(child, tk.Button):
                self._bind_row_click(child, index)

    def _paint_row(self, widget, bg):
        if isinstance(widget, tk.Button):
            return
        try:
            if isinstance(widget, tk.Label) and widget.cget("bg") == "#facc15":
                return
        except tk.TclError:
            pass
        try:
            widget.configure(bg=bg)
        except tk.TclError:
            pass
        for child in widget.winfo_children():
            self._paint_row(child, bg)

    def _refresh_row_selection(self):
        selected = self.listbox.curselection()
        selected_index = selected[0] if selected else None
        for index, row in enumerate(getattr(self, "row_frames", [])):
            bg = "#242b3d" if index == selected_index else "#181b24"
            self._paint_row(row, bg)
            try:
                row.configure(highlightbackground="#facc15" if index == selected_index else "#2a3040")
            except tk.TclError:
                pass
        for index, card in enumerate(getattr(self, "icon_widgets", [])):
            try:
                card.configure(highlightbackground="#facc15" if index == selected_index else "#2d3342")
            except tk.TclError:
                pass

    def save_settings(self):
        self.state["siren"] = bool(self.siren_var.get())
        self.state["voice"] = bool(self.voice_var.get())
        self.state["force_close"] = bool(self.force_close_var.get())
        self.state["view_mode"] = self.view_mode_var.get()
        save_state(self.state)

    def toggle_browser_fault(self):
        if not self.state.get("browser_fault"):
            paths = discover_browser_paths()
            if not paths:
                messagebox.showerror(APP_NAME, "没有找到 Chrome 或 Edge 的安装路径。可以把 chrome.exe 或 msedge.exe 拖进窗口来阻断。")
                return
            try:
                firewall_add_many(paths)
            except Exception as exc:
                messagebox.showerror(APP_NAME, f"浏览器断网失败：\n{exc}")
                return
            self.state["browser_paths"] = paths
            self.state["browser_fault"] = True
            self.browser_var.set(True)
            save_state(self.state)
            self.browser_button.configure(text=self._browser_button_text())
            self._update_block_status()
            names = ", ".join(os.path.basename(path) for path in paths)
            self.status.set(f"已阻断浏览器联网：{names}。已打开大叹号故障页。")
            self._show_toast("浏览器联网已阻断", "Chrome / Edge 已进入受控状态。", "success")
            self.open_fault_page_preview()
            self.play_fault_sound()
        else:
            paths = self.state.get("browser_paths") or discover_browser_paths()
            try:
                firewall_remove_many(paths)
            except Exception as exc:
                messagebox.showerror(APP_NAME, f"恢复浏览器失败：\n{exc}")
                return
            self.state["browser_fault"] = False
            self.state["browser_paths"] = []
            self.browser_var.set(False)
            save_state(self.state)
            self.browser_button.configure(text=self._browser_button_text())
            self._update_block_status()
            self.status.set("已恢复 Chrome/Edge 浏览。")
            self._show_toast("浏览器联网已恢复", "Chrome / Edge 已恢复联网。", "success")

    def open_extension_dir(self):
        if not os.path.isdir(EXTENSION_DIR):
            messagebox.showerror(APP_NAME, f"没有找到扩展目录：\n{EXTENSION_DIR}")
            return
        os.startfile(EXTENSION_DIR)
        self.status.set(f"已打开扩展目录：{EXTENSION_DIR}")
        self._update_block_status()
        self._show_toast("已打开扩展目录", "可在浏览器扩展页面加载该目录。")
        webbrowser.open("chrome://extensions")

    def open_fault_page_preview(self):
        fault_path = os.path.join(EXTENSION_DIR, "fault.html")
        if os.path.exists(fault_path):
            url = "file:///" + os.path.abspath(fault_path).replace("\\", "/")
            url += "?target=%E6%B5%8F%E8%A7%88%E5%99%A8%E6%95%85%E9%9A%9C%E6%A8%A1%E5%BC%8F&siren="
            url += "1" if self.siren_var.get() else "0"
            url += "&voice="
            url += "1" if self.voice_var.get() else "0"
            webbrowser.open(url)

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="选择要断网的程序或快捷方式",
            filetypes=[("程序或快捷方式", "*.exe *.lnk"), ("所有文件", "*.*")],
        )
        if path:
            self.add_target(path)

    def handle_drop(self, paths):
        self.status.set(f"收到拖放：{len(paths)} 个文件")
        for path in paths:
            self.add_target(path)

    def add_target(self, raw_path):
        try:
            path = normalize_target(raw_path)
            if path.lower() not in [item["path"].lower() for item in self.state["apps"]]:
                firewall_add(path)
                self.state["apps"].append({"name": os.path.basename(path), "path": path, "added": time.time()})
            else:
                firewall_add(path)
            save_state(self.state)
            self.refresh_list()
            self.status.set(f"已阻断：{os.path.basename(path)}")
            self.show_alert(os.path.basename(path))
            self.play_fault_sound()
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"无法阻断：\n{raw_path}\n\n{exc}")

    def unblock_selected(self):
        selection = self.listbox.curselection()
        if not selection:
            self._show_toast("未选择应用", "请先在列表或图标视图中选择一个应用")
            return
        index = selection[0]
        item = self.state["apps"][index]
        try:
            firewall_remove(item["path"])
            del self.state["apps"][index]
            save_state(self.state)
            self.refresh_list()
            self.status.set(f"已恢复：{item['name']}")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"恢复失败：\n{exc}")

    def unblock_all(self):
        if not self.state["apps"]:
            return
        if not messagebox.askyesno(APP_NAME, "确定要恢复所有被阻断程序的联网吗？"):
            return
        failures = []
        if is_admin():
            for item in list(self.state["apps"]):
                try:
                    remove_firewall_block(item["path"])
                except Exception as exc:
                    failures.append(f"{item['name']}: {exc}")
        else:
            try:
                run_elevated_helper(["--restore-all"])
                self.state = load_state()
            except Exception as exc:
                failures.append(str(exc))
        if not failures:
            self.state["apps"] = []
            save_state(self.state)
            self.refresh_list()
            self.status.set("已恢复所有程序联网。")
        else:
            messagebox.showerror(APP_NAME, "\n".join(failures))

    def refresh_list(self):
        self.listbox.delete(0, tk.END)
        for child in self.card_frame.winfo_children():
            child.destroy()
        self.card_images = []

        if not self.state["apps"]:
            tk.Label(
                self.card_frame,
                text="还没有拖入软件。拖入后这里会出现对应图标和“已阻断”状态。",
                font=("Microsoft YaHei", 10),
                fg="#b9bcc8",
                bg="#232630",
                anchor="w",
            ).pack(fill=tk.X, pady=(2, 4))
            if hasattr(self, "drop_support"):
                self.drop_support._install()
            return

        for index, item in enumerate(self.state["apps"]):
            self.listbox.insert(tk.END, f"{item['name']}    {item['path']}")
            card = tk.Frame(self.card_frame, bg="#171922", padx=10, pady=8)
            card.pack(fill=tk.X, pady=4)
            card.bind("<Button-1>", lambda _event, i=index: self.select_app(i))

            icon = load_exe_icon(item["path"])
            if icon:
                self.card_images.append(icon)
                tk.Label(card, image=icon, bg="#171922").pack(side=tk.LEFT, padx=(0, 10))
            else:
                tk.Label(
                    card,
                    text="!",
                    font=("Segoe UI", 20, "bold"),
                    fg="#ffcc00",
                    bg="#171922",
                    width=2,
                ).pack(side=tk.LEFT, padx=(0, 10))

            text_box = tk.Frame(card, bg="#171922")
            text_box.pack(side=tk.LEFT, fill=tk.X, expand=True)
            tk.Label(
                text_box,
                text=f"{item['name']}    已阻断",
                font=("Microsoft YaHei", 11, "bold"),
                fg="#ffffff",
                bg="#171922",
                anchor="w",
            ).pack(fill=tk.X)
            tk.Label(
                text_box,
                text=item["path"],
                font=("Consolas", 9),
                fg="#b9bcc8",
                bg="#171922",
                anchor="w",
            ).pack(fill=tk.X)
            tk.Button(
                card,
                text="恢复",
                command=lambda i=index: self.unblock_index(i),
                font=("Microsoft YaHei", 9, "bold"),
                bg="#2f3340",
                fg="#ffffff",
                activebackground="#414656",
                activeforeground="#ffffff",
                relief=tk.FLAT,
                padx=10,
                pady=5,
            ).pack(side=tk.RIGHT, padx=(10, 0))

        if hasattr(self, "drop_support"):
            self.drop_support._install()
        self.install_tkinterdnd()

    def select_app(self, index):
        self.listbox.selection_clear(0, tk.END)
        self.listbox.selection_set(index)
        self.listbox.activate(index)
        self._refresh_row_selection()

    def unblock_index(self, index):
        self.select_app(index)
        self.unblock_selected()

    def install_tkinterdnd(self):
        if not DND_FILES:
            return False

        def on_drop(event):
            try:
                paths = list(self.root.tk.splitlist(event.data))
            except Exception:
                paths = [event.data]
            paths = [path.strip("{}") for path in paths if path]
            self.drop_hint_var.set(self.t("drop_hint"))
            self.drop_hint_label.configure(fg="#a1a1aa")
            if paths:
                self.handle_drop(paths)
            return event.action

        def on_drag_enter(event):
            self.drop_hint_var.set(self.t("drop_active"))
            self.drop_hint_label.configure(fg="#facc15")
            try:
                self.drop_frame.configure(highlightbackground="#facc15")
            except tk.TclError:
                pass
            return event.action

        def on_drag_leave(event):
            self.drop_hint_var.set(self.t("drop_hint"))
            self.drop_hint_label.configure(fg="#a1a1aa")
            return event.action

        widgets = [
            self.root,
            getattr(self, "drop_frame", None),
            getattr(self, "card_frame", None),
            getattr(self, "listbox", None),
        ]
        for widget in widgets:
            if not widget:
                continue
            try:
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", on_drop)
                widget.dnd_bind("<<DragEnter>>", on_drag_enter)
                widget.dnd_bind("<<DragLeave>>", on_drag_leave)
            except Exception:
                pass
        return True

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="选择要断网的程序或快捷方式",
            filetypes=[("程序或快捷方式", "*.exe *.lnk"), ("所有文件", "*.*")],
        )
        if path:
            self.add_target(path)

    def handle_drop(self, paths):
        self.status.set(f"收到拖放：{len(paths)} 个文件")
        for path in paths:
            self.add_target(path)

    def add_target(self, raw_path):
        try:
            path = normalize_target(raw_path)
            blocked_paths = discover_related_exes(path)
            killed = []
            if path.lower() not in [item["path"].lower() for item in self.state["apps"]]:
                firewall_add_many(blocked_paths)
                if self.force_close_var.get():
                    killed = terminate_running_paths(blocked_paths)
                self.state["apps"].append(
                    {
                        "name": os.path.basename(path),
                        "path": path,
                        "blocked_paths": blocked_paths,
                        "added": time.time(),
                    }
                )
            else:
                firewall_add_many(blocked_paths)
                if self.force_close_var.get():
                    killed = terminate_running_paths(blocked_paths)
                for item in self.state["apps"]:
                    if item["path"].lower() == path.lower():
                        item["blocked_paths"] = blocked_paths
                        break
            save_state(self.state)
            self.refresh_list()
            close_note = f"，已关闭 {len(killed)} 个运行进程" if killed else ""
            self.status.set(f"{self.t('blocked')}: {os.path.basename(path)} / {self.t('exe_count', count=len(blocked_paths))}{close_note}")
            self._show_toast(self.t("add_ok"), self.t("add_ok_desc", name=os.path.basename(path)), "success")
            self.show_alert(os.path.basename(path))
            self.play_fault_sound()
        except Exception as exc:
            if isinstance(exc, (ValueError, FileNotFoundError)):
                self._show_toast(self.t("invalid_file"), self.t("invalid_file_desc"))
            else:
                messagebox.showerror(APP_NAME, f"无法阻断：\n{raw_path}\n\n{exc}")

    def unblock_selected(self):
        selection = self.listbox.curselection()
        if not selection:
            self._show_toast(self.t("not_selected"), self.t("not_selected_desc"))
            return
        index = selection[0]
        item = self.state["apps"][index]
        try:
            firewall_remove_many(item.get("blocked_paths") or [item["path"]])
            del self.state["apps"][index]
            save_state(self.state)
            self.refresh_list()
            self.status.set(f"{self.t('restore_ok')}: {item['name']}")
            self._show_toast(self.t("restore_ok"), self.t("restore_ok_desc", name=item["name"]), "success")
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"恢复失败：\n{exc}")

    def unblock_all(self):
        has_apps = bool(self.state.get("apps"))
        has_browser = bool(self.state.get("browser_fault") or self.state.get("browser_paths"))
        if not has_apps and not has_browser:
            self._show_toast(self.t("no_apps_title"), self.t("no_apps_desc"))
            return
        if not messagebox.askyesno(APP_NAME, "确定要恢复所有被阻断程序和浏览器的联网吗？"):
            return
        failures = []
        try:
            paths = []
            for item in self.state["apps"]:
                paths.extend(item.get("blocked_paths") or [item["path"]])
            paths.extend(self.state.get("browser_paths") or [])
            firewall_remove_many(paths)
            self.state["apps"] = []
            self.state["browser_paths"] = []
            self.state["browser_fault"] = False
            self.browser_var.set(False)
            self.browser_button.configure(text=self._browser_button_text())
            save_state(self.state)
            self.refresh_list()
            self.status.set(self.t("restore_all_ok_desc"))
            self._show_toast(self.t("restore_all_ok"), self.t("restore_all_ok_desc"), "success")
        except Exception as exc:
            failures.append(str(exc))
        if failures:
            messagebox.showerror(APP_NAME, "\n".join(failures))

    def refresh_list(self):
        self.listbox.delete(0, tk.END)
        for child in self.card_frame.winfo_children():
            child.destroy()
        self.card_images = []
        self.row_frames = []
        self.icon_widgets = []
        self._update_block_status()
        has_apps = bool(self.state["apps"])
        if hasattr(self, "restore_selected_button"):
            state = tk.NORMAL if has_apps else tk.DISABLED
            self.restore_selected_button.configure(state=state)
            self.restore_selected_button.configure(bg="#272b36" if has_apps else "#1d2029", fg="#ffffff" if has_apps else "#5f6675")
            self.restore_all_button.configure(state=tk.NORMAL)
        if hasattr(self, "stats_label"):
            self.stats_label.pack_forget()
        if hasattr(self, "list_header"):
            if self.view_mode_var.get() == "list":
                self.list_header.pack(fill=tk.X)
            else:
                self.list_header.pack_forget()

        if not self.state["apps"]:
            empty = tk.Frame(self.card_frame, bg="#181b24")
            empty.pack(fill=tk.BOTH, expand=True, pady=30)
            tk.Label(
                empty,
                text="+",
                font=("Segoe UI", 34, "bold"),
                fg="#3f4657",
                bg="#181b24",
            ).pack()
            tk.Label(
                empty,
                text=self.t("empty_title"),
                font=("Microsoft YaHei", 13, "bold"),
                fg="#f5f5f5",
                bg="#181b24",
            ).pack(pady=(4, 0))
            tk.Label(
                empty,
                text=self.t("empty_desc"),
                font=("Microsoft YaHei", 10),
                fg="#a1a1aa",
                bg="#181b24",
            ).pack(pady=(6, 0))
            if hasattr(self, "drop_support"):
                self.drop_support._install()
            return

        if self.view_mode_var.get() == "icons":
            self._render_icon_view()
        else:
            self._render_list_view()

        if hasattr(self, "drop_support"):
            self.drop_support._install()
        self._refresh_row_selection()

    def _render_list_view(self):
        for index, item in enumerate(self.state["apps"]):
            blocked_count = len(item.get("blocked_paths") or [item["path"]])
            self.listbox.insert(tk.END, f"{item['name']}    {item['path']}    ({blocked_count} exe)")
            row = tk.Frame(self.card_frame, bg="#181b24", padx=10, pady=10, highlightthickness=1, highlightbackground="#2a3040")
            row.pack(fill=tk.X, pady=(0, 8))
            row.grid_columnconfigure(0, minsize=98)
            row.grid_columnconfigure(1, weight=1, minsize=150)
            row.grid_columnconfigure(2, weight=3, minsize=300)
            row.grid_columnconfigure(3, minsize=92)
            self.row_frames.append(row)

            icon = load_exe_icon(item["path"])
            status_box = tk.Frame(row, bg="#181b24")
            status_box.grid(row=0, column=0, sticky="ew", padx=(0, 12))
            badge = tk.Label(
                status_box,
                text=self.t("blocked"),
                font=("Microsoft YaHei", 9, "bold"),
                fg="#111318",
                bg="#facc15",
                padx=10,
                pady=3,
                anchor="w",
            )
            badge.pack(anchor="w")
            tk.Label(
                status_box,
                text=self.t("exe_count", count=blocked_count),
                font=("Microsoft YaHei", 8),
                fg="#71717a",
                bg="#181b24",
                anchor="w",
            ).pack(anchor="w", pady=(4, 0))

            app_box = tk.Frame(row, bg="#181b24")
            app_box.grid(row=0, column=1, sticky="ew", padx=(0, 12))
            if icon:
                self.card_images.append(icon)
                tk.Label(app_box, image=icon, bg="#181b24").pack(side=tk.LEFT, padx=(0, 10))
            else:
                tk.Label(app_box, text="!", font=("Segoe UI", 18, "bold"), fg="#facc15", bg="#181b24", width=2).pack(side=tk.LEFT, padx=(0, 10))
            tk.Label(
                app_box,
                text=item["name"],
                font=("Microsoft YaHei", 11, "bold"),
                fg="#ffffff",
                bg="#181b24",
                anchor="w",
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)

            path_label = tk.Label(
                row,
                text=self._short_path(item["path"]),
                font=("Consolas", 9),
                fg="#a1a1aa",
                bg="#181b24",
                anchor="w",
                justify=tk.LEFT,
            )
            path_label.grid(row=0, column=2, sticky="ew", padx=(0, 12))
            self._secondary_button(row, self.t("restore"), command=lambda i=index: self.unblock_index(i)).grid(row=0, column=3, sticky="e")
            self._bind_row_click(row, index)
            row.bind("<Enter>", lambda _event, r=row: r.configure(highlightbackground="#4f566b"))
            row.bind("<Leave>", lambda _event, r=row: r.configure(highlightbackground="#2a3040"))

    def _render_icon_view(self):
        grid = tk.Frame(self.card_frame, bg="#181b24")
        grid.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)
        columns = 8
        total_exes = 0
        for index, item in enumerate(self.state["apps"]):
            blocked_count = len(item.get("blocked_paths") or [item["path"]])
            total_exes += blocked_count
            self.listbox.insert(tk.END, f"{item['name']}    {item['path']}    ({blocked_count} exe)")
            icon_card = tk.Frame(grid, bg="#1f2330", padx=12, pady=12, highlightthickness=1, highlightbackground="#2d3342")
            icon_card.grid(row=index // columns, column=index % columns, padx=8, pady=8, sticky="n")
            self.icon_widgets.append(icon_card)
            icon = load_exe_icon(item["path"])
            if icon:
                self.card_images.append(icon)
                tk.Label(icon_card, image=icon, bg="#1f2330").pack()
            else:
                tk.Label(icon_card, text="!", font=("Segoe UI", 24, "bold"), fg="#facc15", bg="#1f2330", width=2).pack()
            tk.Label(
                icon_card,
                text=self.t("exe_count", count=blocked_count),
                font=("Microsoft YaHei", 8, "bold"),
                fg="#facc15",
                bg="#1f2330",
            ).pack(pady=(8, 0))
            tooltip = self.t("tooltip", name=item["name"], path=item["path"], count=blocked_count)

            def enter(_event, card=icon_card, text=tooltip):
                card.configure(bg="#272d3b", highlightbackground="#facc15")
                for child in card.winfo_children():
                    try:
                        child.configure(bg="#272d3b")
                    except tk.TclError:
                        pass
                self._show_tooltip(card, text)

            def leave(_event, card=icon_card):
                card.configure(bg="#1f2330", highlightbackground="#2d3342")
                for child in card.winfo_children():
                    try:
                        child.configure(bg="#1f2330")
                    except tk.TclError:
                        pass
                self._hide_tooltip()

            icon_card.bind("<Enter>", enter)
            icon_card.bind("<Leave>", leave)
            icon_card.bind("<Button-1>", lambda _event, i=index: self.select_app(i))
            for child in icon_card.winfo_children():
                child.bind("<Enter>", enter)
                child.bind("<Leave>", leave)
                child.bind("<Button-1>", lambda _event, i=index: self.select_app(i))

        self.stats_label.configure(text=self.t("icon_stats", apps=len(self.state["apps"]), exes=total_exes))
        self.stats_label.pack(fill=tk.X, padx=16, pady=(0, 12))

    def _legacy_refresh_list_unused(self):
        self.listbox.delete(0, tk.END)
        for child in self.card_frame.winfo_children():
            child.destroy()
        self.card_images = []

        if not self.state["apps"]:
            tk.Label(
                self.card_frame,
                text="暂无已阻断应用，拖入应用或点击“添加应用”开始。",
                font=("Microsoft YaHei", 11),
                fg="#b9bcc8",
                bg="#171922",
                anchor="center",
            ).pack(fill=tk.BOTH, expand=True, pady=36)
            if hasattr(self, "drop_support"):
                self.drop_support._install()
            return

        for index, item in enumerate(self.state["apps"]):
            blocked_count = len(item.get("blocked_paths") or [item["path"]])
            self.listbox.insert(tk.END, f"{item['name']}    {item['path']}    ({blocked_count} exe)")
            row = tk.Frame(self.card_frame, bg="#171922", padx=10, pady=10, highlightthickness=1, highlightbackground="#252936")
            row.pack(fill=tk.X, pady=(0, 8))
            row.grid_columnconfigure(0, minsize=92)
            row.grid_columnconfigure(1, weight=1, minsize=150)
            row.grid_columnconfigure(2, weight=3, minsize=300)
            row.grid_columnconfigure(3, minsize=92)
            self.row_frames.append(row)

            icon = load_exe_icon(item["path"])
            status_box = tk.Frame(row, bg="#171922")
            status_box.grid(row=0, column=0, sticky="ew", padx=(0, 12))
            tk.Label(
                status_box,
                text="已阻断",
                font=("Microsoft YaHei", 10, "bold"),
                fg="#ffcc00",
                bg="#171922",
                anchor="w",
            ).pack(anchor="w")
            tk.Label(
                status_box,
                text=f"{blocked_count} 个 exe",
                font=("Microsoft YaHei", 8),
                fg="#8f95a3",
                bg="#171922",
                anchor="w",
            ).pack(anchor="w", pady=(2, 0))

            app_box = tk.Frame(row, bg="#171922")
            app_box.grid(row=0, column=1, sticky="ew", padx=(0, 12))
            if icon:
                self.card_images.append(icon)
                tk.Label(app_box, image=icon, bg="#171922").pack(side=tk.LEFT, padx=(0, 10))
            else:
                tk.Label(
                    app_box,
                    text="!",
                    font=("Segoe UI", 18, "bold"),
                    fg="#ffcc00",
                    bg="#171922",
                    width=2,
                ).pack(side=tk.LEFT, padx=(0, 10))
            tk.Label(
                app_box,
                text=item["name"],
                font=("Microsoft YaHei", 11, "bold"),
                fg="#ffffff",
                bg="#171922",
                anchor="w",
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)

            tk.Label(
                row,
                text=item["path"],
                font=("Consolas", 9),
                fg="#b9bcc8",
                bg="#171922",
                anchor="w",
                wraplength=430,
                justify=tk.LEFT,
            ).grid(row=0, column=2, sticky="ew", padx=(0, 12))
            self._secondary_button(
                row,
                "恢复",
                command=lambda i=index: self.unblock_index(i),
            ).grid(row=0, column=3, sticky="e")
            self._bind_row_click(row, index)

        if hasattr(self, "drop_support"):
            self.drop_support._install()
        self._refresh_row_selection()

    def show_alert(self, app_name):
        overlay = tk.Toplevel(self.root)
        overlay.overrideredirect(True)
        overlay.attributes("-topmost", True)
        overlay.configure(bg="#0b0b0f")
        width, height = 540, 310
        x = int((overlay.winfo_screenwidth() - width) / 2)
        y = int((overlay.winfo_screenheight() - height) / 2)
        overlay.geometry(f"{width}x{height}+{x}+{y}")
        tk.Label(overlay, text="!", font=("Segoe UI", 126, "bold"), fg="#ffcc00", bg="#0b0b0f").pack(pady=(18, 0))
        tk.Label(overlay, text=self.t("network_fault", name=app_name), font=("Microsoft YaHei", 26, "bold"), fg="#ffffff", bg="#0b0b0f").pack()
        overlay.after(2600, overlay.destroy)

    def play_fault_sound(self):
        voice_text = self.t("voice_fault").replace("'", "''")
        def worker():
            if self.siren_var.get():
                for _ in range(3):
                    winsound.Beep(760, 160)
                    winsound.Beep(1180, 160)
            if self.voice_var.get():
                command = (
                    "Add-Type -AssemblyName System.Speech; "
                    "$s = New-Object System.Speech.Synthesis.SpeechSynthesizer; "
                    "$s.Rate = -4; $s.Volume = 100; "
                    f"$s.Speak('{voice_text}')"
                )
                subprocess.run(
                    ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", command],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=subprocess.CREATE_NO_WINDOW,
                )

        threading.Thread(target=worker, daemon=True).start()

    def monitor_running_apps(self):
        try:
            running = list_running_process_names()
            now = time.time()
            for item in self.state["apps"]:
                exe_name = os.path.basename(item["path"]).lower()
                if exe_name in running and now - self.last_alert.get(exe_name, 0) > 45:
                    self.last_alert[exe_name] = now
                    self.status.set(f"检测到被阻断程序正在运行：{item['name']}")
                    self.show_alert(item["name"])
                    self.play_fault_sound()
        except Exception:
            pass
        self.root.after(4000, self.monitor_running_apps)

    def on_close(self):
        self.state["browser_fault"] = False
        save_state(self.state)
        self.control_server.stop()
        self.root.destroy()

    def run(self):
        self.root.mainloop()


def restore_all_from_state():
    state = load_state()
    for item in state.get("apps", []):
        remove_firewall_block(item["path"])
    for path in state.get("browser_paths", []):
        remove_firewall_block(path)
    state["apps"] = []
    state["browser_paths"] = []
    state["browser_fault"] = False
    save_state(state)
    print("All AppNetBlocker firewall rules from state were removed.")
    return 0


def restore_all_from_state():
    state = load_state()
    for item in state.get("apps", []):
        for path in item.get("blocked_paths") or [item["path"]]:
            remove_firewall_block(path)
    for path in state.get("browser_paths", []):
        remove_firewall_block(path)
    state["apps"] = []
    state["browser_paths"] = []
    state["browser_fault"] = False
    save_state(state)
    print("All AppNetBlocker firewall rules from state were removed.")
    return 0


if __name__ == "__main__":
    args = sys.argv[1:]
    result_file = None
    if "--result-file" in args:
        index = args.index("--result-file")
        if index + 1 < len(args):
            result_file = args[index + 1]
        args = args[:index]

    if args:
        try:
            if not is_admin():
                if args[0] in ("--restore-all", "--add-block", "--remove-block", "--add-many", "--remove-many"):
                    run_elevated_helper(args)
                    write_helper_result(result_file, True)
                    raise SystemExit(0)
                messagebox.showerror(APP_NAME, TEXT["need_admin"])
                raise SystemExit(1)

            if args[0] == "--restore-all":
                restore_all_from_state()
            elif args[0] == "--add-block" and len(args) > 1:
                add_firewall_block(args[1])
            elif args[0] == "--remove-block" and len(args) > 1:
                remove_firewall_block(args[1])
            elif args[0] == "--add-many" and len(args) > 1:
                for path in args[1:]:
                    add_firewall_block(path)
            elif args[0] == "--remove-many" and len(args) > 1:
                for path in args[1:]:
                    remove_firewall_block(path)
            else:
                raise RuntimeError("未知命令。")
            write_helper_result(result_file, True)
            raise SystemExit(0)
        except SystemExit:
            raise
        except Exception as exc:
            write_helper_result(result_file, False, str(exc))
            if not result_file:
                messagebox.showerror(APP_NAME, str(exc))
            raise SystemExit(1)

    AppNetBlocker().run()
