import os
import re
import sys
import json
import time
import queue
import ctypes
import hashlib
import subprocess
import threading
import tkinter as tk
import customtkinter as ctk
import gspread
import requests
from datetime import datetime, timedelta, timezone
from google.auth.transport.requests import AuthorizedSession, Request
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials

APP_VERSION = "Сборка v40"
print(APP_VERSION)

BASE_DIR = (os.path.dirname(sys.executable)
            if getattr(sys, "frozen", False)
            else os.path.dirname(os.path.abspath(__file__)))

# ID таблицы берётся из config.json рядом с программой: {"sheet_key": "..."}
# Так одна и та же сборка работает с таблицей любой пиццерии.
_DEFAULT_SHEET_KEY = "1xkA67lom69TTc0s7-61mqj-UhHY34mOZA1s0i5wAyjk"


def _load_sheet_key():
    try:
        with open(os.path.join(BASE_DIR, "config.json"), "r", encoding="utf-8-sig") as f:
            key = str(json.load(f).get("sheet_key", "")).strip()
        if key:
            return key
    except Exception:
        pass
    return _DEFAULT_SHEET_KEY


SHEET_KEY = _load_sheet_key()

SHEETS_API = f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_KEY}"
KEY_FILE = os.path.join(BASE_DIR, "service_key.json")
TOKEN_CACHE_FILE = os.path.join(BASE_DIR, "token_cache.json")
ICON_PATH = os.path.join(getattr(sys, "_MEIPASS", BASE_DIR), "icon.ico")

UPDATE_MANIFEST_URL = "https://github.com/Same911/dodo-lunch/releases/latest/download/version.json"

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
]

# ---------- РАЗВЁРНУТЫЙ ЛОГ ПРИЛОЖЕНИЯ ----------
_APP_LOG_PATH = os.path.join(os.environ.get("TEMP", BASE_DIR), "dodo_lunch_app.log")
_APP_LOG_LOCK = threading.Lock()


def app_log(msg):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
    pid = os.getpid()
    line = f"[{ts}] [PID={pid}] [{APP_VERSION}] {msg}"
    with _APP_LOG_LOCK:
        try:
            with open(_APP_LOG_PATH, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:
            pass
    try:
        print(line)
    except Exception:
        pass


def _update_lock_path_for_dir(target_dir):
    norm = os.path.normcase(os.path.abspath(target_dir or BASE_DIR))
    digest = hashlib.sha1(norm.encode("utf-8")).hexdigest()[:12]
    temp_root = os.environ.get("TEMP", norm)
    return os.path.join(temp_root, f"dodo_lunch_updating_{digest}.lock")


def _wait_if_update_in_progress():
    if not getattr(sys, "frozen", False):
        return
    lock_path = _update_lock_path_for_dir(BASE_DIR)
    if not os.path.exists(lock_path):
        return
    app_log(f"Update lock detected at {lock_path}, holding startup until auto-restart completes")
    deadline = time.monotonic() + 45.0
    while os.path.exists(lock_path) and time.monotonic() < deadline:
        time.sleep(0.15)
    time.sleep(0.25)
    app_log("Update lock cleared, continuing startup")


_wait_if_update_in_progress()

if sys.platform == "win32":
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("dodo.lunch.app")
    except Exception as e:
        app_log(f"SetCurrentProcessExplicitAppUserModelID warning: {e}")

_SINGLE_INSTANCE_MUTEX = None


def _ensure_single_instance_win32():
    global _SINGLE_INSTANCE_MUTEX
    if sys.platform != "win32":
        return True
    try:
        kernel32 = ctypes.windll.kernel32
        user32 = ctypes.windll.user32
        mutex_name = "Global\\DodoLunch_SingleInstance_Mutex"
        handle = kernel32.CreateMutexW(None, False, mutex_name)
        if not handle:
            return True
        last_err = kernel32.GetLastError()
        _SINGLE_INSTANCE_MUTEX = handle
        if last_err == 183:
            app_log("Another DodoLunch instance is already running, bringing it to front")
            hwnd = user32.FindWindowW(None, "DODO IS • Обеды")
            if hwnd:
                user32.ShowWindow(hwnd, 9)
                user32.SetForegroundWindow(hwnd)
            return False
    except Exception as e:
        app_log(f"Single-instance check warning: {e}")
    return True


if not _ensure_single_instance_win32():
    sys.exit(0)

# ---------- НАСТРАИВАЕМЫЕ ПРАВИЛА ----------
CUTOFF_HOUR = 7
MAX_CODES_PER_DAY = 1
HISTORY_LIMIT = 15
DROPDOWN_MAX_VISIBLE = 8
STATUS_TTL_MS = 4000
HTTP_TIMEOUT_SEC = 12
UPDATE_CHECK_TIMEOUT_SEC = 8.0
UPDATE_POLL_INTERVAL_SEC = 15
# -------------------------------------------

# ---------- ПАЛИТРА DODO IS (LIGHT) ----------
BG          = "#F3F4F6"
CARD        = "#FFFFFF"
INPUT       = "#F9FAFB"
INPUT_HV    = "#E5E7EB"
BORDER      = "#E2E4E8"
BLUE        = "#1677FF"
BLUE_HV     = "#0958D9"
DODO        = "#FF6900"
WARN_BG     = "#FFF7ED"
WARN_HV     = "#FFEDD5"
DANGER_BG   = "#FFF1F2"
DANGER_HV   = "#FFE4E6"
DANGER_TEXT = "#E11D48"
TEXT        = "#18181B"
MUTED       = "#9CA3AF"
SUCCESS     = "#16A34A"
# ---------------------------------------------

# ---------- ШРИФТЫ ----------
FONT_FAMILY = "Segoe UI"
F_LOGO   = (FONT_FAMILY, 13, "bold")
F_TITLE  = (FONT_FAMILY, 20, "bold")
F_DATE   = (FONT_FAMILY, 20)
F_LABEL  = (FONT_FAMILY, 11, "bold")
F_ROW    = (FONT_FAMILY, 13)
F_BUTTON = (FONT_FAMILY, 13, "bold")
F_SMALL  = (FONT_FAMILY, 12)
F_HINT   = (FONT_FAMILY, 11)
F_CODE   = ("Consolas", 28, "bold")
# ----------------------------

CAT_SHEET = {"Сотрудник": "Сотрудники", "Курьер": "Курьеры"}
JOURNAL_HEADER = ["Категория", "Фамилия", "Имя", "Код", "Выдан", "Рабочий день", "Статус"]
BROKEN_STATUS = "не работает"

DAYS_RU = ["пн", "вт", "ср", "чт", "пт", "сб", "вс"]
MONTHS_RU = [
    "", "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря"
]


def today_str():
    now = datetime.now()
    return f"{DAYS_RU[now.weekday()]}, {now.day} {MONTHS_RU[now.month]}"


def apply_icon(win):
    if os.path.exists(ICON_PATH):
        try:
            win.iconbitmap(ICON_PATH)
        except Exception:
            pass


INFO_MEMO = """ПАМЯТКА ДЛЯ УПРАВЛЯЮЩИХ

КАК УСТРОЕНА СИСТЕМА

1. Менеджер в программе выдаёт промокод человеку.
2. Программа отмечает код как «выдан» на листе «Коды»
   и пишет строку в «Журнал» (в столбике G фиксируется статус).
3. Лист «Сотрудники» — люди, лист «Курьеры» — курьеры,
   лист «Журнал» — вся история выдач и отчётов по кодам.

РЕГУЛЯРНЫЕ ДЕЙСТВИЯ

1. Добавить новые коды: на листе «Коды» впишите новые
   промокоды под существующими, в первую колонку.
   В соседних ячейках ничего не заполняйте.

2. Посмотреть расход: на листе «Коды» строки с пометкой
   «выдан» — сколько и кому выдано. Лист «Журнал» —
   полная история по дням.

3. Нерабочий промокод и отчёт для техподдержки:
   если промокод не сработал, менеджер нажимает
   «Промо не работает» под кодом или «Не работает» в истории.
   На листе «Коды» статус меняется на «не работает» (код больше
   не выдаётся и не сбрасывается автоочисткой), а в «Журнал»
   добавляется строка с категорией человека, кодом, временем
   и статусом «не работает» в столбике G — по нему удобно
   собрать список проблемных кодов для техподдержки.
   При этом сам сотрудник/курьер может получить другой рабочий код.

4. Отменить выдачу: зашли на лист «Коды», нашли промокод,
   стёрли в его строке все записи справа от кода.
   Всё — код свободен. В программе отмена тоже есть:
   кнопка «История выдач», у нужной строки кнопка «Вернуть».

5. Добавить человека: впишите фамилию и имя в две колонки
   новой строки на листе «Сотрудники» или «Курьеры»,
   затем нажмите «Обновить» в программе — список подтянется.

ВАЖНО: отменяйте только коды, которые ещё не использовали.
Отмена освобождает код в таблице, но использованный
промокод уже не вернуть.

ЧАСТЫЕ ПРОБЛЕМЫ

- Лимит считается по рабочему дню (с 07:00). Выдача ночью,
  до 07:00, относится к предыдущему рабочему дню.

- «Промокод сегодня уже выдан» — человек уже получал код
  в этом рабочем дне. Если нужно выдать ещё — удалите
  его строку из «Журнала».

- «Свободные коды закончились» — пришло время пополнить
  лист «Коды» новой партией, затем нажмите «Обновить»
  в программе.

- Человека нет в списке — добавьте на его лист
  в таблице и нажмите «Обновить» в программе.
"""

MEMO_TEXT = """ПАМЯТКА МЕНЕДЖЕРУ

1. Выбери вкладку: Сотрудник или Курьер.

2. Нажми на поле выбора человека — откроется список
   с прокруткой (одновременно видно до 8 человек).
   Список редактировать нельзя — если человека нет,
   сообщи управляющему.

3. Нажми «Выдать промокод». Код появится крупными буквами —
   сфотографируй его на телефон.

4. Один промокод на человека в день. «Промокод сегодня уже
   выдан» — человек уже получал код сегодня. Это защита,
   а не ошибка, ничего делать не надо.

5. Промокод не сработал на кассе? Нажми
«Промо не работает» под кодом (или «Не работает» в «Истории выдач») —
код отметится в отчёте для техподдержки, а человек
сможет получить другой рабочий код.

6. Выдал не тому человеку? Сразу после выдачи нажми
«Отменить выдачу» под кодом или открой «История выдач»
и нажми «Вернуть» у нужной строки — код снова свободен.

7. «Свободные коды закончились» или человека нет в списке —
сообщи управляющему. Он всё поправит, а ты после его ответа
нажми «Обновить данные» в программе.

8. Окно сворачивается стандартной кнопкой «—» в панель задач
   и разворачивается кликом по иконке или по Ctrl+Alt+L.
"""

TOOLTIP_TEXT = """ШПАРГАЛКА

Выдать код: выбери человека (в списке есть
прокрутка) → «Выдать промокод».

Промо не работает: нажми «Промо не работает»
под кодом или «Не работает» в «Истории выдач» —
код уйдёт в отчёт, а человеку можно выдать другой.

Ошибся человеком: «Отменить выдачу» под кодом
или «История выдач» → «Вернуть».

Кода нет / человека нет / что-то сломалось —
звони управляющему, потом нажми «Обновить данные».

Свернуть / развернуть — кнопка «—», панель задач
или Ctrl+Alt+L."""

# ---------- ПОДКЛЮЧЕНИЕ К ТАБЛИЦЕ И ОЧЕРЕДЬ ЗАПИСИ ----------
api_session = None
_token_exp_ts = 0.0
_session_lock = threading.Lock()

sh = None
ws_cache = {}
_sh_lock = threading.Lock()
_ready = threading.Event()
_init_busy = False
_init_lock = threading.Lock()
state = {"Сотрудники": [], "Курьеры": [], "Коды": [], "Журнал": []}

write_queue = queue.Queue()
_writes_lock = threading.Lock()
_pending_writes = 0
_issue_busy = False
_last_issued_person = None

_app_update_busy = False
_app_update_lock = threading.Lock()
_update_lock_active = False
_update_check_done = threading.Event()
_pending_update = None
_update_watcher_started = False
_update_watcher_lock = threading.Lock()


def _parse_version_num(ver_str):
    m = re.search(r"(\d+)", str(ver_str or ""))
    return int(m.group(1)) if m else 0


def _read_manifest(manifest_url):
    url = manifest_url.strip()
    t0 = time.perf_counter()
    if url.lower().startswith("file://"):
        local_path = url[7:].lstrip("/")
        with open(local_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        app_log(f"Manifest read from file:// in {(time.perf_counter()-t0)*1000:.0f} ms")
        return data
    if os.path.exists(url):
        with open(url, "r", encoding="utf-8") as f:
            data = json.load(f)
        app_log(f"Manifest read from local path in {(time.perf_counter()-t0)*1000:.0f} ms")
        return data
    sep = "&" if "?" in url else "?"
    bust_url = f"{url}{sep}t={int(time.time())}"
    app_log(f"Fetching manifest: {bust_url}")
    with requests.Session() as sess:
        resp = sess.get(
            bust_url,
            timeout=(4.0, UPDATE_CHECK_TIMEOUT_SEC),
            allow_redirects=True,
            headers={
                "Cache-Control": "no-cache, no-store, must-revalidate",
                "Pragma": "no-cache",
                "User-Agent": "DodoLunch-Updater",
            },
        )
    elapsed_ms = (time.perf_counter() - t0) * 1000
    app_log(f"Manifest HTTP {resp.status_code} in {elapsed_ms:.0f} ms, bytes={len(resp.content)}")
    resp.raise_for_status()
    return resp.json()


def _flash_sticky(text, color=TEXT):
    if _flash_job[0] is not None:
        try:
            app.after_cancel(_flash_job[0])
        except Exception:
            pass
        _flash_job[0] = None
    try:
        status_label.configure(text=text, text_color=color)
    except tk.TclError:
        pass


def _sync_issue_button_state():
    try:
        if _pending_update or _update_lock_active or _app_update_busy or _issue_busy:
            btn_issue.configure(state="disabled")
            return
        if not _update_check_done.is_set():
            btn_issue.configure(state="disabled", text="Проверяю обнову…")
            return
        btn_issue.configure(state="normal", text="Выдать промокод")
    except tk.TclError:
        pass


def _set_update_only_mode(enabled):
    global _update_lock_active
    close_person_dropdown()
    _update_lock_active = bool(enabled)
    state_val = "disabled" if enabled else "normal"
    for widget in (btn_issue, seg, btn_history, btn_reload, btn_memo, person_picker_btn):
        try:
            widget.configure(state=state_val)
        except tk.TclError:
            pass
    if not enabled:
        _sync_issue_button_state()


def _block_if_update_required():
    if (_pending_update or _update_lock_active) and not _app_update_busy:
        _flash_sticky("Сначала обновите программу", DODO)
        return True
    if _app_update_busy:
        return True
    return False


def show_update_button(remote_ver):
    app_log(f"Showing update button for remote_ver={remote_ver!r}")
    try:
        label = f"Обновить ({remote_ver})" if remote_ver else "Обновить программу"
        btn_app_update.configure(state="normal", text=label)
        if not btn_app_update.winfo_ismapped():
            btn_app_update.pack(fill="x", padx=18, pady=(2, 4))
        _set_update_only_mode(True)
        _flash_sticky(
            f"Доступно обновление ({remote_ver})" if remote_ver else "Доступно обновление",
            DODO,
        )
    except tk.TclError as e:
        app_log(f"show_update_button TclError: {e}")


def hide_update_button():
    try:
        btn_app_update.pack_forget()
        if not _app_update_busy:
            _set_update_only_mode(False)
    except tk.TclError:
        pass


def _check_updates_once():
    global _pending_update
    if not getattr(sys, "frozen", False) or not UPDATE_MANIFEST_URL.strip():
        app_log("Update check skipped (not frozen or empty manifest URL)")
        return False
    data = _read_manifest(UPDATE_MANIFEST_URL)
    remote_ver = str(data.get("version") or data.get("tag_name") or "").strip()
    exe_url = str(
        data.get("exe_url") or data.get("download_url") or data.get("browser_download_url") or ""
    ).strip()
    local_num = _parse_version_num(APP_VERSION)
    remote_num = _parse_version_num(remote_ver)
    app_log(f"Parsed versions: local={APP_VERSION!r} ({local_num}), remote={remote_ver!r} ({remote_num}), exe_url={exe_url!r}")
    if not exe_url:
        app_log("Manifest has no exe_url")
        return True
    if remote_num > local_num:
        _pending_update = {"version": remote_ver, "exe_url": exe_url}
        app.after(0, lambda v=remote_ver: show_update_button(v))
    else:
        _pending_update = None
        app.after(0, hide_update_button)
    return True


def check_for_updates_background():
    found_or_checked = False
    for attempt in range(2):
        try:
            app_log(f"Update check attempt {attempt + 1}/2 started")
            if _check_updates_once():
                found_or_checked = True
                break
        except Exception as e:
            app_log(f"Update check attempt {attempt + 1}/2 failed: {type(e).__name__}: {e}")
            if attempt == 0:
                time.sleep(0.2)
    _update_check_done.set()
    app.after(0, _sync_issue_button_state)
    if not found_or_checked and not _pending_update:
        app.after(0, lambda: flash("GitHub не ответил сразу — проверю снова", DODO))


def _update_watcher_loop():
    while True:
        time.sleep(UPDATE_POLL_INTERVAL_SEC)
        if _pending_update:
            continue
        try:
            app_log("Periodic update poll triggered")
            _check_updates_once()
        except Exception as e:
            app_log(f"Periodic update poll failed: {type(e).__name__}: {e}")


def start_update_watcher():
    global _update_watcher_started
    if not getattr(sys, "frozen", False) or not UPDATE_MANIFEST_URL.strip():
        _update_check_done.set()
        app.after(0, _sync_issue_button_state)
        return
    with _update_watcher_lock:
        if _update_watcher_started:
            return
        _update_watcher_started = True
    app_log(f"Starting update watcher every {UPDATE_POLL_INTERVAL_SEC}s")
    threading.Thread(target=_update_watcher_loop, daemon=True).start()


def _launch_exe_replacement(package_path, target_exe_path):
    app_dir = os.path.dirname(os.path.abspath(target_exe_path))
    target_name = os.path.basename(target_exe_path)
    target_stem = os.path.splitext(target_name)[0]
    temp_root = os.environ.get("TEMP", app_dir)
    unpack_dir = os.path.join(temp_root, "DodoLunch_unpack")
    lock_path = _update_lock_path_for_dir(app_dir)
    log_path = os.path.join(app_dir, "dodo_lunch_update.log")
    bat_path = os.path.join(temp_root, "dodo_lunch_update.bat")
    ps_path = os.path.join(temp_root, "dodo_lunch_copy.ps1")
    pid = os.getpid()

    try:
        with open(lock_path, "w", encoding="utf-8") as lf:
            lf.write(str(pid))
        app_log(f"Created update lock: {lock_path}")
    except Exception as e:
        app_log(f"Failed to create update lock: {e}")

    app_log(f"Preparing replacement: pkg={package_path}, target={target_exe_path}, app_dir={app_dir}, bat={bat_path}, ps={ps_path}")

    ps_lines = [
        "$ErrorActionPreference = 'Stop'",
        f"$src = '{unpack_dir}'",
        f"$dst = '{app_dir}'",
        f"$targetName = '{target_name}'",
        f"$targetStem = '{target_stem}'",
        f"$oldPid = {pid}",
        "",
        "Write-Output ('[PS] Killing oldPid=' + $oldPid + ' and procs=' + $targetStem)",
        "for ($i = 0; $i -lt 50; $i++) {",
        "    Stop-Process -Id $oldPid -Force -ErrorAction SilentlyContinue",
        "    $procs = Get-Process -Name $targetStem -ErrorAction SilentlyContinue",
        "    if (-not $procs) { break }",
        "    $procs | ForEach-Object { Write-Output ('[PS] Stopping proc PID=' + $_.Id + ' Path=' + $_.Path); Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }",
        "    Start-Sleep -Milliseconds 120",
        "}",
        "$rem = Get-Process -Name $targetStem -ErrorAction SilentlyContinue",
        "if ($rem) { Write-Output ('[PS] WARNING remaining procs count=' + @($rem).Count) } else { Write-Output '[PS] All old procs stopped' }",
        "Start-Sleep -Milliseconds 150",
        "",
        "if (Test-Path (Join-Path $src 'DodoLunch\\DodoLunch.exe')) {",
        "    $src = Join-Path $src 'DodoLunch'",
        "}",
        "Write-Output ('[PS] Source dir=' + $src + ' -> Dest dir=' + $dst)",
        "",
        "$srcExe = Join-Path $src $targetName",
        "$srcInternal = Join-Path $src '_internal'",
        "if (-not (Test-Path $srcExe)) {",
        "    throw 'Unpacked exe not found'",
        "}",
        "$sInfo = Get-Item -LiteralPath $srcExe",
        "Write-Output ('[PS] SRC_EXE: ' + $sInfo.FullName + ' | ' + $sInfo.LastWriteTime + ' | ' + $sInfo.Length)",
        "",
        "$dstInternal = Join-Path $dst '_internal'",
        "if (Test-Path $srcInternal) {",
        "    if (-not (Test-Path $dstInternal)) {",
        "        New-Item -ItemType Directory -Path $dstInternal -Force | Out-Null",
        "    }",
        "    Get-ChildItem -LiteralPath $srcInternal -Force | ForEach-Object {",
        "        if ($_.Name -ne 'service_key.json' -and $_.Name -ne 'token_cache.json' -and $_.Name -ne 'config.json') {",
        "            Copy-Item -LiteralPath $_.FullName -Destination $dstInternal -Recurse -Force -ErrorAction Stop",
        "        }",
        "    }",
        "    Write-Output '[PS] _internal copied'",
        "}",
        "",
        "Get-ChildItem -LiteralPath $src -Force | ForEach-Object {",
        "    if ($_.Name -ne '_internal' -and $_.Name -ne $targetName -and $_.Name -ne 'service_key.json' -and $_.Name -ne 'token_cache.json' -and $_.Name -ne 'config.json') {",
        "        Copy-Item -LiteralPath $_.FullName -Destination $dst -Recurse -Force -ErrorAction Stop",
        "    }",
        "}",
        "Write-Output '[PS] Root extra files copied'",
        "",
        "$dstExe = Join-Path $dst $targetName",
        "$stageExe = Join-Path $dst ($targetName + '.new')",
        "Copy-Item -LiteralPath $srcExe -Destination $stageExe -Force -ErrorAction Stop",
        "Move-Item -LiteralPath $stageExe -Destination $dstExe -Force -ErrorAction Stop",
        "$info = Get-Item -LiteralPath $dstExe",
        "Write-Output ('UPDATED_EXE: ' + $info.FullName + ' | ' + $info.LastWriteTime + ' | ' + $info.Length)",
    ]

    bat_lines = [
        "@echo off",
        "chcp 65001 >nul",
        "setlocal EnableExtensions",
        f'set "APP_DIR={app_dir}"',
        f'set "TARGET_NAME={target_name}"',
        f'set "PKG_PATH={package_path}"',
        f'set "UNPACK_DIR={unpack_dir}"',
        f'set "LOCK_FILE={lock_path}"',
        f'set "PS_SCRIPT={ps_path}"',
        f'set "LOG_FILE={log_path}"',
        f'set "OLD_PID={pid}"',
        'echo [%date% %time%] Start update PID=%OLD_PID% > "%LOG_FILE%"',
        'if not exist "%PKG_PATH%" (',
        '    echo [%date% %time%] ERROR: Package missing >> "%LOG_FILE%"',
        '    goto cleanup',
        ')',
        'powershell -NoProfile -ExecutionPolicy Bypass -Command "for($i=0;$i -lt 40;$i++){ if(-not (Get-Process -Id %OLD_PID% -ErrorAction SilentlyContinue)){ break }; Start-Sleep -Milliseconds 120 }" >> "%LOG_FILE%" 2>&1',
        'taskkill /PID %OLD_PID% /F >nul 2>&1',
        'taskkill /IM "%TARGET_NAME%" /F >nul 2>&1',
        'echo [%date% %time%] OLD_PID=%OLD_PID% ready for replacement >> "%LOG_FILE%"',
        'if exist "%UNPACK_DIR%" rmdir /s /q "%UNPACK_DIR%" >nul 2>&1',
        'mkdir "%UNPACK_DIR%" >nul 2>&1',
        'echo [%date% %time%] Expanding archive %PKG_PATH% >> "%LOG_FILE%"',
        'powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference=\'Stop\'; Expand-Archive -LiteralPath \'%PKG_PATH%\' -DestinationPath \'%UNPACK_DIR%\' -Force" >> "%LOG_FILE%" 2>&1',
        'if errorlevel 1 (',
        '    echo [%date% %time%] ERROR: Expand-Archive failed >> "%LOG_FILE%"',
        '    goto cleanup',
        ')',
        'set /a COPY_TRIES=0',
        ':try_copy',
        'echo [%date% %time%] Running PS copy attempt #%COPY_TRIES% >> "%LOG_FILE%"',
        'powershell -NoProfile -ExecutionPolicy Bypass -File "%PS_SCRIPT%" >> "%LOG_FILE%" 2>&1',
        'if errorlevel 1 (',
        '    set /a COPY_TRIES+=1',
        '    echo [%date% %time%] Retry copy #%COPY_TRIES% failed >> "%LOG_FILE%"',
        '    if %COPY_TRIES% GEQ 40 (',
        '        echo [%date% %time%] ERROR: Copy files failed after retries >> "%LOG_FILE%"',
        '        goto cleanup',
        '    )',
        '    taskkill /IM "%TARGET_NAME%" /F >nul 2>&1',
        '    ping -n 1 127.0.0.1 >nul',
        '    goto try_copy',
        ')',
        'if exist "%LOCK_FILE%" del /f /q "%LOCK_FILE%" >nul 2>&1',
        'echo [%date% %time%] Auto-launching updated %APP_DIR%\\%TARGET_NAME% >> "%LOG_FILE%"',
        'start "" /D "%APP_DIR%" "%APP_DIR%\\%TARGET_NAME%"',
        'echo [%date% %time%] Update finished and auto-restarted >> "%LOG_FILE%"',
        'goto finish',
        ':cleanup',
        'if exist "%LOCK_FILE%" del /f /q "%LOCK_FILE%" >nul 2>&1',
        'if exist "%APP_DIR%\\%TARGET_NAME%" start "" /D "%APP_DIR%" "%APP_DIR%\\%TARGET_NAME%"',
        ':finish',
        'if exist "%UNPACK_DIR%" rmdir /s /q "%UNPACK_DIR%" >nul 2>&1',
        'if exist "%PKG_PATH%" del /f /q "%PKG_PATH%" >nul 2>&1',
        'if exist "%PS_SCRIPT%" del /f /q "%PS_SCRIPT%" >nul 2>&1',
        'del /f /q "%~f0" >nul 2>&1',
        'endlocal',
    ]

    with open(ps_path, "w", encoding="utf-8") as f:
        f.write("\r\n".join(ps_lines))

    with open(bat_path, "w", encoding="utf-8") as f:
        f.write("\r\n".join(bat_lines))

    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.Popen(
        ["cmd.exe", "/c", bat_path],
        cwd=app_dir,
        creationflags=creationflags,
        close_fds=True,
    )
    app_log(f"Spawned updater cmd PID={proc.pid}")


def _download_archive_once(exe_url, tmp_pkg, remote_ver):
    t0 = time.perf_counter()
    ver_tag = f" ({remote_ver})" if remote_ver else ""
    app_log(f"Downloading archive for {remote_ver}: {exe_url} -> {tmp_pkg}")
    if exe_url.lower().startswith("file://"):
        src_path = exe_url[7:].lstrip("/")
        with open(src_path, "rb") as src_f, open(tmp_pkg, "wb") as dst_f:
            dst_f.write(src_f.read())
        app_log(f"Copied local file:// archive in {(time.perf_counter()-t0)*1000:.0f} ms")
        app.after(
            0,
            lambda vt=ver_tag: _flash_sticky(f"Готово{vt} — перезапуск…", SUCCESS),
        )
        return
    if os.path.exists(exe_url):
        with open(exe_url, "rb") as src_f, open(tmp_pkg, "wb") as dst_f:
            dst_f.write(src_f.read())
        app_log(f"Copied local archive in {(time.perf_counter()-t0)*1000:.0f} ms")
        app.after(
            0,
            lambda vt=ver_tag: _flash_sticky(f"Готово{vt} — перезапуск…", SUCCESS),
        )
        return

    with requests.get(exe_url, stream=True, timeout=(15, 120)) as r:
        r.raise_for_status()
        total_size = int(r.headers.get("Content-Length") or 0)
        downloaded = 0
        last_pct = 0
        with open(tmp_pkg, "wb") as dst_f:
            for chunk in r.iter_content(chunk_size=524288):
                if chunk:
                    dst_f.write(chunk)
                    downloaded += len(chunk)
                    if total_size > 0:
                        pct = min(100, int(downloaded * 100 / total_size))
                        if pct == 100:
                            last_pct = 100
                            app.after(
                                0,
                                lambda vt=ver_tag: _flash_sticky(
                                    f"Готово{vt} — перезапуск…", SUCCESS
                                ),
                            )
                        elif pct >= last_pct + 15:
                            last_pct = pct
                            app.after(
                                0,
                                lambda p=pct, vt=ver_tag: _flash_sticky(
                                    f"Скачиваю{vt}: {p}%", BLUE
                                ),
                            )
        if total_size <= 0:
            app.after(
                0,
                lambda vt=ver_tag: _flash_sticky(
                    f"Готово{vt} — перезапуск…", SUCCESS
                ),
            )
    app_log(f"Downloaded {downloaded} bytes (total_size={total_size}) in {(time.perf_counter()-t0)*1000:.0f} ms")


def apply_pending_update():
    global _app_update_busy
    if not getattr(sys, "frozen", False) or not _pending_update:
        app_log("apply_pending_update ignored (not frozen or no _pending_update)")
        return

    with _writes_lock:
        rem = _pending_writes
    if rem > 0:
        app_log(f"apply_pending_update deferred due to _pending_writes={rem}")
        flash(f"Сохраняю данные ({rem})…", DODO)
        return

    with _app_update_lock:
        if _app_update_busy:
            return
        _app_update_busy = True

    remote_ver = _pending_update["version"]
    exe_url = _pending_update["exe_url"]
    ver_tag = f" ({remote_ver})" if remote_ver else ""
    app_log(f"User triggered update to {remote_ver} from {exe_url}")
    _set_update_only_mode(True)
    btn_app_update.configure(state="disabled", text="Скачиваю…")
    _flash_sticky(f"Скачиваю{ver_tag}: 0%", BLUE)

    def worker():
        global _app_update_busy
        temp_root = os.environ.get("TEMP", BASE_DIR)
        tmp_pkg = os.path.join(temp_root, "DodoLunch_update.zip")
        keep_busy_for_restart = False
        try:
            last_err = None
            for attempt in range(2):
                try:
                    _download_archive_once(exe_url, tmp_pkg, remote_ver)
                    last_err = None
                    break
                except Exception as e:
                    last_err = e
                    app_log(f"Download attempt {attempt + 1}/2 failed: {type(e).__name__}: {e}")
                    try:
                        if os.path.exists(tmp_pkg):
                            os.remove(tmp_pkg)
                    except Exception:
                        pass
                    if attempt == 0:
                        app.after(
                            0,
                            lambda vt=ver_tag: _flash_sticky(
                                f"Повтор загрузки{vt}…", BLUE
                            ),
                        )
                        time.sleep(0.35)
            if last_err is not None:
                raise last_err

            if not os.path.exists(tmp_pkg) or os.path.getsize(tmp_pkg) < 100_000:
                raise RuntimeError("Скачанный архив повреждён или пуст")

            keep_busy_for_restart = True

            def restart_ui():
                app_log("restart_ui: launching replacement and scheduling exit")
                btn_app_update.configure(text="Перезапуск…")
                _flash_sticky(f"Готово{ver_tag} — перезапуск…", SUCCESS)
                _launch_exe_replacement(tmp_pkg, sys.executable)

                def _do_destroy():
                    app_log("Executing app.destroy() and os._exit(0)")
                    try:
                        app.destroy()
                    except Exception:
                        pass
                    os._exit(0)

                app.after(650, _do_destroy)

            app.after(0, restart_ui)

        except Exception as e:
            app_log(f"Update worker failed: {type(e).__name__}: {e}")
            try:
                if os.path.exists(tmp_pkg):
                    os.remove(tmp_pkg)
            except Exception:
                pass

            def err_ui():
                _set_update_only_mode(True)
                show_update_button(remote_ver)
                _flash_sticky("Ошибка обновления. Проверьте интернет и повторите", DANGER_TEXT)

            app.after(0, err_ui)
        finally:
            if not keep_busy_for_restart:
                with _app_update_lock:
                    _app_update_busy = False

    threading.Thread(target=worker, daemon=True).start()


def _apply_write_lock_ui(locked):
    try:
        btn_reload.configure(state="disabled" if locked else "normal")
    except tk.TclError:
        pass


def enqueue_write(task_fn):
    global _pending_writes
    with _writes_lock:
        _pending_writes += 1
        rem = _pending_writes
    app.after(0, lambda l=(rem > 0): _apply_write_lock_ui(l))
    write_queue.put(task_fn)


def write_worker():
    global _pending_writes
    while True:
        task_fn = write_queue.get()
        try:
            task_fn()
        except Exception as e:
            app.after(0, lambda err=e: flash(
                f"Ошибка записи: {err}. Нажмите «Обновить данные»", DANGER_TEXT))
        finally:
            with _writes_lock:
                _pending_writes = max(0, _pending_writes - 1)
                rem = _pending_writes
            app.after(0, lambda l=(rem > 0): _apply_write_lock_ui(l))
            write_queue.task_done()


def request_close():
    if _block_if_update_required():
        return
    with _writes_lock:
        rem = _pending_writes
    if rem > 0:
        _apply_write_lock_ui(True)
        flash(f"Идёт запись в таблицу ({rem}) — закрытие заблокировано", DODO)
        return
    close_person_dropdown()
    app_log("request_close -> app.destroy() + os._exit(0)")
    try:
        app.destroy()
    except Exception:
        pass
    os._exit(0)


def _load_cached_token():
    if not os.path.exists(TOKEN_CACHE_FILE):
        return None, 0.0
    try:
        with open(TOKEN_CACHE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        token = data.get("token")
        exp_ts = float(data.get("exp_ts", 0))
        if token and time.time() < exp_ts - 60:
            return token, exp_ts
    except Exception:
        pass
    return None, 0.0


def _save_cached_token(creds):
    try:
        if not creds.token:
            return 0.0
        exp_ts = time.time() + 3300
        if creds.expiry:
            exp = creds.expiry
            if exp.tzinfo is None:
                exp = exp.replace(tzinfo=timezone.utc)
            exp_ts = exp.timestamp()
        with open(TOKEN_CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump({"token": creds.token, "exp_ts": exp_ts}, f)
        return exp_ts
    except Exception:
        return time.time() + 3300


def _attach_session_timeout(session):
    orig_request = session.request

    def request_with_timeout(*args, **kwargs):
        kwargs.setdefault("timeout", HTTP_TIMEOUT_SEC)
        return orig_request(*args, **kwargs)

    session.request = request_with_timeout


def _init_session(force_fresh=False):
    global api_session, _token_exp_ts
    with _session_lock:
        if api_session is None:
            api_session = AuthorizedSession(None)
            _attach_session_timeout(api_session)

        if not force_fresh:
            cached_token, exp_ts = _load_cached_token()
            if cached_token:
                creds = Credentials(token=cached_token, scopes=SCOPES)
                api_session.credentials = creds
                _token_exp_ts = exp_ts
                return

        try:
            if os.path.exists(TOKEN_CACHE_FILE):
                os.remove(TOKEN_CACHE_FILE)
        except Exception:
            pass

        creds = service_account.Credentials.from_service_account_file(
            KEY_FILE, scopes=SCOPES
        )
        creds.refresh(Request())
        _token_exp_ts = _save_cached_token(creds)
        api_session.credentials = creds


def _api_request(method, url, retries=2, **kwargs):
    if time.time() >= _token_exp_ts - 60:
        _init_session(force_fresh=True)

    last_err = None
    for attempt in range(retries + 1):
        try:
            resp = api_session.request(method, url, **kwargs)
            if resp.status_code == 401:
                _init_session(force_fresh=True)
                resp = api_session.request(method, url, **kwargs)
            resp.raise_for_status()
            return resp.json()
        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            last_err = e
            if attempt < retries:
                continue
            raise last_err


def _api_batch_get(ranges):
    return _api_request(
        "GET",
        f"{SHEETS_API}/values:batchGet",
        params={"ranges": ranges},
    )


def _api_batch_update(data_items):
    return _api_request(
        "POST",
        f"{SHEETS_API}/values:batchUpdate",
        json={
            "valueInputOption": "RAW",
            "data": data_items,
        },
    )


def _api_append_row(range_name, row_values):
    return _api_request(
        "POST",
        f"{SHEETS_API}/values/{range_name}:append",
        params={"valueInputOption": "RAW", "insertDataOption": "INSERT_ROWS"},
        json={"values": [row_values]},
    )


def _ensure_sh():
    global sh
    with _sh_lock:
        if sh is None:
            if time.time() >= _token_exp_ts - 60:
                _init_session(force_fresh=True)
            gc = gspread.Client(auth=api_session.credentials, session=api_session)
            sh = gc.open_by_key(SHEET_KEY)
        return sh


def get_ws(name):
    ws = ws_cache.get(name)
    if ws is None:
        ws = _ensure_sh().worksheet(name)
        ws_cache[name] = ws
    return ws


def _sync_journal_header_if_needed():
    try:
        vals = _api_batch_get(["Журнал!A1:G1"]).get("valueRanges", [{}])[0].get("values", [])
        if vals and len(vals[0]) >= 6 and [str(c).strip() for c in vals[0][:6]] == JOURNAL_HEADER[:6]:
            if len(vals[0]) < 7 or not str(vals[0][6]).strip():
                _api_batch_update([{
                    "range": "Журнал!G1:G1",
                    "values": [["Статус"]],
                }])
    except Exception:
        pass


def _sync_info_tab_if_needed():
    try:
        expected = [[line] for line in INFO_MEMO.splitlines()]
        vals = _api_batch_get(["info!A:A"]).get("valueRanges", [{}])[0].get("values", [])
        current = [[str(r[0]) if r else ""] for r in vals]
        while current and current[-1] == [""]:
            current.pop()
        exp_trimmed = list(expected)
        while exp_trimmed and exp_trimmed[-1] == [""]:
            exp_trimmed.pop()
        if current != exp_trimmed:
            ws = get_ws("info")
            ws.clear()
            ws.update(values=expected, range_name="A1")
            app_log("Updated 'info' worksheet from INFO_MEMO")
    except Exception as e:
        app_log(f"_sync_info_tab_if_needed warning: {e}")


def init_backend():
    global _init_busy
    with _init_lock:
        if _init_busy:
            return
        _init_busy = True

    t0 = time.perf_counter()
    app_log("init_backend started")
    try:
        if not os.path.exists(KEY_FILE):
            app_log(f"KEY_FILE missing: {KEY_FILE}")
            app.after(0, lambda: flash(
                f"Не найден ключ {os.path.basename(KEY_FILE)} рядом с программой", DANGER_TEXT))
            return

        _init_session(force_fresh=False)
        app_log(f"Session initialized in {(time.perf_counter()-t0)*1000:.0f} ms")

        try:
            load_all(cleanup=False)
        except Exception as e:
            resp = getattr(e, "response", None)
            if resp is not None and resp.status_code == 400:
                _ensure_sh()
                ensure_tabs()
                load_all(cleanup=False)
            else:
                raise

        _ready.set()
        app_log(f"Backend ready in {(time.perf_counter()-t0)*1000:.0f} ms")

        def done():
            refresh_date()
            refresh_names()
            update_counters()
            if not _pending_update and not _update_lock_active:
                flash("Готово к работе", SUCCESS)

        app.after(0, done)

        try:
            _sync_journal_header_if_needed()
            _sync_info_tab_if_needed()
        except Exception:
            pass

    except Exception as e:
        app_log(f"init_backend failed after {(time.perf_counter()-t0)*1000:.0f} ms: {type(e).__name__}: {e}")
        app.after(0, lambda err=e: flash(f"Нет связи с таблицей: {err}", DANGER_TEXT))
    finally:
        with _init_lock:
            _init_busy = False


def ensure_tabs():
    book = _ensure_sh()
    headers = {
        "Сотрудники": ["Фамилия", "Имя"],
        "Курьеры": ["Фамилия", "Имя"],
        "Коды": ["Промокод", "Статус", "Кому", "Дата и время"],
        "Журнал": JOURNAL_HEADER,
    }
    for name, head in headers.items():
        try:
            ws = book.worksheet(name)
        except gspread.WorksheetNotFound:
            ws = book.add_worksheet(title=name, rows=200, cols=10)
        ws_cache[name] = ws
        vals = ws.get_all_values()
        if not vals:
            ws.append_row(head)
        elif [str(c).strip() for c in vals[0][:len(head)]] != head:
            try:
                ws.insert_rows(values=[head], row=1)
            except (TypeError, gspread.exceptions.APIError):
                pass

    try:
        info = book.worksheet("info")
        if not info.get_all_values():
            info.update(values=[[line] for line in INFO_MEMO.splitlines()],
                        range_name="A1")
    except gspread.WorksheetNotFound:
        info = book.add_worksheet(title="info", rows=200, cols=10)
        info.update(values=[[line] for line in INFO_MEMO.splitlines()],
                    range_name="A1")


def parse_staff(rows):
    out = []
    for i, r in enumerate(rows):
        if i == 0 and [str(c).strip() for c in r[:2]] == ["Фамилия", "Имя"]:
            continue
        if r and str(r[0]).strip():
            out.append({"row": i + 1,
                        "fam": str(r[0]).strip(),
                        "name": str(r[1]).strip() if len(r) > 1 else ""})
    return out


def parse_codes(rows):
    out = []
    for i, r in enumerate(rows):
        if i == 0 and [str(c).strip() for c in r[:1]] == ["Промокод"]:
            continue
        if r and str(r[0]).strip():
            out.append({"row": i + 1,
                        "code": str(r[0]).strip(),
                        "status": str(r[1]).strip() if len(r) > 1 else "",
                        "who": str(r[2]).strip() if len(r) > 2 else "",
                        "when": str(r[3]).strip() if len(r) > 3 else ""})
    return out


def _is_journal_header_row(row):
    head6 = [str(c).strip() for c in row[:6]]
    return head6 == JOURNAL_HEADER[:6]


def _entry_status(vals):
    st = str(vals[6]).strip().lower() if len(vals) > 6 else ""
    if st:
        return st
    if str(vals[0]).strip().lower() == BROKEN_STATUS:
        return BROKEN_STATUS
    return "выдан"


def _entry_category(vals):
    cat = str(vals[0]).strip()
    if cat.lower() == BROKEN_STATUS:
        return ""
    return cat


def parse_journal(rows):
    out = []
    if not rows:
        return out
    start = 1 if _is_journal_header_row(rows[0]) else 0
    for i in range(start, len(rows)):
        r = rows[i]
        if any(str(c).strip() for c in r):
            padded = (list(r) + [""] * 7)[:7]
            if padded[0].strip().lower() == BROKEN_STATUS and not padded[6].strip():
                padded[6] = BROKEN_STATUS
                padded[0] = ""
            out.append({"row": i + 1, "vals": padded})
    return out


def _schedule_anomaly_cleanup(raw_code_rows, parsed_codes, parsed_journal):
    journal_codes = {
        str(e["vals"][3]).strip()
        for e in parsed_journal
        if len(e["vals"]) > 3 and str(e["vals"][3]).strip()
    }
    clean_updates = []

    for idx, r in enumerate(raw_code_rows):
        if idx == 0 and [str(c).strip() for c in r[:1]] == ["Промокод"]:
            continue
        padded = (list(r) + ["", "", "", ""])[:4]
        code_val = str(padded[0]).strip()
        tail = [str(x).strip() for x in padded[1:4]]
        if not code_val and any(tail):
            clean_updates.append({"range": f"Коды!B{idx + 1}:D{idx + 1}",
                                  "values": [["", "", ""]]})

    for c in parsed_codes:
        st = str(c["status"]).strip()
        who = str(c["who"]).strip()
        when = str(c["when"]).strip()
        code_str = str(c["code"]).strip()

        if st.lower() == BROKEN_STATUS:
            continue

        has_any = any((st, who, when))
        is_marked_used = st.lower() == "выдан"

        if has_any and (not is_marked_used or not who or not when or code_str not in journal_codes):
            c.update(status="", who="", when="")
            clean_updates.append({"range": f"Коды!B{c['row']}:D{c['row']}",
                                  "values": [["", "", ""]]})

    if clean_updates and api_session is not None:
        def cleanup_task():
            _api_batch_update(clean_updates)

        enqueue_write(cleanup_task)


def load_all(cleanup=False, only_dynamic=False):
    if only_dynamic:
        ranges = ["Коды!A:D", "Журнал!A:G"]
        parsers = (
            ("Коды", parse_codes),
            ("Журнал", parse_journal),
        )
    else:
        ranges = [
            "Сотрудники!A:B",
            "Курьеры!A:B",
            "Коды!A:D",
            "Журнал!A:G",
        ]
        parsers = (
            ("Сотрудники", parse_staff),
            ("Курьеры", parse_staff),
            ("Коды", parse_codes),
            ("Журнал", parse_journal),
        )

    resp = _api_batch_get(ranges)
    value_ranges = resp.get("valueRanges", [])

    raw_map = {}
    for (name, parser), vr in zip(parsers, value_ranges):
        vals = vr.get("values", [])
        raw_map[name] = vals
        state[name] = parser(vals)

    if cleanup:
        _schedule_anomaly_cleanup(raw_map.get("Коды", []), state["Коды"], state["Журнал"])


def reload_async(after_ok=None):
    if _block_if_update_required():
        return
    if not _ready.is_set():
        flash("Переподключаюсь к таблице…", BLUE)
        threading.Thread(target=init_backend, daemon=True).start()
        return

    with _writes_lock:
        rem = _pending_writes
    if rem > 0:
        flash(f"Подождите, сохраняю в таблицу (осталось: {rem})…", DODO)
        return

    flash("Обновляю данные…", BLUE)

    def job():
        try:
            load_all(cleanup=True, only_dynamic=False)

            def done():
                refresh_date()
                refresh_names()
                update_counters()
                if history_alive():
                    rebuild_history_list()
                flash("Данные обновлены", SUCCESS)
                if after_ok:
                    after_ok()

            app.after(0, done)
        except Exception as e:
            app.after(0, lambda err=e: flash(f"Ошибка обновления: {err}", DANGER_TEXT))

    threading.Thread(target=job, daemon=True).start()


def work_day(now):
    d = now if now.hour >= CUTOFF_HOUR else now - timedelta(days=1)
    return d.date().isoformat()


def norm_wd(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if hasattr(v, "isoformat") and not isinstance(v, str):
        return v.isoformat()
    s = str(v).strip()
    m = re.match(r"^(\d{1,2})[./](\d{1,2})[./](\d{4})", s)
    if m:
        d, mo, y = m.groups()
        return f"{y}-{int(mo):02d}-{int(d):02d}"
    return s[:10]


def is_free(st):
    return str(st).strip().lower() in ("свободен", "")


def update_counters():
    try:
        free_cnt = sum(1 for c in state["Коды"] if is_free(c["status"]))
        broken_cnt = sum(1 for c in state["Коды"]
                         if str(c["status"]).strip().lower() == BROKEN_STATUS)
        wd = work_day(datetime.now())
        day_cnt = sum(1 for e in state["Журнал"]
                      if _entry_status(e["vals"]) != BROKEN_STATUS and norm_wd(e["vals"][5]) == wd)
        color = DANGER_TEXT if free_cnt == 0 else (DODO if free_cnt <= 5 else MUTED)
        broken_part = f"  •  Не работают: {broken_cnt}" if broken_cnt > 0 else ""
        counter_label.configure(
            text=f"Свободно: {free_cnt}  •  За смену: {day_cnt}{broken_part}",
            text_color=color,
        )
    except tk.TclError:
        pass


def refresh_date():
    try:
        date_label.configure(text=today_str())
    except tk.TclError:
        pass


def _tick_date():
    refresh_date()
    app.after(60_000, _tick_date)


# ---------- СТАТУСНАЯ СТРОКА С ТАЙМЕРОМ ----------
_flash_job = [None]
_RESETTABLE_RESULT_TEXTS = (
    "Промокод отменён",
    "Отмечено как неработающий промокод",
)


def flash(text, color=TEXT, reset_result=False):
    if _pending_update or _update_lock_active or _app_update_busy:
        return
    if _flash_job[0] is not None:
        try:
            app.after_cancel(_flash_job[0])
        except Exception:
            pass
        _flash_job[0] = None
    status_label.configure(text=text, text_color=color)
    if text:
        def clear():
            if _pending_update or _update_lock_active or _app_update_busy:
                _flash_job[0] = None
                return
            status_label.configure(text="")
            if reset_result and result_label.cget("text") in _RESETTABLE_RESULT_TEXTS:
                result_label.configure(text="—", font=F_CODE, text_color=MUTED)
            _flash_job[0] = None

        _flash_job[0] = app.after(STATUS_TTL_MS, clear)


# ---------- ВЫПАДАЮЩИЙ СПИСОК DODO IS С ПРОКРУТКОЙ ----------
DISABLED_TAG = "  (уже выдан сегодня)"
_disabled_people = set()
_selected_person_text = ""
_dropdown_items = []
_dropdown_frame = None
_dropdown_click_bind_id = None


def clean_person_name(val):
    s = str(val or "").strip()
    if s.endswith(DISABLED_TAG):
        s = s[:-len(DISABLED_TAG)].strip()
    return s


def _set_selected_person_display(target_text):
    global _selected_person_text
    _selected_person_text = str(target_text or "")
    try:
        person_picker_btn.configure(
            text=_selected_person_text or "Нет доступных людей",
            text_color=TEXT if _selected_person_text else MUTED,
        )
    except tk.TclError:
        pass


def close_person_dropdown():
    global _dropdown_frame, _dropdown_click_bind_id
    if _dropdown_click_bind_id is not None:
        try:
            app.unbind("<Button-1>", _dropdown_click_bind_id)
        except tk.TclError:
            pass
        _dropdown_click_bind_id = None
    if _dropdown_frame is not None:
        try:
            if _dropdown_frame.winfo_exists():
                _dropdown_frame.destroy()
        except tk.TclError:
            pass
        _dropdown_frame = None
    try:
        person_picker_btn.configure(border_color=BORDER)
    except tk.TclError:
        pass


def _select_from_dropdown(item_text):
    cleaned = clean_person_name(item_text)
    close_person_dropdown()
    if not cleaned:
        return
    if cleaned in _disabled_people:
        flash(f"{cleaned}: промокод сегодня уже выдан", DODO)
        return
    _set_selected_person_display(cleaned)
    on_person_changed(cleaned)


def toggle_person_dropdown():
    global _dropdown_frame, _dropdown_click_bind_id
    if _block_if_update_required():
        return
    if _dropdown_frame is not None and _dropdown_frame.winfo_exists():
        close_person_dropdown()
        return
    if not _dropdown_items:
        return

    close_person_dropdown()

    try:
        person_picker_btn.configure(border_color=BLUE)
        app.update_idletasks()
        px = person_picker_btn.winfo_rootx() - app.winfo_rootx()
        py = person_picker_btn.winfo_rooty() - app.winfo_rooty() + person_picker_btn.winfo_height() + 4
        pw = person_picker_btn.winfo_width()
    except tk.TclError:
        return

    vis_count = min(len(_dropdown_items), DROPDOWN_MAX_VISIBLE)
    row_h = 34
    list_h = max(row_h + 8, vis_count * row_h + 8)

    outer = ctk.CTkFrame(
        app,
        fg_color=CARD,
        corner_radius=12,
        border_width=1,
        border_color=BLUE,
        width=pw,
        height=list_h + 8,
    )
    outer.place(x=px, y=py)
    outer.lift()
    _dropdown_frame = outer

    scroll = ctk.CTkScrollableFrame(
        outer,
        fg_color=CARD,
        corner_radius=10,
        width=max(180, pw - 22),
        height=list_h,
        scrollbar_button_color="#D1D5DB",
        scrollbar_button_hover_color="#9CA3AF",
    )
    scroll.pack(fill="both", expand=True, padx=4, pady=4)

    current_clean = clean_person_name(_selected_person_text)

    for item in _dropdown_items:
        raw_name = clean_person_name(item)
        is_disabled = raw_name in _disabled_people
        is_active = (raw_name == current_clean) and not is_disabled

        row_btn = ctk.CTkButton(
            scroll,
            text=item,
            height=30,
            corner_radius=8,
            anchor="w",
            font=(FONT_FAMILY, 13, "bold") if is_active else F_ROW,
            fg_color="#EFF6FF" if is_active else "transparent",
            hover_color=CARD if is_disabled else ("#DBEAFE" if is_active else BG),
            text_color=MUTED if is_disabled else (BLUE if is_active else TEXT),
            command=lambda val=item: _select_from_dropdown(val),
        )
        row_btn.pack(fill="x", padx=2, pady=1)

    def _on_outside_click(event):
        w_hit = event.widget
        while w_hit is not None:
            if w_hit is outer or w_hit is person_picker_btn:
                return
            w_hit = getattr(w_hit, "master", None)
        close_person_dropdown()

    _dropdown_click_bind_id = app.bind("<Button-1>", _on_outside_click, add="+")


def _get_used_today_set(role):
    wd = work_day(datetime.now())
    counts = {}
    for e in state["Журнал"]:
        if _entry_status(e["vals"]) == BROKEN_STATUS:
            continue
        if _entry_category(e["vals"]) == role and norm_wd(e["vals"][5]) == wd:
            person = f"{e['vals'][1]} {e['vals'][2]}".strip()
            counts[person] = counts.get(person, 0) + 1
    return {p for p, cnt in counts.items() if cnt >= MAX_CODES_PER_DAY}


def refresh_names(preferred_person=None, keep_used=False):
    global _disabled_people, _last_issued_person, _dropdown_items
    close_person_dropdown()
    role = cat_var.get()
    person_label.configure(
        text="Выбери сотрудника" if role == "Сотрудник" else "Выбери курьера"
    )

    prev = clean_person_name(preferred_person if preferred_person is not None else _selected_person_text)
    if not prev and keep_used and _last_issued_person:
        prev = _last_issued_person

    _disabled_people = _get_used_today_set(role)

    raw_names = [f"{r['fam']} {r['name']}".strip()
                 for r in state[CAT_SHEET[role]]]

    free_names = [n for n in raw_names if n not in _disabled_people]
    used_names = [f"{n}{DISABLED_TAG}" for n in raw_names if n in _disabled_people]
    _dropdown_items = free_names + used_names

    chosen = ""
    if prev in free_names:
        chosen = prev
    elif keep_used and prev in raw_names:
        chosen = f"{prev}{DISABLED_TAG}"
    elif free_names:
        chosen = free_names[0]
    elif _dropdown_items:
        chosen = _dropdown_items[0]

    _set_selected_person_display(chosen)


def clear_result(keep_issued_person=False):
    global pending_issue, _last_issued_person
    pending_issue = None
    if not keep_issued_person:
        _last_issued_person = None
    hide_quick_actions()
    result_label.configure(text="—", font=F_CODE, text_color=MUTED)
    if _flash_job[0] is not None:
        try:
            app.after_cancel(_flash_job[0])
        except Exception:
            pass
        _flash_job[0] = None
    if not (_pending_update or _update_lock_active or _app_update_busy):
        status_label.configure(text="", text_color=TEXT)


def on_category_switch(_=None):
    global _last_issued_person
    if _block_if_update_required():
        return
    close_person_dropdown()
    _last_issued_person = None
    refresh_names()
    clear_result()


def next_journal_row():
    if state["Журнал"]:
        return state["Журнал"][-1]["row"] + 1
    return 2


def history_alive():
    try:
        return (history_win is not None and history_win.winfo_exists()
                and history_box is not None and history_box.winfo_exists())
    except tk.TclError:
        return False


# ---------- ВЫДАЧА, ОТМЕНА И ПОМЕТКА НЕРАБОЧЕГО КОДА ----------
pending_issue = None


def show_quick_actions():
    quick_actions_row.pack(fill="x", padx=16, pady=(0, 14))


def hide_quick_actions():
    quick_actions_row.pack_forget()


def quick_undo():
    global pending_issue
    if _block_if_update_required():
        return
    if pending_issue is None:
        return
    jrow, code = pending_issue["jrow"], pending_issue["code"]
    pending_issue = None
    hide_quick_actions()
    result_label.configure(text="Промокод отменён",
                           font=(FONT_FAMILY, 16, "bold"),
                           text_color=DANGER_TEXT)
    return_code(jrow, code)


def quick_mark_broken():
    global pending_issue
    if _block_if_update_required():
        return
    if pending_issue is None:
        return
    jrow, code = pending_issue["jrow"], pending_issue["code"]
    person = pending_issue.get("person", "")
    kind = pending_issue.get("kind", "")
    pending_issue = None
    hide_quick_actions()
    result_label.configure(text="Отмечено как неработающий промокод",
                           font=(FONT_FAMILY, 15, "bold"),
                           text_color=DODO)
    mark_code_broken(jrow, code, person_hint=person, kind_hint=kind)


def on_person_changed(choice=None):
    global _last_issued_person
    if _block_if_update_required():
        return
    raw_choice = choice if choice is not None else _selected_person_text
    cleaned = clean_person_name(raw_choice)
    if cleaned in _disabled_people:
        if cleaned == _last_issued_person:
            _set_selected_person_display(f"{cleaned}{DISABLED_TAG}")
            return
        _last_issued_person = None
        refresh_names(preferred_person="")
        flash(f"{cleaned}: промокод сегодня уже выдан", DODO)
        return
    _last_issued_person = None
    _set_selected_person_display(cleaned)
    clear_result()


def _unlock_issue_btn():
    global _issue_busy
    _issue_busy = False
    _sync_issue_button_state()


def issue_code():
    global pending_issue, _issue_busy, _last_issued_person
    if _block_if_update_required():
        return
    close_person_dropdown()
    if not _update_check_done.is_set():
        flash("Проверяю наличие обновлений, подождите…", BLUE)
        return
    if _issue_busy:
        return
    if not _ready.is_set() or api_session is None:
        flash("Подключаюсь к таблице, секунду…", BLUE)
        return

    kind = cat_var.get()
    person = clean_person_name(_selected_person_text)
    if not person:
        flash("Выберите человека из списка", DANGER_TEXT)
        return

    if person in _disabled_people:
        flash(f"{person}: промокод сегодня уже выдан", DODO)
        return

    _issue_busy = True
    pending_issue = None
    hide_quick_actions()
    btn_issue.configure(state="disabled", text="Проверяю…")
    flash("Сверяюсь с таблицей…", BLUE)

    def check_and_prepare():
        try:
            load_all(cleanup=False, only_dynamic=True)
        except Exception:
            def err_ui():
                _unlock_issue_btn()
                flash("Не удалось проверить таблицу. Проверьте интернет и повторите", DANGER_TEXT)
            app.after(0, err_ui)
            return

        def proceed():
            global pending_issue, _last_issued_person
            refresh_names(preferred_person=person)
            update_counters()
            if history_alive():
                rebuild_history_list()

            wd = work_day(datetime.now())
            today = [e for e in state["Журнал"]
                     if _entry_status(e["vals"]) != BROKEN_STATUS
                     and _entry_category(e["vals"]) == kind
                     and f"{e['vals'][1]} {e['vals'][2]}".strip() == person
                     and norm_wd(e["vals"][5]) == wd]
            if len(today) >= MAX_CODES_PER_DAY:
                _unlock_issue_btn()
                flash(f"{person}: промокод сегодня уже выдан", DODO)
                return

            entry = next((c for c in state["Коды"] if is_free(c["status"])), None)
            if entry is None:
                _unlock_issue_btn()
                result_label.configure(text="—", font=F_CODE, text_color=MUTED)
                flash("Свободные коды закончились", DANGER_TEXT)
                return

            now = datetime.now()
            when = now.strftime("%d.%m.%Y %H:%M")
            code = entry["code"]
            code_row = entry["row"]
            parts = person.split()
            fam = parts[0]
            name = parts[1] if len(parts) > 1 else ""

            btn_issue.configure(state="disabled", text="Сохраняю…")
            result_label.configure(text=code, font=F_CODE, text_color=TEXT)
            flash("Сохраняю в таблицу…", BLUE)

            entry.update(status="выдан", who=person, when=when)
            jrow = next_journal_row()
            journal_vals = [kind, fam, name, code, when, wd, "выдан"]
            pending_issue = {"jrow": jrow, "code": code, "person": person, "kind": kind}
            _last_issued_person = person
            state["Журнал"].append({"row": jrow, "vals": journal_vals})

            refresh_names(preferred_person=person, keep_used=True)
            update_counters()
            if history_alive():
                rebuild_history_list()

            def task():
                try:
                    try:
                        _api_batch_update([
                            {
                                "range": f"Коды!B{code_row}:D{code_row}",
                                "values": [["выдан", person, when]],
                            },
                            {
                                "range": f"Журнал!A{jrow}:G{jrow}",
                                "values": [journal_vals],
                            },
                        ])
                    except Exception:
                        _api_batch_update([
                            {
                                "range": f"Коды!B{code_row}:D{code_row}",
                                "values": [["выдан", person, when]],
                            },
                        ])
                        _api_append_row("Журнал!A:G", journal_vals)

                    def done():
                        flash(f"Выдано: {person}", SUCCESS)
                        show_quick_actions()

                    app.after(0, done)
                except Exception as e:
                    app.after(0, lambda err=e: flash(
                        f"Ошибка записи: {err}. Нажмите «Обновить данные»", DANGER_TEXT))
                finally:
                    app.after(0, _unlock_issue_btn)

            enqueue_write(task)

        app.after(0, proceed)

    threading.Thread(target=check_and_prepare, daemon=True).start()


def mark_code_broken(jrow, code, person_hint="", kind_hint=""):
    """Помечает код как 'не работает' на листе Коды и пишет статус в столбик G листа Журнал."""
    global pending_issue, _last_issued_person
    if _block_if_update_required():
        return
    code_str = str(code).strip()

    if result_label.cget("text").strip() == code_str:
        result_label.configure(text="Отмечено как неработающий промокод",
                               font=(FONT_FAMILY, 15, "bold"),
                               text_color=DODO)

    if pending_issue is not None and pending_issue["code"].strip() == code_str:
        pending_issue = None
        _last_issued_person = None
        hide_quick_actions()

    removed_entry = next((e for e in state["Журнал"] if e["row"] == jrow), None)
    if removed_entry is None:
        removed_entry = next(
            (e for e in reversed(state["Журнал"])
             if str(e["vals"][3]).strip() == code_str and _entry_status(e["vals"]) != BROKEN_STATUS),
            None,
        )

    who_full = str(person_hint).strip()
    kind_val = str(kind_hint).strip()
    fam = ""
    name = ""
    if removed_entry is not None:
        vals = removed_entry["vals"]
        if not kind_val:
            kind_val = _entry_category(vals)
        fam = str(vals[1]).strip()
        name = str(vals[2]).strip()
        if not who_full:
            who_full = f"{fam} {name}".strip()
        rem_row = removed_entry["row"]
        state["Журнал"] = [e for e in state["Журнал"] if e["row"] != rem_row]
        for e in state["Журнал"]:
            if e["row"] > rem_row:
                e["row"] -= 1
    elif who_full:
        parts = who_full.split()
        fam = parts[0]
        name = parts[1] if len(parts) > 1 else ""

    if not kind_val:
        kind_val = cat_var.get()

    now = datetime.now()
    when = now.strftime("%d.%m.%Y %H:%M")
    wd = work_day(now)

    code_row = None
    for c in state["Коды"]:
        if c["code"].strip() == code_str:
            code_row = c["row"]
            if not who_full:
                who_full = str(c["who"]).strip()
            c.update(status=BROKEN_STATUS, who=who_full, when=when)
            break

    if who_full and not fam:
        parts = who_full.split()
        fam = parts[0]
        name = parts[1] if len(parts) > 1 else ""

    new_jrow = next_journal_row()
    broken_journal_vals = [kind_val, fam, name, code_str, when, wd, BROKEN_STATUS]
    state["Журнал"].append({"row": new_jrow, "vals": broken_journal_vals})

    _last_issued_person = None
    refresh_names(preferred_person=who_full or None)
    update_counters()
    if history_alive():
        rebuild_history_list()
    flash(f"Код {code_str}: не работает, сохраняю…", DODO)

    def task():
        try:
            _sync_journal_header_if_needed()

            col_dg = _api_batch_get(["Журнал!D:G"]).get("valueRanges", [{}])[0].get("values", [])
            real_row = None
            if (jrow - 1 < len(col_dg)
                    and len(col_dg[jrow - 1]) > 0
                    and str(col_dg[jrow - 1][0]).strip() == code_str):
                row_st = str(col_dg[jrow - 1][3]).strip().lower() if len(col_dg[jrow - 1]) > 3 else ""
                if row_st != BROKEN_STATUS:
                    real_row = jrow
            else:
                for idx in range(len(col_dg) - 1, -1, -1):
                    rv = col_dg[idx]
                    if rv and str(rv[0]).strip() == code_str:
                        row_st = str(rv[3]).strip().lower() if len(rv) > 3 else ""
                        if row_st != BROKEN_STATUS:
                            real_row = idx + 1
                            break
            if real_row is not None:
                get_ws("Журнал").delete_rows(real_row)

            target_row = code_row
            if target_row is None:
                resp = _api_batch_get(["Коды!A:A"])
                col_a = resp.get("valueRanges", [{}])[0].get("values", [])
                for idx, row_vals in enumerate(col_a):
                    if row_vals and str(row_vals[0]).strip() == code_str:
                        target_row = idx + 1
                        break

            if target_row is not None:
                _api_batch_update([{
                    "range": f"Коды!B{target_row}:D{target_row}",
                    "values": [[BROKEN_STATUS, who_full, when]],
                }])
            _api_append_row("Журнал!A:G", broken_journal_vals)

            app.after(0, lambda: flash(
                f"Код {code_str} записан в отчёт как неработающий", SUCCESS, reset_result=True))
        except Exception as e:
            app.after(0, lambda err=e: flash(
                f"Ошибка записи: {err}. Нажмите «Обновить данные»", DANGER_TEXT))

    enqueue_write(task)


def return_code(jrow, code):
    global pending_issue, _last_issued_person
    if _block_if_update_required():
        return
    code_str = str(code).strip()

    if result_label.cget("text").strip() == code_str:
        result_label.configure(text="—", font=F_CODE, text_color=MUTED)

    if pending_issue is not None:
        if pending_issue["code"].strip() == code_str:
            pending_issue = None
            _last_issued_person = None
            hide_quick_actions()
        elif pending_issue["jrow"] > jrow:
            pending_issue["jrow"] -= 1

    state["Журнал"] = [e for e in state["Журнал"] if e["row"] != jrow]
    for e in state["Журнал"]:
        if e["row"] > jrow:
            e["row"] -= 1

    code_row = None
    for c in state["Коды"]:
        if c["code"].strip() == code_str:
            code_row = c["row"]
            c.update(status="", who="", when="")
            break

    refresh_names()
    update_counters()
    if history_alive():
        rebuild_history_list()
    flash(f"Код {code} возвращён, сохраняю…", BLUE)

    def task():
        try:
            col_d = _api_batch_get(["Журнал!D:D"]).get("valueRanges", [{}])[0].get("values", [])
            real_row = None
            if jrow - 1 < len(col_d) and col_d[jrow - 1] and str(col_d[jrow - 1][0]).strip() == code_str:
                real_row = jrow
            else:
                for idx, rv in enumerate(col_d):
                    if rv and str(rv[0]).strip() == code_str:
                        real_row = idx + 1
            if real_row is not None:
                get_ws("Журнал").delete_rows(real_row)
            target_row = code_row
            if target_row is None:
                resp = _api_batch_get(["Коды!A:A"])
                col_a = resp.get("valueRanges", [{}])[0].get("values", [])
                for idx, row_vals in enumerate(col_a):
                    if row_vals and str(row_vals[0]).strip() == code_str:
                        target_row = idx + 1
                        break
            if target_row is not None:
                _api_batch_update([{
                    "range": f"Коды!B{target_row}:D{target_row}",
                    "values": [["", "", ""]],
                }])
            app.after(0, lambda: flash(
                f"Код {code} возвращён", SUCCESS, reset_result=True))
        except Exception as e:
            app.after(0, lambda err=e: flash(
                f"Ошибка записи: {err}. Нажмите «Обновить данные»", DANGER_TEXT))

    enqueue_write(task)


# ---------- ДИАЛОГИ: ИСТОРИЯ И ПАМЯТКА ----------
def rebuild_history_list():
    for w in history_box.winfo_children():
        w.destroy()

    entries = list(reversed(state["Журнал"]))[:HISTORY_LIMIT]
    if not entries:
        ctk.CTkLabel(history_box, text="Выдач пока нет",
                     font=F_SMALL, text_color=MUTED).pack(pady=20)
    else:
        for e in entries:
            vals = e["vals"]
            kind = _entry_category(vals) or "—"
            fam, name, code, when = vals[1], vals[2], vals[3], vals[4]
            who = f"{fam} {name}".strip()
            is_broken_row = _entry_status(vals) == BROKEN_STATUS
            status_suffix = "  •  не работает" if is_broken_row else ""
            line = ctk.CTkFrame(history_box,
                                fg_color=WARN_BG if is_broken_row else CARD,
                                corner_radius=10, border_width=1,
                                border_color=DODO if is_broken_row else BORDER)
            line.pack(fill="x", padx=4, pady=4)
            ctk.CTkLabel(line, text=f"  {when}  |  {kind}  |  {who}  |  {code}{status_suffix}",
                         font=F_SMALL, anchor="w",
                         text_color=DODO if is_broken_row else TEXT).pack(side="left", padx=6, pady=8)

            ctk.CTkButton(line, text="Вернуть", width=74, height=28,
                          corner_radius=8, font=(FONT_FAMILY, 12, "bold"),
                          fg_color=DANGER_BG, hover_color=DANGER_HV,
                          border_width=1, border_color=DANGER_TEXT,
                          text_color=DANGER_TEXT,
                          command=lambda sr=e["row"], c=code:
                          return_code(sr, c)).pack(side="right", padx=(4, 8))

            if not is_broken_row:
                ctk.CTkButton(line, text="Не работает", width=96, height=28,
                              corner_radius=8, font=(FONT_FAMILY, 12, "bold"),
                              fg_color=WARN_BG, hover_color=WARN_HV,
                              border_width=1, border_color=DODO,
                              text_color=DODO,
                              command=lambda sr=e["row"], c=code, p=who, k=kind:
                              mark_code_broken(sr, c, person_hint=p, kind_hint=k)).pack(side="right", padx=2)


def close_history():
    global history_win, history_box
    history_win = None
    history_box = None


def raise_dialog(win, w, h):
    try:
        x = app.winfo_x() + (app.winfo_width() - w) // 2
        y = app.winfo_y() + 40
        win.geometry(f"{w}x{h}+{x}+{y}")
    except tk.TclError:
        pass
    win.transient(app)
    win.lift()
    win.attributes("-topmost", True)
    win.after(10, lambda: win.attributes("-topmost", False))
    win.after(250, lambda: apply_icon(win))
    try:
        win.grab_set()
    except tk.TclError:
        pass
    win.focus_force()


def show_history():
    global history_win, history_box
    if _block_if_update_required():
        return
    close_person_dropdown()

    if history_alive():
        rebuild_history_list()
        raise_dialog(history_win, 680, 520)
        return

    history_win = ctk.CTkToplevel(app)
    history_win.title("История выдач")
    history_win.configure(fg_color=BG)
    history_win.protocol("WM_DELETE_WINDOW", history_win.destroy)
    history_win.bind("<Destroy>", lambda e: close_history()
                     if e.widget is history_win else None)

    ctk.CTkLabel(history_win, text="Последние выдачи",
                 font=(FONT_FAMILY, 18, "bold"), text_color=TEXT).pack(pady=(14, 2))
    ctk.CTkLabel(history_win, text="«Не работает» — в отчёт для техподдержки  •  «Вернуть» — снова свободен",
                 font=F_SMALL, text_color=MUTED).pack(pady=(0, 8))

    ctk.CTkButton(history_win, text="Закрыть", width=150, height=38,
                  corner_radius=10, font=F_BUTTON,
                  fg_color=CARD, hover_color=INPUT_HV,
                  border_width=1, border_color=BORDER,
                  text_color=TEXT,
                  command=history_win.destroy).pack(side="bottom", pady=14)

    history_box = ctk.CTkScrollableFrame(history_win, width=640, height=380,
                                         fg_color=BG)
    history_box.pack(padx=14, pady=4, fill="both", expand=True)
    rebuild_history_list()

    raise_dialog(history_win, 680, 520)


def show_memo():
    if _block_if_update_required():
        return
    close_person_dropdown()
    win = ctk.CTkToplevel(app)
    win.title("Памятка менеджеру")
    win.configure(fg_color=BG)
    win.protocol("WM_DELETE_WINDOW", win.destroy)

    ctk.CTkLabel(win, text="Памятка менеджеру",
                 font=(FONT_FAMILY, 18, "bold"), text_color=TEXT).pack(pady=(14, 6))

    box = ctk.CTkTextbox(win, width=480, height=420,
                         font=F_SMALL, wrap="word",
                         fg_color=CARD, border_width=1,
                         border_color=BORDER, corner_radius=12,
                         text_color=TEXT)
    box.pack(padx=16, pady=6, fill="both", expand=True)
    box.insert("1.0", MEMO_TEXT)
    box.configure(state="disabled")

    ctk.CTkButton(win, text="Понятно", width=140, height=38,
                  corner_radius=19, font=F_BUTTON,
                  fg_color=BLUE, hover_color=BLUE_HV,
                  text_color="#FFFFFF",
                  command=win.destroy).pack(pady=12)

    raise_dialog(win, 520, 560)


# ---------- ГЛАВНОЕ ОКНО (СТАНДАРТНОЕ ОКНО WINDOWS С ПАНЕЛЬЮ ЗАДАЧ) ----------
app_log(f"App starting: frozen={getattr(sys, 'frozen', False)}, executable={sys.executable!r}, BASE_DIR={BASE_DIR!r}, app_log={_APP_LOG_PATH!r}")
ctk.set_appearance_mode("light")
app = ctk.CTk()
app.title("DODO IS • Обеды")
apply_icon(app)
app.geometry("430x655")
app.resizable(False, False)
app.configure(fg_color=BG)
app.protocol("WM_DELETE_WINDOW", request_close)

if sys.platform == "win32":
    def _disable_maximize_box():
        try:
            u32 = ctypes.windll.user32
            hwnd = u32.GetAncestor(app.winfo_id(), 2) or app.winfo_id()
            GWL_STYLE = -16
            WS_MAXIMIZEBOX = 0x00010000
            SWP_NOMOVE = 0x0002
            SWP_NOSIZE = 0x0001
            SWP_NOZORDER = 0x0004
            SWP_FRAMECHANGED = 0x0020
            style = u32.GetWindowLongW(hwnd, GWL_STYLE)
            u32.SetWindowLongW(hwnd, GWL_STYLE, style & ~WS_MAXIMIZEBOX)
            u32.SetWindowPos(
                hwnd, 0, 0, 0, 0, 0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED,
            )
        except Exception:
            pass

    app.after(80, _disable_maximize_box)

history_win = None
history_box = None

user32 = ctypes.windll.user32 if sys.platform == "win32" else None


def hide_window():
    close_person_dropdown()
    try:
        app.iconify()
    except tk.TclError:
        pass


def restore_window():
    try:
        app.deiconify()
        app.state("normal")
        app.lift()
        app.focus_force()
        app.update_idletasks()
    except tk.TclError:
        pass


hotkey_busy = [False]


def hotkey_watcher():
    if not user32:
        return
    VK_CTRL, VK_ALT, VK_L = 0x11, 0x12, 0x4C
    while True:
        time.sleep(0.15)
        try:
            pressed = (user32.GetAsyncKeyState(VK_CTRL) & 0x8000
                       and user32.GetAsyncKeyState(VK_ALT) & 0x8000
                       and user32.GetAsyncKeyState(VK_L) & 0x8000)
        except Exception:
            return
        if pressed and not hotkey_busy[0]:
            hotkey_busy[0] = True
            app.after(0, toggle_window)
        elif not pressed:
            hotkey_busy[0] = False


def toggle_window():
    try:
        st = str(app.state())
    except tk.TclError:
        st = "normal"
    if st in ("iconic", "withdrawn"):
        restore_window()
    else:
        hide_window()


# ---------- ВЁРСТКА ИНТЕРФЕЙСА (DODO IS LIGHT) ----------
main_frame = ctk.CTkFrame(app, fg_color=BG, border_width=0, corner_radius=0)
main_frame.pack(fill="both", expand=True)

# 1. Заголовок в стиле DODO IS («Сегодня чт, 3 декабря») + кнопка шпаргалки «?»
date_bar = ctk.CTkFrame(main_frame, fg_color="transparent")
date_bar.pack(fill="x", padx=20, pady=(14, 2))

ctk.CTkLabel(date_bar, text="Сегодня", font=F_TITLE,
             text_color=TEXT).pack(side="left", padx=(0, 8))
date_label = ctk.CTkLabel(date_bar, text=today_str(), font=F_DATE,
                          text_color=MUTED)
date_label.pack(side="left")

btn_help = ctk.CTkButton(
    date_bar,
    text="?",
    width=28,
    height=28,
    corner_radius=8,
    font=(FONT_FAMILY, 13, "bold"),
    fg_color=CARD,
    hover_color=INPUT_HV,
    border_width=1,
    border_color=BORDER,
    text_color=MUTED,
)
btn_help.pack(side="right")

counter_label = ctk.CTkLabel(
    main_frame,
    text="Свободно: —  •  За смену: —",
    font=F_HINT,
    text_color=MUTED,
)
counter_label.pack(anchor="w", padx=20, pady=(0, 10))

# 2. Главная белая карточка (выбор роли + человек + кнопка выдачи)
work_card = ctk.CTkFrame(main_frame, fg_color=CARD, corner_radius=16,
                         border_width=1, border_color=BORDER)
work_card.pack(fill="x", padx=18, pady=(0, 12))

cat_var = ctk.StringVar(value="Сотрудник")
seg = ctk.CTkSegmentedButton(
    work_card,
    values=["Сотрудник", "Курьер"],
    variable=cat_var,
    height=38,
    corner_radius=10,
    font=F_BUTTON,
    fg_color=BG,
    selected_color=CARD,
    selected_hover_color=CARD,
    unselected_color=BG,
    unselected_hover_color=INPUT_HV,
    text_color=TEXT,
    command=on_category_switch,
)
seg.pack(fill="x", padx=16, pady=(16, 12))

person_label = ctk.CTkLabel(work_card, text="Выбери сотрудника", font=F_LABEL,
                            text_color=MUTED)
person_label.pack(anchor="w", padx=18, pady=(0, 4))

person_picker_row = ctk.CTkFrame(work_card, fg_color="transparent")
person_picker_row.pack(fill="x", padx=16, pady=(0, 16))

person_picker_btn = ctk.CTkButton(
    person_picker_row,
    text="Загружаю список…",
    command=toggle_person_dropdown,
    height=42,
    corner_radius=10,
    anchor="w",
    font=(FONT_FAMILY, 14),
    fg_color=INPUT,
    hover_color="#F3F4F6",
    border_width=1,
    border_color=BORDER,
    text_color=MUTED,
)
person_picker_btn.pack(fill="x")

ctk.CTkLabel(
    person_picker_btn,
    text="▾",
    font=(FONT_FAMILY, 14, "bold"),
    text_color=MUTED,
    fg_color="transparent",
).place(relx=1.0, rely=0.5, x=-14, anchor="e")

# Синяя pill-кнопка, как «Открыть смену» в DODO IS
btn_issue = ctk.CTkButton(
    work_card,
    text="Проверяю обнову…" if getattr(sys, "frozen", False) and UPDATE_MANIFEST_URL.strip() else "Выдать промокод",
    command=issue_code,
    state="disabled" if getattr(sys, "frozen", False) and UPDATE_MANIFEST_URL.strip() else "normal",
    height=44,
    corner_radius=22,
    fg_color=BLUE,
    hover_color=BLUE_HV,
    text_color="#FFFFFF",
    font=(FONT_FAMILY, 14, "bold"),
)
btn_issue.pack(fill="x", padx=32, pady=(0, 18))

# 3. Белая карточка результата
promo_card = ctk.CTkFrame(main_frame, fg_color=CARD, corner_radius=16,
                          border_width=1, border_color=BORDER)
promo_card.pack(fill="x", padx=18, pady=(0, 12))

ctk.CTkLabel(promo_card, text="Выданный промокод",
             font=F_LABEL, text_color=MUTED).pack(pady=(12, 2))

result_label = ctk.CTkLabel(promo_card, text="—", font=F_CODE, text_color=MUTED)
result_label.pack(pady=(2, 4))

status_label = ctk.CTkLabel(promo_card, text="Подключаюсь к таблице…",
                            font=F_SMALL, text_color=MUTED, wraplength=360)
status_label.pack(pady=(0, 12))

quick_actions_row = ctk.CTkFrame(promo_card, fg_color="transparent")
quick_actions_row.grid_columnconfigure((0, 1), weight=1)

quick_broken_btn = ctk.CTkButton(
    quick_actions_row,
    text="Промо не работает",
    command=quick_mark_broken,
    height=34,
    corner_radius=10,
    font=(FONT_FAMILY, 12, "bold"),
    fg_color=WARN_BG,
    hover_color=WARN_HV,
    border_width=1,
    border_color=DODO,
    text_color=DODO,
)
quick_broken_btn.grid(row=0, column=0, sticky="ew", padx=(0, 4))

quick_undo_btn = ctk.CTkButton(
    quick_actions_row,
    text="Отменить выдачу",
    command=quick_undo,
    height=34,
    corner_radius=10,
    font=(FONT_FAMILY, 12, "bold"),
    fg_color=DANGER_BG,
    hover_color=DANGER_HV,
    border_width=1,
    border_color=DANGER_TEXT,
    text_color=DANGER_TEXT,
)
quick_undo_btn.grid(row=0, column=1, sticky="ew", padx=(4, 0))
quick_actions_row.pack_forget()

# 4. Нижние кнопки (белые с рамкой)
actions_row = ctk.CTkFrame(main_frame, fg_color="transparent")
actions_row.pack(fill="x", padx=18, pady=(0, 6))
actions_row.grid_columnconfigure((0, 1), weight=1)

btn_history = ctk.CTkButton(
    actions_row,
    text="История выдач",
    command=show_history,
    height=40,
    corner_radius=10,
    font=F_ROW,
    fg_color=CARD,
    hover_color=INPUT_HV,
    border_width=1,
    border_color=BORDER,
    text_color=TEXT,
)
btn_history.grid(row=0, column=0, sticky="ew", padx=(0, 5))

btn_reload = ctk.CTkButton(
    actions_row,
    text="Обновить данные",
    command=lambda: reload_async(),
    height=40,
    corner_radius=10,
    font=F_ROW,
    fg_color=CARD,
    hover_color=INPUT_HV,
    border_width=1,
    border_color=BORDER,
    text_color=TEXT,
)
btn_reload.grid(row=0, column=1, sticky="ew", padx=(5, 0))

# Появляется только когда на GitHub/в манифесте есть сборка новее текущей
btn_app_update = ctk.CTkButton(
    main_frame,
    text="Обновить программу",
    command=apply_pending_update,
    height=36,
    corner_radius=10,
    font=F_ROW,
    fg_color=CARD,
    hover_color=INPUT_HV,
    border_width=1,
    border_color=BORDER,
    text_color=TEXT,
)

# Синяя ссылка
btn_memo = ctk.CTkButton(
    main_frame,
    text="Памятка менеджеру",
    command=show_memo,
    height=32,
    corner_radius=8,
    font=F_ROW,
    fg_color="transparent",
    hover_color=INPUT_HV,
    text_color=BLUE,
)
btn_memo.pack(pady=(0, 4))

# 5. Подвал
ctk.CTkLabel(
    main_frame,
    text=f"{APP_VERSION}  •  by Ивулин Е.Н.",
    font=F_HINT,
    text_color=MUTED,
).pack(side="bottom", pady=(0, 12))

# ---------- ВСПЛЫВАЮЩАЯ ШПАРГАЛКА НА «?» ----------
tooltip = ctk.CTkFrame(app, fg_color=CARD, corner_radius=12,
                       border_width=1, border_color=BORDER)
ctk.CTkLabel(tooltip, text=TOOLTIP_TEXT, font=F_SMALL,
             justify="left", wraplength=310,
             text_color=TEXT).pack(padx=14, pady=12)

tooltip_job = [None]


def hide_tooltip_now():
    tooltip_job[0] = None
    tooltip.place_forget()


def show_tooltip():
    if _block_if_update_required():
        return
    if tooltip_job[0]:
        app.after_cancel(tooltip_job[0])
        tooltip_job[0] = None
    tooltip.place(x=75, y=46)
    tooltip.lift()


def schedule_tooltip_hide():
    if tooltip_job[0] is None:
        tooltip_job[0] = app.after(250, hide_tooltip_now)


def cancel_tooltip_hide():
    if tooltip_job[0]:
        app.after_cancel(tooltip_job[0])
        tooltip_job[0] = None


btn_help.bind("<Enter>", lambda e: show_tooltip())
btn_help.bind("<Leave>", lambda e: schedule_tooltip_hide())
tooltip.bind("<Enter>", lambda e: cancel_tooltip_hide())
tooltip.bind("<Leave>", lambda e: schedule_tooltip_hide())


def _kickoff_background_services():
    app_log("Kickoff background services: update check + watcher + backend")
    threading.Thread(
        target=lambda: (check_for_updates_background(), start_update_watcher()),
        daemon=True,
    ).start()
    threading.Thread(target=init_backend, daemon=True).start()


app.after(60_000, _tick_date)
app.after(50, _kickoff_background_services)
threading.Thread(target=write_worker, daemon=True).start()
threading.Thread(target=hotkey_watcher, daemon=True).start()

app_log("Entering mainloop")
app.mainloop()