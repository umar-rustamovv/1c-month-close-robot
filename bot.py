"""
Telegram-бот закрытия месяца (@example_support_bot) — запуск и остановка
с телефона.

Кнопки (под сообщением бота; работают и в группе, и в личке):
  ▶️ Закрыть месяц — запустить прогон сейчас (как ночью: 1С → «Выполнить
                     операции» → ждать → закрыть 1С → «готово» в группу);
  ⏹ Стоп          — РЕЗКО остановить: убить процесс прогона и ЕГО 1С
                     (чужие окна 1С не трогает);
  📊 Статус        — идёт ли прогон, следующий автозапуск, рабочий стол.
Команды: /menu (показать кнопки), /close, /stop, /status.

Кто может нажимать: BOT_ADMIN_IDS из .env и любой участник группы
TELEGRAM_LOG_CHAT_ID.

Бот должен жить в той же интерактивной сессии, что и ночной прогон: он
запускает 1С, а служба Windows (сеанс 0) окно 1С открыть не может. Ставится
задачей Планировщика CloseMonth1C_Bot (tools/setup_server_awake.ps1), окна
нет (pythonw), лог — logs/bot.log.

    pythonw bot.py      # как в Планировщике
    python  bot.py      # вручную, с выводом в консоль
"""
import ctypes
import msvcrt
import os
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import requests  # noqa: E402

import src  # noqa: E402,F401 — грузит .env
from src import months  # noqa: E402
from src.desktop_session import describe as describe_desktop  # noqa: E402

LOG = ROOT / "logs" / "bot.log"
LOCK_FILE = ROOT / ".close_month.lock"     # тот же замок, что держит close_month.py
OWN_1C_PID = ROOT / ".own_1c_pid"          # pid 1С, которую поднял прогон
TASK_NAME = "CloseMonth1C"
MUTEX_NAME = "Local\\CloseMonth1C_Bot"

TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
# Группы, где кнопки доступны всем участникам; можно несколько через запятую.
GROUPS = {g.strip() for g in os.environ.get("TELEGRAM_LOG_CHAT_ID", "").replace(" ", "").split(",") if g.strip()}
ADMINS = {a.strip() for a in os.environ.get("BOT_ADMIN_IDS", "").replace(" ", "").split(",") if a.strip()}
API = f"https://api.telegram.org/bot{TOKEN}/"

KEYBOARD = {"inline_keyboard": [
    [{"text": "▶️ Закрыть месяц", "callback_data": "run"},
     {"text": "🗓 Выбрать месяц", "callback_data": "pick"}],
    [{"text": "⏹ Стоп", "callback_data": "stop"},
     {"text": "📊 Статус", "callback_data": "status"}],
]}

_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
_MUTEX = None
_children = []  # Popen запущенных ботом прогонов — чтобы не оставлять зомби


# ─────────────────────────── мелочи ───────────────────────────

def log(text: str) -> None:
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}  {text}"
    try:
        LOG.parent.mkdir(exist_ok=True)
        if LOG.exists() and LOG.stat().st_size > 2_000_000:
            LOG.replace(LOG.with_suffix(".old.log"))
        with LOG.open("a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError:
        pass
    if sys.stdout is not None:
        try:
            print(line, flush=True)
        except Exception:  # noqa: BLE001
            pass


def api(method: str, **params):
    try:
        resp = requests.post(API + method, json=params, timeout=70)
        data = resp.json()
    except Exception as e:  # noqa: BLE001
        log(f"Telegram {method}: {type(e).__name__}: {e}")
        return None
    if not data.get("ok"):
        log(f"Telegram {method}: {data.get('error_code')} {data.get('description')}")
        return None
    return data.get("result")


def reply(chat_id, text: str, keyboard=None) -> None:
    api("sendMessage", chat_id=chat_id, text=text, parse_mode="HTML", reply_markup=keyboard or KEYBOARD)


def allowed(user_id, chat_id) -> bool:
    return str(user_id) in ADMINS or str(chat_id) in GROUPS


def month_keyboard() -> dict:
    """Кнопки последних 4 месяцев: нажатие — закрыть именно этот месяц."""
    now = datetime.now(ZoneInfo(os.environ.get("TIMEZONE", "Asia/Tashkent") or "Asia/Tashkent"))
    row = [{"text": f"{months.RU_SHORT[m - 1]} {y}", "callback_data": f"m:{months.spec((y, m))}"}
           for y, m in months.recent(now, 4)]
    return {"inline_keyboard": [row]}


# ─────────────────────────── прогон ───────────────────────────

def run_in_progress() -> bool:
    """Прогон держит замок .close_month.lock — значит идёт (чей угодно: ночной или с кнопки)."""
    fd = os.open(LOCK_FILE, os.O_RDWR | os.O_CREAT)
    try:
        os.lseek(fd, 0, os.SEEK_SET)
        msvcrt.locking(fd, msvcrt.LK_NBLCK, 1)
    except OSError:
        return True
    else:
        os.lseek(fd, 0, os.SEEK_SET)
        msvcrt.locking(fd, msvcrt.LK_UNLCK, 1)
        return False
    finally:
        os.close(fd)


def _processes(where: str) -> list:
    """[(pid, имя, командная строка, время старта)] по WQL-условию."""
    import win32com.client

    out = []
    wmi = win32com.client.GetObject("winmgmts:")
    for p in wmi.ExecQuery(f"SELECT ProcessId, Name, CommandLine, CreationDate FROM Win32_Process WHERE {where}"):
        out.append((int(p.ProcessId), p.Name or "", p.CommandLine or "", p.CreationDate or ""))
    return out


def run_processes() -> list:
    """Процессы прогона: python … close_month.py и cmd … run_close_month.cmd."""
    found = []
    for pid, name, cmd, created in _processes("Name='python.exe' OR Name='pythonw.exe' OR Name='cmd.exe'"):
        low = cmd.lower()
        if "close_month.py" in low or "run_close_month.cmd" in low:
            found.append((pid, name, cmd, created))
    return found


def _started_before(wmi_date: str, limit_ts: float) -> bool:
    """WMI CreationDate («20261202132336.123456+300») раньше limit_ts (секунды epoch)?"""
    try:
        local = datetime.strptime(wmi_date[:14], "%Y%m%d%H%M%S")
        return local.timestamp() <= limit_ts
    except (ValueError, TypeError):
        return False


def _kill_tree(pid: int) -> bool:
    done = subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True, text=True,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return done.returncode == 0


def _now():
    return datetime.now(ZoneInfo(os.environ.get("TIMEZONE", "Asia/Tashkent") or "Asia/Tashkent"))


def start_run(month=None) -> str:
    """month=(год, месяц) — закрыть именно его; None — месяц по умолчанию (текущий)."""
    if run_in_progress():
        return "⏳ Закрытие месяца уже идёт — второй раз не запускаю. «📊 Статус» — посмотреть."
    target = month or months.auto_month(_now())
    python = Path(sys.executable)
    if python.name.lower() == "pythonw.exe" and (python.parent / "python.exe").exists():
        python = python.parent / "python.exe"
    (ROOT / "logs").mkdir(exist_ok=True)
    log_path = ROOT / "logs" / f"close_{datetime.now():%Y%m%d_%H%M}_bot.log"
    env = dict(os.environ, PYTHONIOENCODING="utf-8", VIRTUAL_INPUT_ALLOW_REAL="0")
    with open(log_path, "ab") as fh:
        # --scheduled: как ночью — если сессия показана через RDP, перед 1С
        # переводим её на консоль (свёрнутый RDP «гасит» отрисовку).
        proc = subprocess.Popen(
            [str(python), "-u", str(ROOT / "close_month.py"), "--scheduled", "--month", months.spec(target)],
            cwd=str(ROOT), env=env, stdout=fh, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0) | subprocess.CREATE_NEW_PROCESS_GROUP,
        )
    _children.append(proc)
    log(f"запустил прогон pid {proc.pid}, лог {log_path.name}")
    time.sleep(5)
    if proc.poll() is not None:
        return (f"❌ Прогон сразу завершился (код {proc.returncode}). Лог на сервере: "
                f"<code>logs\\{log_path.name}</code>")
    return (f"▶️ Запустил закрытие за <b>{months.title(target)}</b>. 1С откроется, поставит этот месяц "
            "(если там другой), нажмёт «Выполнить операции» и будет ждать; когда закончит — закроет 1С "
            "и напишет «готово».")


def stop_run() -> str:
    # 1С, которую поднял прогон (pid записывает onec_launcher). Чужие окна 1С
    # не трогаем: только этот pid и его дочерние 1cv8c.
    own_1c = None
    try:
        pid = int(OWN_1C_PID.read_text().strip())
        written = OWN_1C_PID.stat().st_mtime
        alive = _processes(f"ProcessId={pid}")
        # Номер процесса могли переиспользовать (файл остался от упавшего
        # прогона, а под этим pid теперь чужая 1С). Наша 1С запущена ДО
        # записи файла — процесс, начавшийся позже, не наш.
        if alive and alive[0][1].lower().startswith("1cv8") and _started_before(alive[0][3], written + 5):
            own_1c = pid
    except (OSError, ValueError):
        pass

    killed = []
    for pid, name, cmd, _ in run_processes():
        if _kill_tree(pid):  # /T — вместе с дочерней 1С
            killed.append(f"прогон ({name} {pid})")
    if own_1c:
        if _processes(f"ProcessId={own_1c}"):
            _kill_tree(own_1c)
        if not _processes(f"ProcessId={own_1c}"):
            killed.append(f"1С прогона (pid {own_1c})")
        try:
            OWN_1C_PID.unlink()
        except OSError:
            pass
    log(f"стоп: {killed or 'нечего останавливать'}")
    if not killed:
        return "⏹ Нечего останавливать — прогон не идёт."
    return ("⏹ Остановил резко: " + ", ".join(killed) + ".\n"
            "Если 1С уже выполняла операции, на сервере 1С они могли не оборваться мгновенно — "
            "посмотри форму закрытия месяца вручную.")


def _next_run() -> str:
    try:
        import win32com.client

        service = win32com.client.Dispatch("Schedule.Service")
        service.Connect()
        task = service.GetFolder("\\").GetTask(TASK_NAME)
        nxt = task.NextRunTime
        return f"{nxt:%d.%m.%Y %H:%M} (часы сервера)" if nxt and nxt.year > 1900 else "не запланирован"
    except Exception as e:  # noqa: BLE001
        return f"задача {TASK_NAME} не найдена ({type(e).__name__})"


def _last_log_lines(count: int = 4) -> str:
    logs = sorted((ROOT / "logs").glob("close_*.log"), key=lambda p: p.stat().st_mtime)
    if not logs:
        return "прогонов ещё не было"
    lines = [ln.strip() for ln in logs[-1].read_text(encoding="utf-8", errors="replace").splitlines() if ln.strip()]
    tail = "\n".join(lines[-count:])
    stamp = datetime.fromtimestamp(logs[-1].stat().st_mtime)
    return f"{logs[-1].name} ({stamp:%d.%m %H:%M}):\n<code>{_esc(tail[-900:])}</code>"


def _esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def status() -> str:
    running = run_in_progress()
    lines = ["📊 <b>Закрытие месяца</b>",
             "Сейчас: " + ("⏳ <b>идёт</b>" if running else "не идёт"),
             f"«▶️ Закрыть месяц» закроет: {months.title(months.auto_month(_now()))}",
             f"Автозапуск: {_next_run()}",
             f"Сервер: {_esc(describe_desktop())}",
             "", "Последний лог: " + _last_log_lines()]
    return "\n".join(lines)


# ─────────────────────────── цикл ───────────────────────────

MENU_TEXT = ("Закрытие месяца в 1С. Кнопки ниже:\n"
             "▶️ закрыть месяц по умолчанию (текущий) · 🗓 выбрать месяц · "
             "⏹ резко остановить (прогон и его 1С) · 📊 статус\n"
             "Команда с месяцем: <code>/close 11.2026</code>")


def handle(update: dict) -> None:
    arg = ""
    if "callback_query" in update:
        q = update["callback_query"]
        chat_id = q.get("message", {}).get("chat", {}).get("id")
        user = q.get("from", {})
        action = q.get("data", "")
        if action.startswith("m:"):  # кнопка конкретного месяца
            action, arg = "close", action[2:]
        if not allowed(user.get("id"), chat_id):
            api("answerCallbackQuery", callback_query_id=q["id"], text="Нет доступа", show_alert=True)
            return
        api("answerCallbackQuery", callback_query_id=q["id"], text="Принято")
    elif "message" in update:
        msg = update["message"]
        text = (msg.get("text") or "").strip()
        if not text.startswith("/"):
            return
        chat_id = msg["chat"]["id"]
        user = msg.get("from", {})
        parts = text.split()
        action = parts[0].lstrip("/").split("@")[0].lower()
        arg = parts[1] if len(parts) > 1 else ""
        if action in ("start", "menu", "help"):
            if allowed(user.get("id"), chat_id):
                reply(chat_id, MENU_TEXT)
            else:
                reply(chat_id, f"Нет доступа. Твой id: <code>{user.get('id')}</code> — "
                               "его нужно добавить в BOT_ADMIN_IDS в .env на сервере.")
            return
        if action not in ("run", "close", "stop", "status", "pick", "month"):
            return
        if not allowed(user.get("id"), chat_id):
            reply(chat_id, "Нет доступа.")
            return
    else:
        return

    if action in ("pick", "month"):
        reply(chat_id, "🗓 За какой месяц закрыть? Нажми месяц — сразу запущу.", month_keyboard())
        return

    who = user.get("username") or user.get("first_name") or user.get("id")
    log(f"{who} → {action} {arg}".strip())
    try:
        if action in ("run", "close"):
            month = None
            if arg:
                month = months.parse_spec(arg)
                if month is None:
                    reply(chat_id, f"Не понял месяц «{_esc(arg)}». Пример: <code>/close 11.2026</code>")
                    return
            result = start_run(month) + f"\n(нажал {_esc(str(who))})"
        elif action == "stop":
            result = stop_run() + f"\n(нажал {_esc(str(who))})"
        else:
            result = status()
    except Exception as e:  # noqa: BLE001 — бот не должен падать от ошибки действия
        log(f"ошибка {action}: {type(e).__name__}: {e}")
        result = f"❌ Ошибка: {_esc(type(e).__name__)}: {_esc(str(e)[:300])}"
    reply(chat_id, result)


def main() -> int:
    global _MUTEX
    if not TOKEN:
        log("нет TELEGRAM_BOT_TOKEN в .env — бот не запускается")
        return 1
    _MUTEX = _kernel32.CreateMutexW(None, False, MUTEX_NAME)
    if ctypes.get_last_error() == 183:  # ERROR_ALREADY_EXISTS — бот уже работает
        return 0

    # Старые нажатия (пока бот лежал) не выполняем: «Стоп» часовой давности
    # убил бы уже новый прогон.
    pending = api("getUpdates", timeout=0) or []
    offset = (pending[-1]["update_id"] + 1) if pending else None
    if pending:
        log(f"пропустил {len(pending)} старых нажатий")
    api("setMyCommands", commands=[
        {"command": "menu", "description": "кнопки: закрыть месяц / выбрать месяц / стоп / статус"},
        {"command": "close", "description": "закрыть месяц сейчас (можно /close 11.2026)"},
        {"command": "month", "description": "выбрать месяц и закрыть"},
        {"command": "stop", "description": "резко остановить прогон и его 1С"},
        {"command": "status", "description": "идёт ли прогон, следующий автозапуск"},
    ])
    log("бот запущен")

    while True:
        for proc in list(_children):
            if proc.poll() is not None:
                _children.remove(proc)
        params = {"timeout": 50, "allowed_updates": ["message", "callback_query"]}
        if offset is not None:
            params["offset"] = offset
        updates = api("getUpdates", **params)
        if updates is None:
            time.sleep(10)  # сеть/409 — подождать и снова
            continue
        for update in updates:
            offset = update["update_id"] + 1
            try:
                handle(update)
            except Exception as e:  # noqa: BLE001
                log(f"ошибка обработки: {type(e).__name__}: {e}")


if __name__ == "__main__":
    sys.exit(main())
