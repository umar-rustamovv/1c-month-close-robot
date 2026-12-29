"""
Сторож сервера для закрытия месяца: сервер не засыпает, а рабочий стол
сессии остаётся живым — чтобы в 00:00 робот мог нажимать 1С.

Работает постоянно: задача Планировщика «CloseMonth1C_KeepAwake» запускает
его при входе пользователя и поднимает заново, если он упал
(tools/setup_server_awake.ps1). Окна нет (pythonw).

Что делает:
  * SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED |
    ES_DISPLAY_REQUIRED) — пока процесс жив, Windows не уходит в сон и не
    гасит экран;
  * раз в 30 с смотрит на сессию. Закрыли RDP крестиком — сессия
    «отключена», окна в ней не рисуются и 1С не нажимается. Сторож сам
    переводит её на консоль сервера (tscon <id> /dest:console): сессия та же,
    рабочий стол живой, зайти по RDP можно как обычно;
  * пишет смену состояния в logs/keep_awake.log.

Только этот проект: чужие задачи, файлы и ярлыки не трогает.

    pythonw tools\\keep_awake.py          # как в Планировщике
    python  tools\\keep_awake.py --once   # одна проверка с выводом в консоль
"""
import ctypes
import sys
import time
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from src.desktop_session import (  # noqa: E402
    STATE_DISCONNECTED,
    _tscon,
    connect_state,
    describe,
    input_desktop_available,
    session_id,
)

LOG = ROOT / "logs" / "keep_awake.log"
CHECK_EVERY_SEC = 30
MUTEX_NAME = "Local\\CloseMonth1C_KeepAwake"

ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001
ES_DISPLAY_REQUIRED = 0x00000002
ERROR_ALREADY_EXISTS = 183
_MUTEX = None

_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)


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
    if sys.stdout is not None:  # у pythonw stdout нет
        try:
            print(line, flush=True)
        except Exception:  # noqa: BLE001
            pass


def stay_awake() -> None:
    """Не спать и не гасить экран, пока этот процесс жив."""
    _kernel32.SetThreadExecutionState(ctypes.c_uint(ES_CONTINUOUS | ES_SYSTEM_REQUIRED | ES_DISPLAY_REQUIRED))


def check_once(state_memory: dict) -> None:
    stay_awake()
    sid = session_id()
    now = describe()
    if now != state_memory.get("last"):
        log(f"состояние: {now}")
        state_memory["last"] = now

    if connect_state(sid) == STATE_DISCONNECTED:
        log(f"сессия {sid} отключена (RDP закрыт) — перевожу на консоль, чтобы 1С нажималась")
        ok, error = _tscon(sid)
        time.sleep(3)
        log("  на консоли: " + describe() if ok else f"  tscon не сработал: {error}")
        state_memory["last"] = None
    elif not input_desktop_available():
        if not state_memory.get("locked_said"):
            log("рабочего стола нет (экран заблокирован?) — 1С в таком виде не нажимается; "
                "проверь заставку/блокировку экрана (tools/setup_server_awake.ps1)")
            state_memory["locked_said"] = True
    else:
        state_memory["locked_said"] = False


def main() -> int:
    once = "--once" in sys.argv
    if not once:
        # Один сторож на сессию: Планировщик дёргает задачу каждые 10 минут,
        # второй экземпляр сразу выходит.
        global _MUTEX  # хендл держим до конца процесса — пока он открыт, мьютекс занят
        _MUTEX = _kernel32.CreateMutexW(None, False, MUTEX_NAME)
        if ctypes.get_last_error() == ERROR_ALREADY_EXISTS:
            return 0
        log("сторож запущен: сервер не спит, экран не гаснет, RDP-крестик → консоль")

    memory: dict = {}
    while True:
        try:
            check_once(memory)
        except Exception as e:  # noqa: BLE001 — сторож не должен умирать от разовой ошибки
            log(f"ошибка проверки: {type(e).__name__}: {e}")
        if once:
            return 0
        time.sleep(CHECK_EVERY_SEC)


if __name__ == "__main__":
    sys.exit(main())
