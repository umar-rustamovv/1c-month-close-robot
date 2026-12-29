"""
Проверка готовности — ничего не нажимает и 1С не запускает.

    python tools\\check_setup.py

Смотрит: .env (логин/пароль 1С), тонкий клиент 1С нужной версии, ответ
сервера базы, Telegram, рабочий стол сессии.
"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(errors="replace")

from src.config import ENV_PATH, load_config  # noqa: E402

problems = 0


def ok(text):
    print(f"  [ok]  {text}")


def bad(text):
    global problems
    problems += 1
    print(f"  [!!]  {text}")


def main() -> int:
    cfg = load_config()

    print("1С: вход")
    if not ENV_PATH.exists():
        bad(f"нет файла {ENV_PATH}")
    if cfg.login:
        ok(f"1c_login задан ({cfg.login})")
    else:
        bad(f"1c_login пустой — впиши логин 1С в {ENV_PATH}")
    if cfg.password:
        ok("1c_password задан")
    else:
        bad(f"1c_password пустой — впиши пароль 1С в {ENV_PATH}")

    print("\n1С: клиент и база")
    from src import onec_launcher as launcher

    try:
        exe = launcher._find_thin_client_exe()
        ok(f"тонкий клиент: {exe}")
    except Exception as e:  # noqa: BLE001
        bad(str(e))
    # Не отвечает запасной — не беда, прогон просто пойдёт в основной. Плохо,
    # только если не отвечает ни один.
    connections = launcher._connection_strings()
    answering = 0
    for conn in connections:
        if launcher._server_answers(conn):
            answering += 1
            ok(f"{conn} — отвечает")
        else:
            print(f"  [--]  {conn} — не отвечает" + (" (есть другой адрес)" if len(connections) > 1 else ""))
    if not answering:
        bad("ни один адрес базы не отвечает — 1С не откроется")
    ok(f"окно 1С ищется по заголовку «{launcher.WINDOW_TITLE_HINT}»")

    print("\nTelegram")
    if not cfg.bot_token:
        print("  [--]  TELEGRAM_BOT_TOKEN пуст — ход и итог только в консоль/logs (это допустимо)")
    else:
        from src.telegram_send import chat_access

        targets = [c for c in [cfg.log_chat_id, *cfg.chat_ids] if c]
        if not targets:
            bad("токен есть, но TELEGRAM_LOG_CHAT_ID и TELEGRAM_CHAT_IDS пустые")
        for chat, (alive, note) in chat_access(cfg.bot_token, targets).items():
            (ok if alive else bad)(f"чат {chat}: {note}")

    print("\nРабочий стол")
    from src.desktop_session import desktop_alive, describe

    (ok if desktop_alive() else bad)(describe())

    print("\nОжидания")
    ok(f"форма: до {cfg.form_timeout_sec} c, операции: до {cfg.run_timeout_min} мин, "
       f"«готово» после {cfg.finish_stable_sec} c тишины")

    print("\n" + ("Всё готово." if not problems else f"Замечаний: {problems}."))
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
