"""Настройки проекта из .env — один объект на весь прогон."""
import os
from dataclasses import dataclass, field
from pathlib import Path

import src  # noqa: F401 — src/__init__.py уже загрузил .env проекта

PROJECT_ROOT = Path(__file__).resolve().parent.parent
ENV_PATH = PROJECT_ROOT / ".env"


def _int(name: str, default: int) -> int:
    try:
        return int(os.environ.get(name, "").strip() or default)
    except ValueError:
        return default


@dataclass
class Config:
    # 1С
    login: str
    password: str
    window_title: str

    # Telegram (необязательно)
    bot_token: str
    log_chat_id: str
    chat_ids: list

    # Ожидания
    form_timeout_sec: int      # сколько ждать, пока форма «Закрытие месяца» догрузит список операций
    run_timeout_min: int       # сколько максимум ждать выполнения операций
    finish_stable_sec: int     # сколько секунд подряд не должно быть признаков работы, чтобы считать «готово»

    timezone: str
    project_root: Path = field(default=PROJECT_ROOT)


def load_config() -> Config:
    chat_ids = [c.strip() for c in os.environ.get("TELEGRAM_CHAT_IDS", "").split(",") if c.strip()]
    return Config(
        # Ключи — как во всех соседних проектах (cashflow1c, daily report,
        # emit_transactions), их же читает src/onec_launcher.py.
        login=os.environ.get("1c_login", "").strip(),
        password=os.environ.get("1c_password", "").strip(),
        window_title=os.environ.get("ONEC_WINDOW_TITLE", "").strip() or "Demo Trade",
        bot_token=os.environ.get("TELEGRAM_BOT_TOKEN", "").strip(),
        log_chat_id=os.environ.get("TELEGRAM_LOG_CHAT_ID", "").strip(),
        chat_ids=chat_ids,
        form_timeout_sec=_int("FORM_TIMEOUT_SEC", 600),
        run_timeout_min=_int("RUN_TIMEOUT_MIN", 240),
        finish_stable_sec=_int("FINISH_STABLE_SEC", 15),
        timezone=os.environ.get("TIMEZONE", "Asia/Tashkent").strip() or "Asia/Tashkent",
    )
