"""
Закрытие месяца в 1С — без мыши, вручную или по расписанию (00:00 по Ташкенту).

Что делает один прогон:
  1. поднимает СВОЙ экземпляр 1С и входит логином/паролем из .env
     (1c_login / 1c_password); чужие открытые окна 1С не трогает;
  2. «Финансовый результат и контроллинг» → «Закрытие месяца»;
  3. ждёт, пока форма «Регламентные операции по закрытию месяца»
     загрузит список операций (месяц — какой выбрала 1С, не трогаем);
  4. нажимает «Выполнить операции» и ждёт, пока крутится загрузка
     («Выполняется операция…»);
  5. закрывает свою 1С;
  6. пишет в Telegram-группу «готово» (или ошибку).

Запуск:
    python close_month.py              # полный прогон
    python close_month.py --dry-run    # ПРОБНЫЙ: всё, кроме нажатия «Выполнить операции»
    python close_month.py --keep-open  # не закрывать 1С в конце
    python close_month.py --no-tg      # ничего не писать в Telegram

Коды выхода: 0 — готово; 1 — ошибка; 2 — операции не закончились за
RUN_TIMEOUT_MIN (1С оставлена открытой); 3 — уже идёт другой прогон.
"""
import argparse
import html
import msvcrt
import os
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

if hasattr(sys.stdout, "reconfigure"):
    # line_buffering: при выводе в файл (Планировщик → logs\) Python иначе
    # копит строки в буфере, и по логу не видно, что происходит сейчас.
    sys.stdout.reconfigure(errors="replace", line_buffering=True)

from src.config import load_config  # noqa: E402 — первым: грузит .env
from src.desktop_session import (  # noqa: E402
    describe as describe_desktop,
    desktop_alive,
    ensure_interactive_desktop,
)
from src.month_close import (  # noqa: E402
    OperationTimeout,
    all_done,
    main_hwnd,
    maximize,
    open_form,
    read_state,
    set_month,
    start_operations,
    wait_form_ready,
    wait_operations,
)
from src.months import auto_month, parse_month, parse_spec, title as month_title  # noqa: E402
from src.odata import Progress  # noqa: E402
from src.onec_launcher import attach_or_launch, close_1c, restart_1c  # noqa: E402
from src.reports import (  # noqa: E402
    dismiss_1c_message_boxes,
    escape_stray_dialogs,
    start_message_box_watchdog,
    stop_message_box_watchdog,
)
from src.screenshot import capture_window  # noqa: E402
from src.telegram_send import send_photo, send_text  # noqa: E402

OUT_DIR = ROOT / "out"
LOCK_FILE = ROOT / ".close_month.lock"
NAV_ATTEMPTS = 2  # сколько раз поднимать 1С заново, если форма не открылась


class AlreadyRunning(RuntimeError):
    pass


class RunLock:
    """Два прогона одновременно в одну 1С — гарантированная путаница. Не даём."""

    def __enter__(self):
        self.fd = os.open(LOCK_FILE, os.O_RDWR | os.O_CREAT)
        try:
            os.lseek(self.fd, 0, os.SEEK_SET)
            msvcrt.locking(self.fd, msvcrt.LK_NBLCK, 1)
        except OSError:
            os.close(self.fd)
            raise AlreadyRunning("Другой прогон закрытия месяца уже идёт — этот не запускаю.")
        return self

    def __exit__(self, *exc):
        try:
            os.lseek(self.fd, 0, os.SEEK_SET)
            msvcrt.locking(self.fd, msvcrt.LK_UNLCK, 1)
        finally:
            os.close(self.fd)
        return False


class OneCSession:
    """Свой экземпляр 1С на время прогона: поднять, отдать окно, закрыть за собой."""

    def __init__(self):
        self.win = None
        self.proc = None

    def _after_open(self):
        # Свежая 1С любит встретить прогон посторонним окном (новости,
        # подсказка дня) — гасим всё, что успело всплыть, и держим фонового
        # сторожа на время навигации.
        escape_stray_dialogs()
        dismiss_1c_message_boxes()
        start_message_box_watchdog()

    def open(self):
        print("[1С] Поднимаю свой экземпляр 1С (чужие окна не трогаю)...")
        _, self.win, self.proc = attach_or_launch()
        maximize(self.win)
        self._after_open()

    def restart(self):
        stop_message_box_watchdog()
        _, self.win, self.proc = restart_1c(self.win, self.proc)
        maximize(self.win)
        self._after_open()

    def close(self):
        # Сторожа снять ДО закрытия: иначе он гасит диалог «Завершить
        # работу?», который close_1c в это же время подтверждает.
        stop_message_box_watchdog()
        if self.win is not None:
            close_1c(self.win, self.proc)


def _now(cfg) -> datetime:
    return datetime.now(ZoneInfo(cfg.timezone))


LAST_SHOT = {"path": None}  # последняя картинка окна 1С — уйдёт в группу вместе с ошибкой


def snap(session, cfg, tag: str):
    """Картинка окна 1С в out/<tag>_<время>.png. При ошибке она же уходит в группу."""
    if session is None or session.win is None:
        return None
    path = OUT_DIR / f"{tag}_{_now(cfg):%Y%m%d_%H%M%S}.png"
    shot = capture_window(main_hwnd(session.win), path)
    if shot:
        print(f"  Снимок окна 1С: {shot}")
        LAST_SHOT["path"] = shot
    return shot


def tell_group(cfg, text: str, photo=None) -> None:
    """Сообщение (и картинка) в группу (TELEGRAM_LOG_CHAT_ID) и TELEGRAM_CHAT_IDS. Никогда не падает."""
    print(f"[Telegram] {text}")
    if not cfg.bot_token:
        return
    targets = []
    # В TELEGRAM_LOG_CHAT_ID тоже можно несколько через запятую (живьём на
    # сервере туда вписали две группы — раньше это ломало отправку).
    for chat in [*cfg.log_chat_id.split(","), *cfg.chat_ids]:
        chat = chat.strip()
        if chat and chat not in targets:
            targets.append(chat)
    for chat in targets:
        try:
            send_text(cfg.bot_token, chat, text)
            if photo:
                send_photo(cfg.bot_token, chat, str(photo), "Экран 1С в момент ошибки")
        except Exception as e:  # noqa: BLE001 — сообщение не должно ронять прогон
            print(f"  ! Telegram {chat}: {e}")


def _clicks_had_no_effect(error) -> bool:
    text = str(error).lower()
    return "no visible effect" in text or "without a cursor" in text


def error_hint(error) -> str:
    """
    Подсказка к ошибке. Про рабочий стол пишем, только если с ним правда
    беда прямо сейчас: «клик без эффекта» бывает и при живом столе (открылась
    не та форма, у пользователя 1С нет прав) — тогда смотреть картинку.
    """
    if not _clicks_had_no_effect(error):
        return ""
    state = html.escape(describe_desktop())
    if not desktop_alive():
        return (f"\n⚠️ У сессии сервера нет рабочего стола ({state}) — 1С не нажимается. "
                "Проверь, что работает сторож CloseMonth1C_KeepAwake (tools\\setup_server_awake.ps1), "
                "и не выходи с сервера через «Выйти».")
    return f"\nРабочий стол на месте ({state}), а 1С не отреагировала — смотри картинку: что на экране."


def open_and_wait(session, cfg):
    """Открыть форму закрытия месяца и дождаться загрузки; при сбое — 1С заново."""
    for attempt in range(1, NAV_ATTEMPTS + 1):
        try:
            open_form(session.win)
            return wait_form_ready(session.win, cfg.form_timeout_sec)
        except Exception as error:  # noqa: BLE001 — повтор на свежей 1С
            snap(session, cfg, "fail_open")
            if attempt == NAV_ATTEMPTS:
                raise
            print(f"  ! Не получилось (попытка {attempt}/{NAV_ATTEMPTS}): {error}")
            ensure_interactive_desktop(force_console=_clicks_had_no_effect(error))
            print("[1С] Перезапускаю 1С и пробую ещё раз...")
            session.restart()
    raise RuntimeError("unreachable")


def run(args, cfg) -> int:
    now = _now(cfg)
    print("=" * 64)
    print(f"  Закрытие месяца — {now:%d.%m.%Y %H:%M}"
          + ("   [ПРОБНЫЙ: «Выполнить операции» НЕ нажимаю]" if args.dry_run else ""))
    print("=" * 64)

    if not cfg.login or not cfg.password:
        raise RuntimeError(
            f"В {cfg.project_root / '.env'} не заполнены 1c_login / 1c_password — "
            "без них 1С не открыть. Впиши логин и пароль пользователя 1С и запусти снова."
        )

    # 1С водим по окнам, а для этого сессии нужен живой рабочий стол (при
    # закрытом RDP окна не рисуются и нажатия проходят вхолостую).
    print(f"[Стол] {describe_desktop()}")
    # Ночной запуск (--scheduled) сразу переводит сессию на консоль, если
    # она показывается через RDP: свёрнутое окно RDP просит сервер не
    # рисовать, и 1С не нажимается. Ручной запуск из RDP так не делает —
    # иначе выкинуло бы того, кто тестирует.
    ensure_interactive_desktop(force_console=args.scheduled)

    session = OneCSession()
    session.open()
    pressed = False
    keep_open = args.keep_open
    try:
        state = open_and_wait(session, cfg)
        print(f"[1С] Форма готова — {state.summary()}")

        # Месяц: явно заданный (--month 11.2026, кнопка бота) или по умолчанию
        # текущий (см. months.auto_month). В форме другой — переставляем.
        target = parse_spec(args.month) if args.month else auto_month(now)
        if target is None:
            raise RuntimeError(f"Не понимаю месяц {args.month!r} — жду ММ.ГГГГ, например 11.2026")
        if parse_month(state.month) != target:
            state = set_month(session.win, target, cfg.form_timeout_sec)
            print(f"[1С] Месяц поставлен — {state.summary()}")
        else:
            print(f"[1С] Месяц «{state.month}» — то, что нужно.")
        month_name = month_title(target)
        # Снимок «до»: по нему видно, какие операции выполнил именно этот прогон.
        progress = Progress(target)
        if progress.known:
            busy = f", сейчас идёт «{progress.running.title}»" if progress.running else ""
            print(f"[OData] на связи: операций за {month_name} — {len(progress.ops)}{busy}")

        if args.dry_run:
            snap(session, cfg, "dry_run")
            print("[dry-run] «Выполнить операции» не нажимаю.")
            return 0

        if all_done(state):
            time.sleep(2)  # перечитываем: по одному взгляду «всё выполнено» не верим
            state = read_state(session.win)
        if all_done(state):
            # «Все операции выполнены успешно» — нажимать нечего (живьём
            # 13.12.2026: нажатие в таком состоянии ничего не меняет на
            # экране, и прогон принимал это за ошибку).
            print(f"[1С] За {month_name} все операции уже выполнены — нажимать нечего.")
            snap(session, cfg, "result")
            if not keep_open:
                session.close()
                keep_open = True
            tell_group(cfg, f"✅ Закрытие месяца — {html.escape(month_name)}: уже закрыт, "
                            "все операции выполнены успешно")
            return 0

        # Дальше общий сторож мешает: он отвечает «Да»/«ОК» на любые окна и
        # гасит посторонние окна «Отменой». Во время операций окна поверх
        # формы обрабатывает аккуратный handle_dialogs (см. month_close).
        stop_message_box_watchdog()
        pressed = True
        if start_operations(session.win, state):
            final, seconds = wait_operations(session.win, cfg.run_timeout_min, cfg.finish_stable_sec, progress)
        else:
            final, seconds = read_state(session.win), 0.0
        print(f"[1С] Операции выполнены за {seconds / 60:.1f} мин — {final.summary()}")
        done = progress.done()
        for op in done:
            print(f"  [OData] {op.title}: {op.seconds:.0f} с" + (" — С ОШИБКАМИ" if op.errors else ""))
        snap(session, cfg, "result")
        if not keep_open:
            # Закрываем ДО сообщения: «готово» в группе = 1С уже закрыта.
            session.close()
            keep_open = True  # в finally второй раз не закрываем
        failed = ", ".join(op.title for op in done if op.errors)
        tell_group(cfg, f"✅ Закрытие месяца — готово ({html.escape(month_name)}, "
                        f"{seconds / 60:.0f} мин)"
                        + (f"\n⚠️ 1С отметила ошибки: {html.escape(failed)}" if failed else ""))
        return 0

    except OperationTimeout as error:
        keep_open = True
        print(f"  ! {error}")
        snap(session, cfg, "timeout")
        tell_group(cfg, "⏳ Закрытие месяца не закончилось за "
                        f"{cfg.run_timeout_min} мин — 1С оставлена открытой, посмотри на сервере.")
        return 2

    except Exception:
        # Если «Выполнить операции» уже нажималась и 1С ещё работает —
        # закрывать её нельзя: операция на сервере может оборваться.
        if pressed and not keep_open:
            try:
                if read_state(session.win).busy:
                    keep_open = True
                    print("[1С] Операции ещё идут — 1С не закрываю, посмотри на сервере.")
            except Exception:  # noqa: BLE001
                keep_open = True
        snap(session, cfg, "fail")
        raise

    finally:
        if keep_open:
            stop_message_box_watchdog()
        else:
            session.close()


def main() -> int:
    parser = argparse.ArgumentParser(description="Закрытие месяца в 1С (Регламентные операции → Выполнить операции)")
    parser.add_argument("--dry-run", action="store_true",
                        help="пробный прогон: открыть 1С и форму, но НЕ нажимать «Выполнить операции»")
    parser.add_argument("--month", help="какой месяц закрыть, ММ.ГГГГ (по умолчанию — текущий; до 06:00 — вчерашнего дня)")
    parser.add_argument("--keep-open", action="store_true", help="не закрывать 1С в конце")
    parser.add_argument("--no-tg", action="store_true", help="ничего не писать в Telegram")
    parser.add_argument("--scheduled", action="store_true",
                        help="запуск из Планировщика: перед 1С перевести RDP-сессию на консоль")
    args = parser.parse_args()

    cfg = load_config()
    if args.no_tg or args.dry_run:
        cfg.bot_token = ""  # пробный прогон и --no-tg в группу не пишут

    try:
        lock = RunLock().__enter__()
    except AlreadyRunning as e:
        print(e)
        return 3

    started = time.time()
    try:
        try:
            code = run(args, cfg)
        except Exception as e:  # noqa: BLE001 — падение должно быть видно в группе
            traceback.print_exc()
            tell_group(cfg, f"❌ Закрытие месяца не выполнено: {html.escape(type(e).__name__)}: "
                            f"{html.escape(str(e)[:400])}" + error_hint(e), LAST_SHOT["path"])
            return 1
        print(f"🏁 Прогон завершён за {(time.time() - started) / 60:.1f} мин, код {code}.")
        return code
    finally:
        lock.__exit__(None, None, None)


if __name__ == "__main__":
    sys.exit(main())
