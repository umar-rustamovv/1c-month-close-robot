"""
Закрытие месяца в 1С — ровно тот путь, что руками:

  раздел «Финансовый результат и контроллинг» (левая панель)
  → «Закрытие месяца» (меню раздела)
  → форма «Регламентные операции по закрытию месяца»: ждём, пока она
    сформирует список операций
  → «Выполнить операции» → ждём, пока 1С выполнит все операции.

Имена элементов сняты с живого окна 1С 30.11.2026 (UIA, только чтение):
  TabItem  «Финансовый результат и контроллинг»
  MenuItem «Закрытие месяца»     — рядом Group с тем же именем: это заголовок
                                    группы в меню раздела, по нему не кликаем
  Button   «Выполнить операции», «Настройки», «Обновить»
  Edit     «Месяц:» = «Ноябрь 2026», Edit «Организации:» = «По всем организациям»
  Text     «Существуют невыполненные операции» — строка состояния справа от полей
  Button   «Операций к пересчету за период Ноябрь 2026: 5 шт.» — подсказка 1С
  List     «Сообщения:» — панель сообщений внизу формы
С экрана пользователя:
  при открытии — «Формирование списка операций закрытия месяца Ноябрь 2026 ...»
  при работе   — «Выполняется операция "…"…», галка «Останавливаться по
                 ошибке», кнопка «Отменить»
Значки состояния строк (красный крестик / зелёная галка) через UIA не
читаются — поэтому итог дополнительно снимается картинкой окна.

Все нажатия — курсор-независимые (src/virtual_input.py): мышь и клавиатура
не двигаются, работает и на сервере без подключённого RDP.
"""
import os
import time
from contextlib import contextmanager
from dataclasses import dataclass

import win32con
import win32gui
import win32process
from pywinauto import Application

from src import virtual_input as vi
from src.months import index as month_index, parse_month, title as month_title
from src.onec_launcher import START_LINK
from src.reports import _force_foreground, click_until, dismiss_1c_message_boxes, escape_stray_dialogs

# CLOSE_MONTH_FORCE_REAL=1 — сразу жать настоящей мышью, без тихих попыток
# (для проверки запасного пути и разбора на сервере).
FORCE_REAL = os.environ.get("CLOSE_MONTH_FORCE_REAL", "") == "1"

SECTION_TITLE = "Финансовый результат и контроллинг"
COMMAND_TITLE = "Закрытие месяца"
FORM_TITLE = "Регламентные операции по закрытию месяца"
RUN_BUTTON = "Выполнить операции"
CANCEL_BUTTON = "Отменить"
STOP_ON_ERROR_CHECKBOX = "Останавливаться по ошибке"
MONTH_LABEL = "Месяц:"
ORGS_LABEL = "Организации:"
MESSAGES_LABEL = "Сообщения:"
RECALC_HINT_PREFIX = "Операций к пересчету"

# Признаки «1С занята» — в нижнем регистре, ищутся подстрокой.
LOADING_MARK = "формирование списка операций"
RUNNING_MARK = "выполняется операция"
# Строка состояния, когда за месяц делать нечего (живьём на сервере 02.12:
# «Все операции выполнены успешно»). «Выполнить операции» тогда ничего
# видимого не делает — и это не ошибка.
ALL_DONE_MARK = "выполнены успешно"

LINK_WAIT_SEC = 25.0           # сколько ждать форму, открытую ссылкой при запуске
POLL_FORM = 0.7                # опрос формы, пока она грузит список операций
POLL_RUN = 4.0                 # опрос во время выполнения операций
FORM_MIN_WAIT = 5.0            # «чутка подождать», если строки состояния ещё нет
FORM_STABLE_SEC = 5.0          # столько секунд подряд форма должна быть спокойной
FORM_STABLE_WITH_STATUS = 1.5  # то же, когда строка состояния уже на экране
START_CONFIRM_TIMEOUT = 25.0   # сколько ждать признаков старта после нажатия
CONFIRM_PAUSE_SEC = 4.0        # между двумя подтверждениями конца (пауза между операциями — до 3 с)
PROGRESS_EVERY_SEC = 300       # «всё ещё выполняется» в лог — раз в 5 минут
FORM_LOST_LIMIT_SEC = 600      # форма не видна дольше — считаем сбоем

_INTERESTING = {"Button", "CheckBox", "Edit", "Text"}


class OperationTimeout(RuntimeError):
    """Операции не закончились за RUN_TIMEOUT_MIN — 1С оставляем как есть."""


def maximize(win) -> None:
    """
    Окно 1С — на весь экран. ЖИВЬЁМ 02.12.2026 на сервере 1С открылась
    маленьким окном, и меню раздела было обрезано с прокруткой: пункт,
    оказавшийся за краем, не нажать и настоящей мышью.
    """
    hwnd = main_hwnd(win)
    if hwnd:
        try:
            win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
            time.sleep(1.0)
        except Exception:  # noqa: BLE001 — не развернулось, работаем как есть
            pass


@contextmanager
def _real_mouse(win):
    """На время блока — настоящая мышь, окно 1С на переднем плане."""
    previous = vi.ALLOW_REAL_INPUT
    vi.ALLOW_REAL_INPUT = True
    try:
        hwnd = main_hwnd(win)
        if hwnd:
            try:
                win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
                _force_foreground(hwnd)  # при ALLOW_REAL_INPUT — с AttachThreadInput
            except Exception:  # noqa: BLE001 — всё равно пробуем кликнуть
                pass
            time.sleep(0.5)
        yield
    finally:
        vi.ALLOW_REAL_INPUT = previous


def press(win, element, verify, what: str, quiet_timeout: float, real_timeout: float) -> None:
    """
    Нажать элемент 1С: сначала тихо (сообщения окну, мышь не двигается), не
    сработало — НАСТОЯЩЕЙ мышью с окном 1С на переднем плане.

    ЖИВЬЁМ 02.12.2026 на сервере: раздел «Финансовый результат и
    контроллинг» открылся тихим кликом, а пункт «Закрытие месяца» в меню
    раздела — ни одним тихим способом («call succeeded but had no visible
    effect»), при живом рабочем столе на консоли. Ровно так же на этом
    сервере вели себя пункты меню раздела у daily report, и там помог только
    настоящий клик. Ночью на сервере мышью никто не пользуется.
    """
    if not FORCE_REAL:
        try:
            click_until(element, verify=verify, timeout=quiet_timeout, attempts=1, what=what)
            return
        except Exception as e:  # noqa: BLE001 — дальше настоящая мышь
            if not vi.desktop_available():
                raise
            print(f"  [1С] {what}: тихий клик не сработал ({str(e)[:120]}) — жму настоящей мышью.")
    with _real_mouse(win):
        click_until(element, verify=verify, timeout=real_timeout, attempts=2, what=what)


@dataclass
class FormState:
    form_open: bool = False          # кнопка «Выполнить операции» на экране
    run_enabled: bool | None = None  # доступна ли она
    loading: bool = False            # «Формирование списка операций…»
    running: bool = False            # «Выполняется операция…» / «Отменить»
    current_op: str = ""
    month: str = ""
    organizations: str = ""
    status: str = ""
    recalc_hint: str = ""

    @property
    def busy(self) -> bool:
        return self.loading or self.running

    def summary(self) -> str:
        parts = [f"месяц: {self.month or '?'}", f"организации: {self.organizations or '?'}"]
        if self.status:
            parts.append(f"состояние: {self.status}")
        if self.recalc_hint:
            parts.append(self.recalc_hint)
        return "; ".join(parts)


def main_hwnd(win):
    """
    Handle главного окна БЕЗ лишнего похода в UIA: у окна, которое вернул
    onec_launcher (app.window(handle=...)), handle уже лежит в критериях
    поиска. Так же сделано в onec_launcher._hwnd_of — см. там, почему.
    """
    try:
        criteria = getattr(win, "criteria", None)
        if criteria and criteria[0].get("handle"):
            return criteria[0]["handle"]
    except Exception:  # noqa: BLE001
        pass
    try:
        return win.handle
    except Exception:  # noqa: BLE001
        return None


def _rect(el):
    try:
        return el.rectangle()
    except Exception:  # noqa: BLE001
        return None


def read_state(win) -> FormState:
    """
    Один проход по дереву окна: что сейчас на форме закрытия месяца.
    Ничего не нажимает. Если дерево прочитать не удалось — пустое
    состояние (form_open=False), вызывающий это учитывает.
    """
    st = FormState()
    try:
        elements = win.descendants()
    except Exception:  # noqa: BLE001
        return st

    header = None       # (top, bottom) строки «Месяц: … Организации: …»
    orgs_right = None
    texts = []
    for el in elements:
        try:
            control_type = el.element_info.control_type
            if control_type not in _INTERESTING:
                continue
            name = (el.window_text() or "").strip()
        except Exception:  # noqa: BLE001
            continue
        low = name.lower()

        if control_type == "Button":
            if name == RUN_BUTTON:
                st.form_open = True
                try:
                    st.run_enabled = bool(el.is_enabled())
                except Exception:  # noqa: BLE001
                    pass
            elif name == CANCEL_BUTTON:
                st.running = True
            elif name.startswith(RECALC_HINT_PREFIX):
                st.recalc_hint = name
        elif control_type == "CheckBox":
            if name == STOP_ON_ERROR_CHECKBOX:
                st.running = True
        elif control_type == "Edit":
            if name in (MONTH_LABEL, ORGS_LABEL):
                value = vi.get_text(el).strip()
                if value == name:  # get_text отдал подпись, а не значение
                    value = ""
                r = _rect(el)
                if name == MONTH_LABEL:
                    st.month = value
                else:
                    st.organizations = value
                    orgs_right = r.right if r else None
                if r and header is None:
                    header = (r.top, r.bottom)
        elif control_type == "Text":
            if LOADING_MARK in low:
                st.loading = True
            elif RUNNING_MARK in low:
                st.running = True
                st.current_op = name
            elif name and name not in (MONTH_LABEL, ORGS_LABEL, MESSAGES_LABEL) \
                    and "Предприятие" not in name and "Enterprise" not in name:
                texts.append((name, _rect(el)))

    # Строка состояния — Text в той же строке, что поля «Месяц/Организации»,
    # правее них. Не нашлась по координатам — любой оставшийся Text формы
    # (других на этой форме нет: строки таблицы — Custom, не Text).
    in_row = []
    if header:
        top, bottom = header
        for name, r in texts:
            if r is None:
                continue
            middle = (r.top + r.bottom) / 2
            if top - 8 <= middle <= bottom + 8 and (orgs_right is None or r.left >= orgs_right - 2):
                in_row.append(name)
    st.status = " | ".join(in_row or [name for name, _ in texts])
    return st


def open_form(win, attempts: int = 2) -> None:
    """
    Раздел → «Закрытие месяца». Каждый шаг подтверждается появлением
    следующего элемента (click_until): у 1С виртуальный клик иногда
    «проходит» вхолостую, и без проверки код шёл бы дальше вслепую.
    """
    run_button = win.child_window(title=RUN_BUTTON, control_type="Button")
    if run_button.exists(timeout=1):
        print(f"  [1С] Форма «{FORM_TITLE}» уже открыта.")
        return

    section = win.child_window(title=SECTION_TITLE, control_type="TabItem")
    command = win.child_window(title=COMMAND_TITLE, control_type="MenuItem", found_index=0)
    # Форма открылась — видно и по кнопке, и по заголовку вкладки. Заголовок
    # появляется раньше кнопки (на сервере форма грузится дольше), и без него
    # медленное открытие принималось за «клик без эффекта» и кликалось снова.
    form_tab = win.child_window(title=FORM_TITLE, control_type="Pane")

    def opened() -> bool:
        return run_button.exists(timeout=0.5) or form_tab.exists(timeout=0.3)

    # 1С запущена со ссылкой на эту форму (onec_launcher.START_LINK) — обычно
    # форма открывается сама. Не появилась — идём кликами через раздел.
    if START_LINK:
        deadline = time.time() + LINK_WAIT_SEC
        while not opened() and time.time() < deadline:
            time.sleep(0.5)
        if not opened():
            print("  [1С] Форма по ссылке сама не открылась — открываю через раздел.")

    for attempt in range(1, attempts + 1):
        try:
            dismiss_1c_message_boxes()
            if opened():
                break
            if not command.exists(timeout=0.5):
                print(f"  [1С] Открываю раздел «{SECTION_TITLE}»...")
                press(win, section, verify=lambda: command.exists(timeout=0.5) or opened(),
                      what=f"раздел «{SECTION_TITLE}»", quiet_timeout=8, real_timeout=10)
            if not opened():
                print(f"  [1С] Нажимаю «{COMMAND_TITLE}»...")
                press(win, command, verify=opened, what=f"пункт «{COMMAND_TITLE}»",
                      quiet_timeout=8, real_timeout=20)
            break
        except Exception as e:  # noqa: BLE001 — ещё заход в том же окне
            if attempt == attempts:
                raise
            print(f"  [1С] Форма не открылась (заход {attempt}/{attempts}): {e}")
            print("  [1С] Закрываю всплывшее и пробую ещё раз через 5 c...")
            dismiss_1c_message_boxes()
            escape_stray_dialogs()
            time.sleep(5)

    if not run_button.exists(timeout=60):
        raise RuntimeError(
            f"Форма «{FORM_TITLE}» открылась, но кнопки «{RUN_BUTTON}» на ней нет за минуту — "
            "у пользователя 1С из .env может не быть прав на закрытие месяца."
        )
    print(f"  [1С] Открылась форма «{FORM_TITLE}».")


def wait_form_ready(win, timeout_sec: float, just_opened: bool = True) -> FormState:
    """
    just_opened=False — форма уже стояла, в ней сменили месяц: на экране ещё
    секунду висит строка состояния ПРЕЖНЕГО месяца, поэтому верить ей сразу
    нельзя — ждём полные FORM_STABLE_SEC.

    «Чутка ждём, пока догрузится»: форма сначала пишет «Формирование списка
    операций закрытия месяца …» и только потом показывает таблицу и строку
    состояния. Готово — когда кнопка «Выполнить операции» на месте, а
    признаков загрузки/выполнения нет FORM_STABLE_SEC секунд подряд (и с
    открытия прошло не меньше FORM_MIN_WAIT — чтобы не проскочить момент
    до начала загрузки).
    """
    start = time.time()
    calm_since = None
    said_loading = said_running = False
    while True:
        st = read_state(win)
        if st.loading and not said_loading:
            print("  [1С] Форма формирует список операций — жду...")
            said_loading = True
        if st.running and not said_running:
            # Форма уже что-то выполняет (её запустил кто-то другой или
            # предыдущий прогон) — второй раз не жмём, ждём окончания.
            print(f"  [1С] ⚠ На форме уже идёт выполнение: {st.current_op or 'есть кнопка «Отменить»'} — жду, пока закончится.")
            said_running = True

        if st.form_open and not st.busy:
            calm_since = calm_since or time.time()
            calm = time.time() - calm_since
            # Строку состояния 1С показывает, только когда список операций уже
            # собран (пока собирает — её нет), поэтому с ней ждать дольше незачем.
            if just_opened and st.status and st.month and calm >= FORM_STABLE_WITH_STATUS:
                return st
            if calm >= FORM_STABLE_SEC and time.time() - start >= FORM_MIN_WAIT:
                return st
        else:
            calm_since = None

        if time.time() - start > timeout_sec:
            raise TimeoutError(
                f"Форма «{FORM_TITLE}» не догрузилась за {timeout_sec:.0f} c "
                f"(загрузка: {st.loading}, выполнение: {st.running}, кнопка на месте: {st.form_open})."
            )
        time.sleep(POLL_FORM)


def all_done(st: FormState) -> bool:
    """За выбранный месяц всё уже выполнено — нажимать нечего."""
    return ALL_DONE_MARK in (st.status or "").lower() and not st.busy


# ─────────────────────────── месяц ───────────────────────────

def _spin_point(win, up: bool):
    """
    Стрелка регулирования у поля «Месяц:» (▲/▼). Отдельных UIA-элементов у
    стрелок нет — 1С рисует их внутри поля (живьём: поле 352..568 по x,
    «...» ~527..545, стрелки ~552..568). Поэтому точка: 8 px от правого края,
    верхняя (▲) или нижняя (▼) четверть высоты. До «...» оттуда 15+ px.
    """
    edit = win.child_window(title=MONTH_LABEL, control_type="Edit").wrapper_object()
    r = edit.rectangle()
    quarter = max((r.bottom - r.top) // 4, 3)
    return edit, r.right - 8, (r.top + quarter if up else r.bottom - quarter - 1)


def _click_spin(win, up: bool, real: bool) -> None:
    if real:
        from pywinauto import mouse

        with _real_mouse(win):
            _, x, y = _spin_point(win, up)  # после вывода окна вперёд координаты могли сдвинуться
            mouse.click(button="left", coords=(x, y))
            time.sleep(0.3)
    else:
        edit, x, y = _spin_point(win, up)
        vi.click_at(edit, x, y, settle=0.3)


def _wait_month_change(win, old, timeout: float):
    end = time.time() + timeout
    while time.time() < end:
        now = parse_month(read_state(win).month)
        if now and now != old:
            return now
        time.sleep(0.4)
    return old


def set_month(win, target, form_timeout_sec: float) -> FormState:
    """
    Ставит в форме месяц target=(год, месяц) стрелками у поля «Месяц:» —
    по одному шагу, после каждого 1С заново собирает список операций.

    Сначала тихий клик (сообщением окну). ЖИВЬЁМ 30.11.2026: стрелка на него
    не реагирует — тогда, как и с меню раздела, настоящей мышью с окном 1С
    на переднем плане. Направление стрелок проверяется по факту.
    """
    st = read_state(win)
    current = parse_month(st.month)
    if current is None:
        raise RuntimeError(f"Не понял месяц в поле «{MONTH_LABEL}»: {st.month!r}")
    if current == target:
        return st

    print(f"  [1С] В форме «{st.month}», нужен «{month_title(target)}» — переставляю стрелкой у поля «{MONTH_LABEL}»...")
    real = FORCE_REAL
    up_is_forward = True
    steps_left = abs(month_index(target) - month_index(current)) * 2 + 4
    while current != target:
        if steps_left <= 0:
            raise RuntimeError(f"Не удалось поставить месяц «{month_title(target)}» — в форме «{month_title(current)}».")
        steps_left -= 1
        forward = month_index(target) > month_index(current)
        up = forward == up_is_forward
        new = current
        if not real:
            try:
                _click_spin(win, up, real=False)
            except Exception as e:  # noqa: BLE001 — дальше настоящая мышь
                print(f"  [1С] Тихий клик по стрелке упал: {e}")
            new = _wait_month_change(win, current, 3)
            if new == current:
                if not vi.desktop_available():
                    raise RuntimeError("Стрелка месяца не нажимается тихо, а настоящей мышью нельзя — нет рабочего стола.")
                print("  [1С] Тихий клик по стрелке не сработал — дальше настоящей мышью.")
                real = True
        if new == current and real:
            _click_spin(win, up, real=True)
            new = _wait_month_change(win, current, 8)
        if new == current:
            raise RuntimeError(
                f"Стрелка у поля «{MONTH_LABEL}» не сработала — месяц так и остался «{month_title(current)}»."
            )
        if (month_index(new) > month_index(current)) != forward:
            up_is_forward = not up_is_forward  # стрелки «наоборот» — учли
        current = new
        print(f"  [1С] Месяц в форме: «{month_title(current)}» — жду, пока 1С соберёт список операций...")
        st = wait_form_ready(win, form_timeout_sec, just_opened=False)
    return st


def start_operations(win, before: FormState) -> bool:
    """
    Нажимает «Выполнить операции» и убеждается, что 1С действительно начала
    работу: появилось «Выполняется операция…»/«Отменить», кнопка стала
    недоступной или строка состояния сменилась.

    Возвращает False, если нажатие видимого эффекта не дало, но за месяц и
    так «Все операции выполнены успешно» — делать было нечего, это не сбой.

    attempts=1 и длинное ожидание подтверждения — намеренно: второе нажатие
    по уже работающей форме здесь ни к чему, а признаки старта у 1С через
    веб-сервер появляются не мгновенно.
    """
    button = win.child_window(title=RUN_BUTTON, control_type="Button")

    def started() -> bool:
        st = read_state(win)
        if st.busy or st.run_enabled is False:
            return True
        return bool(before.status) and st.form_open and st.status != before.status

    print(f"  [1С] Нажимаю «{RUN_BUTTON}»...")
    try:
        press(win, button, verify=started, what=f"кнопку «{RUN_BUTTON}»",
              quiet_timeout=START_CONFIRM_TIMEOUT, real_timeout=START_CONFIRM_TIMEOUT)
    except Exception:
        if all_done(read_state(win)):
            print("  [1С] Видимого эффекта нет, но все операции за месяц уже выполнены — делать нечего.")
            return False
        raise
    print("  [1С] 1С начала выполнять операции.")
    return True


# ─────────────────────────── окна поверх формы ───────────────────────────

# Кнопки, нажатие которых ничего не решает за человека — только «прочитал».
_ACK_BUTTONS = {"ок", "ok", "закрыть", "close"}


def _process_windows(main):
    """(pid, [hwnd…]) — видимые окна того же процесса 1С, кроме главного; None, если не вышло."""
    try:
        _, pid = win32process.GetWindowThreadProcessId(main)
    except Exception:  # noqa: BLE001
        return None
    found = []

    def _cb(hwnd, _):
        try:
            if hwnd != main and win32gui.IsWindowVisible(hwnd):
                _, wpid = win32process.GetWindowThreadProcessId(hwnd)
                if wpid == pid:
                    found.append(hwnd)
        except Exception:  # noqa: BLE001
            pass
        return True

    try:
        win32gui.EnumWindows(_cb, None)
    except Exception:  # noqa: BLE001
        pass
    return pid, found


def handle_dialogs(win, seen: set) -> None:
    """
    Пока идут операции, общий «сторож» (reports.start_message_box_watchdog)
    выключен: он жмёт «Да»/«ОК» и гасит посторонние окна кнопкой «Отмена» —
    посреди закрытия месяца это могло бы ответить на вопрос 1С за человека
    или отменить операцию. Вместо него здесь:
      * окно-сообщение, где кнопки только «ОК»/«Закрыть», — пишем текст в
        лог и нажимаем «ОК» (иначе оно держит 1С);
      * любое другое окно (вопрос «Да/Нет», «Отмена», форма) — только пишем
        в лог один раз и НЕ трогаем.
    """
    main = main_hwnd(win)
    if not main:
        return
    result = _process_windows(main)
    if not result:
        return
    pid, hwnds = result
    for hwnd in hwnds:
        try:
            dlg = Application(backend="uia").connect(process=pid).window(handle=hwnd)
            buttons = [b for b in dlg.descendants(control_type="Button") if (b.window_text() or "").strip()]
            if not buttons:
                continue  # всплывающая подсказка/уведомление — не мешает
            texts = [t.window_text().strip() for t in dlg.descendants(control_type="Text")]
            message = " | ".join(t for t in texts if t)[:500]
            captions = [(b.window_text() or "").strip() for b in buttons]
            title = (win32gui.GetWindowText(hwnd) or "").strip()
        except Exception:  # noqa: BLE001
            continue

        # Кнопки заголовка окна («Закрыть», «Свернуть», «Справка»…) есть у
        # любого окна 1С — учитываем только кнопки, по которым видно смысл.
        meaningful = [c for c in captions if c.lower() not in {"свернуть", "развернуть", "справка", "еще", "ещё"}]
        if meaningful and all(c.lower() in _ACK_BUTTONS for c in meaningful) and message:
            button = next(b for b in buttons if (b.window_text() or "").strip().lower() in _ACK_BUTTONS)
            print(f"  [1С] Сообщение 1С: {message} — нажимаю «{button.window_text().strip()}».")
            try:
                vi.click(button, settle=0.5)
            except Exception as e:  # noqa: BLE001
                print(f"  [1С] ⚠ Не смог закрыть сообщение: {e}")
            continue

        key = (hwnd, message, tuple(captions))
        if key not in seen:
            seen.add(key)
            print(f"  [1С] ⚠ Поверх формы окно «{title}»: {message or '(без текста)'} "
                  f"[кнопки: {', '.join(captions)}] — не трогаю, жду.")


def wait_operations(win, timeout_min: int, stable_sec: int, progress=None) -> tuple:
    """
    Ждёт, пока 1С выполнит все операции. Возвращает (итоговое состояние,
    сколько секунд заняло).

    Закончено — когда признаков работы («Выполняется операция…»,
    «Отменить», «Формирование списка…») нет stable_sec секунд подряд: между
    операциями 1С может на мгновение перерисовать форму, один спокойный
    опрос — ещё не конец.

    progress (odata.Progress) подтверждает конец быстрее: форма спокойна И в
    базе не идёт ни одна операция, а хотя бы одна с начала прогона закончена —
    два опроса подряд, и готово, без stable_sec тишины. OData молчит — ждём,
    как раньше.
    """
    start = time.time()
    confirmed = 0
    calm_since = None
    lost_since = None
    last_op = None
    last_note = start
    seen_dialogs: set = set()
    while True:
        handle_dialogs(win, seen_dialogs)
        st = read_state(win)
        now = time.time()

        if not st.form_open and not st.busy:
            # Дерево не прочиталось или форма пропала: «готово» так не считаем.
            calm_since = None
            lost_since = lost_since or now
            if now - lost_since > FORM_LOST_LIMIT_SEC:
                raise RuntimeError(
                    f"Форма «{FORM_TITLE}» не видна уже {FORM_LOST_LIMIT_SEC // 60} мин — "
                    "не могу понять, идут ли операции."
                )
        elif st.busy:
            lost_since = None
            calm_since = None
            confirmed = 0
            minutes = (now - start) / 60
            if st.current_op and st.current_op != last_op:
                print(f"  [1С] {minutes:5.1f} мин — {st.current_op}")
                last_op = st.current_op
                last_note = now
            elif now - last_note >= PROGRESS_EVERY_SEC:
                print(f"  [1С] {minutes:5.1f} мин — всё ещё выполняется...")
                last_note = now
        else:
            lost_since = None
            calm_since = calm_since or now
            if now - calm_since >= stable_sec:
                return st, now - start
            # Форма спокойна — спрашиваем базу (во время работы её не дёргаем).
            if progress is not None and progress.refresh() and not progress.running and progress.done():
                confirmed += 1
                if confirmed >= 2:
                    return st, now - start
                time.sleep(CONFIRM_PAUSE_SEC)
                continue
            confirmed = 0

        if now - start > timeout_min * 60:
            raise OperationTimeout(
                f"Операции закрытия месяца не закончились за {timeout_min} мин "
                f"(последняя: {last_op or '—'}). 1С оставлена открытой — посмотри на сервере."
            )
        time.sleep(POLL_RUN)


def read_messages(win, limit: int = 20) -> list:
    """Тексты из панели «Сообщения:» внизу формы (ошибки и замечания операций)."""
    found = []
    try:
        lists = win.descendants(control_type="List")
    except Exception:  # noqa: BLE001
        return found
    for lst in lists:
        try:
            items = lst.descendants()
        except Exception:  # noqa: BLE001
            continue
        for item in items:
            try:
                text = (item.window_text() or "").strip()
            except Exception:  # noqa: BLE001
                continue
            if text and text != MESSAGES_LABEL and text not in found:
                found.append(text)
                if len(found) >= limit:
                    return found
    return found
