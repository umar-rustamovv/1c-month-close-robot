"""
Ход закрытия месяца через OData — ТОЛЬКО ЧТЕНИЕ, без окна 1С.

Регистр «ВыполнениеОперацийЗакрытияМесяца» 1С ведёт сама: по каждой операции
месяца — когда началась, когда закончилась, сколько заняла, были ли ошибки и
идёт ли сейчас. Проверено 28.12.2026 на живом прогоне с сервера: строка
меняется в ту же секунду, что и операция.

Чего OData НЕ умеет (проверено по $metadata нашей базы): запустить «Выполнить
операции». Из действий там только Post/Unpost документа, Start/ExecuteTask
бизнес-процессов и чтение остатков. Поэтому нажимает по-прежнему робот, а
отсюда он узнаёт, что 1С закончила.

И не решаем по OData, что месяц «уже закрыт»: в заданиях к пересчёту нет
распределения расходов и доходов. Это решает форма 1С.

Адрес — та же база, что в ONEC_CONNECTION_STRING (или ONEC_ODATA_URL), логин —
ONEC_ODATA_USER / ONEC_ODATA_PASSWORD, а если пусто — 1c_login / 1c_password.
"""
import os
import re
from dataclasses import dataclass
from datetime import datetime
from urllib.parse import quote

import requests

DEFAULT_BASE = "https://erp.example.com/trade"
REGISTER = "InformationRegister_ВыполнениеОперацийЗакрытияМесяца"

TITLES = {
    "ФормированиеДвиженийПоРасчетамСПартнерамиИПереоценкаРасчетов": "взаиморасчёты",
    "ПереоценкаДенежныхСредствИФинансовыхИнструментов": "переоценка денег",
    "РасчетПартийИСебестоимости": "себестоимость",
    "АннулированиеПодарочныхСертификатов": "подарочные сертификаты",
    "ОформлениеДокументовРаспределенияРасходовПоНаправлениямДеятельности": "документы распределения расходов",
    "РаспределениеРасходовПоНаправлениямДеятельности": "распределение расходов",
    "РаспределениеДоходовПоНаправлениямДеятельности": "распределение доходов",
    "ФормированиеСводныхСправокНДС": "сводные справки НДС",
    "ФормированиеЗаписейКнигПокупокИПродаж": "книги покупок и продаж",
}


class ODataError(RuntimeError):
    pass


@dataclass
class Operation:
    title: str
    started: datetime
    seconds: float
    running: bool
    errors: bool


def base_url() -> str:
    explicit = os.environ.get("ONEC_ODATA_URL", "").strip()
    if explicit:
        return explicit.rstrip("/") + "/"
    # Та же база, что открывает робот: тестовая копия — значит, и OData тестовая.
    match = re.search(r'ws\s*=\s*"?([^";]+)', os.environ.get("ONEC_CONNECTION_STRING", ""), re.IGNORECASE)
    return (match.group(1).strip() if match else DEFAULT_BASE).rstrip("/") + "/odata/standard.odata/"


def _auth() -> tuple:
    env = os.environ
    user, password = env.get("ONEC_ODATA_USER", "").strip(), env.get("ONEC_ODATA_PASSWORD", "").strip()
    if not user:
        user, password = env.get("1c_login", "").strip(), env.get("1c_password", "").strip()
    # 1С ждёт логин и пароль в UTF-8 (кириллица в имени пользователя).
    return user.encode("utf-8"), password.encode("utf-8")


def _when(value) -> datetime:
    return datetime.strptime(str(value)[:19], "%Y-%m-%dT%H:%M:%S")


def operations(month, timeout: float = 10) -> list:
    """Операции закрытия месяца month=(год, месяц), от ранней к поздней. Не вышло — ODataError."""
    condition = f"ПериодРасчета eq datetime'{month[0]:04d}-{month[1]:02d}-01T00:00:00'"
    # Пробелы — именно %20: «+», который ставит requests, 1С читает как оператор.
    url = f"{base_url()}{quote(REGISTER)}?$format=json&$filter={quote(condition, safe=chr(39) + ':-')}"
    try:
        resp = requests.get(url, auth=_auth(), timeout=timeout)
        if not resp.ok:
            raise ODataError(f"HTTP {resp.status_code}")
        resp.encoding = "utf-8"
        rows = resp.json()["value"]
        found = [Operation(title=TITLES.get(r["Операция"], r["Операция"]),
                           started=_when(r["ДатаНачала"]),
                           seconds=int(r["Длительность"] or 0) / 1000,
                           running=bool(r["РасчетВыполняется"]),
                           errors=bool(r["БылиОшибки"])) for r in rows]
    except ODataError:
        raise
    except Exception as e:  # noqa: BLE001 — сеть, не JSON, другой состав полей
        # Без текста исключения requests: в нём бывает адрес целиком.
        raise ODataError(type(e).__name__) from None
    return sorted(found, key=lambda op: op.started)


class Progress:
    """
    Ход ОДНОГО прогона: что 1С выполняет сейчас и что выполнила с его начала.

    OData здесь — ускорение, а не условие работы: не отвечает — known=False, и
    прогон ждёт по окну 1С, как раньше. Время начала берём из самого регистра
    (снимок до нажатия), а не с часов машины: у сервера пояс другой.
    """
    MAX_FAILS = 3

    def __init__(self, month):
        self.month = month
        self.fails = 0
        self.known = False
        self.ops: list = []
        self.refresh()
        self.before = {op.title: op.started for op in self.ops if not op.running} if self.known else None

    def refresh(self) -> bool:
        if self.fails >= self.MAX_FAILS:
            return False
        try:
            self.ops, self.known, self.fails = operations(self.month), True, 0
        except ODataError as e:
            self.known = False
            self.fails += 1
            tail = " — дальше слежу только по окну 1С" if self.fails >= self.MAX_FAILS else ""
            print(f"  [OData] не ответила ({e}){tail}")
        return self.known

    @property
    def running(self):
        return next((op for op in self.ops if op.running), None)

    def done(self) -> list:
        """Операции, выполненные с начала прогона."""
        if self.before is None:
            return []
        return [op for op in self.ops if not op.running and self.before.get(op.title) != op.started]
