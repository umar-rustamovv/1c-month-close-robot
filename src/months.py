"""
Месяцы закрытия: разбор того, что пишет 1С в поле «Месяц:», и выбор месяца
по умолчанию. Без тяжёлых зависимостей — им пользуются и прогон, и бот.

1С пишет месяц на языке интерфейса платформы: здесь «Ноябрь 2026», на
сервере (английская платформа) — «November 2026». Сравниваем по (год, месяц).
"""
import re
from datetime import datetime, timedelta

_NAMES = {
    1: ("январ", "january"), 2: ("феврал", "february"), 3: ("март", "march"),
    4: ("апрел", "april"), 5: ("май", "may"), 6: ("июн", "june"),
    7: ("июл", "july"), 8: ("август", "august"), 9: ("сентябр", "september"),
    10: ("октябр", "october"), 11: ("ноябр", "november"), 12: ("декабр", "december"),
}
RU = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
      "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
RU_SHORT = ["Янв", "Фев", "Мар", "Апр", "Май", "Июн", "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"]


def parse_month(text: str):
    """«Ноябрь 2026» / «November 2026» → (2026, 11); не похоже на месяц — None."""
    low = (text or "").lower()
    year = re.search(r"\b(\d{4})\b", low)
    if not year:
        return None
    for num, names in _NAMES.items():
        if any(name in low for name in names):
            return int(year.group(1)), num
    return None


def parse_spec(spec: str):
    """«11.2026», «11/2026», «2026-11» → (2026, 11); иначе None."""
    spec = (spec or "").strip()
    m = re.fullmatch(r"(\d{1,2})[./-](\d{4})", spec) or None
    if m:
        month, year = int(m.group(1)), int(m.group(2))
    else:
        m = re.fullmatch(r"(\d{4})[./-](\d{1,2})", spec)
        if not m:
            return None
        year, month = int(m.group(1)), int(m.group(2))
    return (year, month) if 1 <= month <= 12 and 2000 <= year <= 2100 else None


def title(ym) -> str:
    return f"{RU[ym[1] - 1]} {ym[0]}"


def spec(ym) -> str:
    return f"{ym[1]:02d}.{ym[0]}"


def index(ym) -> int:
    return ym[0] * 12 + ym[1]


def auto_month(now: datetime):
    """
    Какой месяц закрывать, если не сказано явно: месяц текущего дня. Ночной
    запуск в 00:00 закрывает день, который только что закончился, поэтому до
    06:00 берётся вчерашний день: в полночь на 1-е число — прошлый месяц,
    иначе его последний день так и не попал бы в закрытие.
    """
    day = now - timedelta(hours=6)
    return day.year, day.month


def recent(now: datetime, count: int = 4) -> list:
    """Последние count месяцев, от старого к текущему — для кнопок бота."""
    out = []
    year, month = now.year, now.month
    for _ in range(count):
        out.append((year, month))
        month -= 1
        if month == 0:
            year, month = year - 1, 12
    return list(reversed(out))
