"""
Общая подготовка процесса — ДО любого импорта pywinauto/UIA.

1. DPI-осведомлённость. ЖИВЬЁМ 28.10.2026 (проект daily report): при
   подключении к серверу по RDP с ноутбука с масштабом 125% сессия сервера
   тоже получает 125%. Процесс без DPI-осведомлённости видит «виртуальные»
   координаты, а UIA отдаёт настоящие пиксели — клики уходили мимо, и все
   попытки проходили «без видимого эффекта». При 100% это ничего не меняет.

2. .env проекта загружается здесь, по абсолютному пути: Планировщик задач и
   ручной запуск стартуют из разных папок, а load_dotenv() без пути ищет
   файл от текущей папки.
"""
import ctypes
from pathlib import Path

try:
    # Per-Monitor v2 (Windows 10 1703+)
    ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
except Exception:  # noqa: BLE001
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:  # noqa: BLE001
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:  # noqa: BLE001
            pass

try:
    from dotenv import load_dotenv

    # override=True: прогон, запущенный кнопкой бота, наследует окружение
    # бота — то есть .env на момент старта бота. Живьём 04.12.2026 так
    # «готово» не пришло в группу, которую дописали в .env после старта бота.
    # Теперь каждый процесс берёт значения из .env с диска.
    load_dotenv(Path(__file__).resolve().parent.parent / ".env", override=True)
except Exception:  # noqa: BLE001 — без python-dotenv скажет check_setup.py
    pass
