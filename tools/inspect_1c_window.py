"""
Разведка интерфейса 1С.

Использование:
  python tools/inspect_1c_window.py                 # найдёт окно 1С само (по заголовку)
  python tools/inspect_1c_window.py --pid 20376      # подключиться по PID процесса
  python tools/inspect_1c_window.py --title "Demo Trade"

Результат пишется в tools/last_dump.txt (UTF-8), т.к. консоль Windows часто
ломает кириллицу. Присылай содержимое этого файла.
"""
import argparse
import sys
from pathlib import Path

from pywinauto import Desktop
from pywinauto.application import Application

OUTPUT_FILE = Path(__file__).parent / "last_dump.txt"


def find_pid_by_title(title_substring: str) -> int | None:
    for w in Desktop(backend="uia").windows():
        text = w.window_text()
        if title_substring.lower() in text.lower():
            return w.process_id()
    return None


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pid", type=int, default=None)
    parser.add_argument("--title", type=str, default=None)
    args = parser.parse_args()

    pid = args.pid
    if pid is None:
        title_substring = args.title or "1c"
        pid = find_pid_by_title(title_substring)
        if pid is None:
            # запасной вариант — искать по обеим формам "1C"/"1С"
            pid = find_pid_by_title("1С")

    if pid is None:
        print("Окно не найдено. Видимые окна:")
        for w in Desktop(backend="uia").windows():
            if w.window_text().strip():
                print(" -", w.window_text())
        sys.exit(1)

    app = Application(backend="uia").connect(process=pid)
    win = app.top_window()
    win.print_control_identifiers(filename=str(OUTPUT_FILE))

    # pywinauto пишет файл в кодировке консоли (обычно cp1251 на RU Windows) —
    # перекодируем в UTF-8, чтобы файл можно было читать напрямую.
    raw = OUTPUT_FILE.read_text(encoding="cp1251")
    OUTPUT_FILE.write_text(raw, encoding="utf-8")

    print(f"Готово. Дерево элементов записано в: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
