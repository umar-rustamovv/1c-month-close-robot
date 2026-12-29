"""
Картинка окна 1С — итог закрытия месяца и экран в момент сбоя.

Значки состояния операций (красный крестик / зелёная галка / ошибка) 1С
через UIA не отдаёт, поэтому итог честнее всего показать картинкой.

Сначала PrintWindow — окно рисует себя само, даже если его перекрывает
другое окно. Не вышло (или картинка пустая) — обычный снимок области
экрана, где стоит окно.
"""
import ctypes
from pathlib import Path

import win32gui

_PW_RENDERFULLCONTENT = 2


def _print_window(hwnd):
    import win32ui
    from PIL import Image

    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    width, height = right - left, bottom - top
    if width <= 0 or height <= 0:
        return None
    hwnd_dc = win32gui.GetWindowDC(hwnd)
    mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
    save_dc = mfc_dc.CreateCompatibleDC()
    bitmap = win32ui.CreateBitmap()
    try:
        bitmap.CreateCompatibleBitmap(mfc_dc, width, height)
        save_dc.SelectObject(bitmap)
        ok = ctypes.windll.user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), _PW_RENDERFULLCONTENT)
        if not ok:
            return None
        info = bitmap.GetInfo()
        bits = bitmap.GetBitmapBits(True)
        image = Image.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]), bits, "raw", "BGRX", 0, 1)
    finally:
        win32gui.DeleteObject(bitmap.GetHandle())
        save_dc.DeleteDC()
        mfc_dc.DeleteDC()
        win32gui.ReleaseDC(hwnd, hwnd_dc)
    # Совсем чёрная картинка — PrintWindow «отработал», но окно не нарисовалось.
    extrema = image.convert("L").getextrema()
    if extrema == (0, 0):
        return None
    return image


def _grab_screen(hwnd):
    from PIL import ImageGrab

    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    return ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)


def capture_window(hwnd, path) -> Path | None:
    """Сохраняет картинку окна hwnd в path (PNG). None — если снять не вышло."""
    if not hwnd:
        return None
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    for grab in (_print_window, _grab_screen):
        try:
            image = grab(hwnd)
        except Exception as e:  # noqa: BLE001 — картинка не должна ронять прогон
            print(f"  (снимок окна: {grab.__name__} не сработал: {e})")
            continue
        if image is not None:
            image.save(path)
            return path
    return None
