"""Hỗ trợ DPI scaling trên Windows để giao diện không bị mờ."""

import ctypes

UI_SCALE: float = 1.0


def enable_dpi_awareness() -> None:
    global UI_SCALE
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    try:
        dpi = ctypes.windll.user32.GetDpiForSystem()
        if dpi > 0:
            UI_SCALE = dpi / 96.0
    except Exception:
        UI_SCALE = 1.0


def px(value: int | float) -> int:
    return max(1, int(round(value * UI_SCALE)))
