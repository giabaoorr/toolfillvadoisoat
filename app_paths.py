"""Đường dẫn thư mục ứng dụng và gắn biểu tượng cửa sổ."""

import os
import sys


def is_built() -> bool:
    return bool(getattr(sys, "frozen", False)) or "__compiled__" in globals()


def app_dir() -> str:
    if is_built():
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def set_app_icon(window) -> None:
    ico = os.path.join(app_dir(), "logo.ico")
    if os.path.isfile(ico):
        try:
            window.iconbitmap(default=ico)
        except Exception:
            pass
