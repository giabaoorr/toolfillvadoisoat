"""Điểm khởi chạy Tool Auto Fill & Đối Soát Hồ Sơ PDF."""

from __future__ import annotations

import tkinter as tk

from app_paths import set_app_icon
from gui import DND_AVAILABLE, HoSoApp
from ui_scale import enable_dpi_awareness

if DND_AVAILABLE:
    from tkinterdnd2 import TkinterDnD


def main() -> None:
    enable_dpi_awareness()
    root = TkinterDnD.Tk() if DND_AVAILABLE else tk.Tk()
    set_app_icon(root)
    HoSoApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
