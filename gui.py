"""Cửa sổ chính: 3 tab Auto fill Hồ sơ | Đối soát & Sửa | Cấu hình."""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk
import sv_ttk

from tab_autofill import AutoFillHosoTab
from tab_excel_view import ExcelViewTab
from tab_reconcile import ReconcileHosoTab
from tab_settings import SettingsTab
from ui_scale import px

try:
    from tkinterdnd2 import DND_FILES
    DND_AVAILABLE = True
except Exception:
    DND_FILES = None
    DND_AVAILABLE = False

APP_TITLE = "Tool Auto Fill & Đối Soát Hồ Sơ PDF"


class HoSoApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        sv_ttk.set_theme("light")

        style = ttk.Style()
        style.configure("Treeview", rowheight=px(24))

        w = min(px(1320), max(px(960), self.root.winfo_screenwidth() - px(80)))
        h = min(px(820), max(px(640), self.root.winfo_screenheight() - px(100)))
        self.root.geometry(f"{w}x{h}")
        self.root.minsize(px(900), px(580))

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=px(8), pady=px(8))

        self.autofill = AutoFillHosoTab(
            self.notebook, on_open_reconcile=self._open_reconcile_from_autofill
        )
        self.settings_tab = SettingsTab(
            self.notebook, on_change=lambda: self.reconcile.on_settings_changed()
        )
        self.reconcile = ReconcileHosoTab(
            self.notebook,
            get_check_letters=lambda: self.settings_tab.check_letters,
            on_headers_loaded=self.settings_tab.set_columns,
        )
        self.excel_view = ExcelViewTab(
            self.notebook,
            get_autofill_session=lambda: self.autofill.session,
            get_reconcile_session=lambda: self.reconcile.session,
            on_jump_to_reconcile_row=self._jump_to_reconcile_row,
        )

        self.notebook.add(self.autofill, text="Auto fill Hồ sơ")
        self.notebook.add(self.reconcile, text="Đối soát & Sửa")
        self.notebook.add(self.excel_view, text="Xem Excel")
        self.notebook.add(self.settings_tab, text="Cấu hình")

        self._current_tab = self.autofill
        self._active_work_tab = self.autofill
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        if DND_AVAILABLE and hasattr(self.root, "drop_target_register"):
            self.autofill.set_hint(
                "Có thể kéo thả file Excel hồ sơ hoặc thư mục PDF vào cửa sổ. "
                "Quy đổi trang tự động: 1 A3 = 2 A4, 2 A5 = 1 A4."
            )
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind("<<Drop>>", self.on_drop)

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def on_drop(self, event) -> None:
        paths = list(self.root.tk.splitlist(event.data))
        current = self.notebook.nametowidget(self.notebook.select())
        if hasattr(current, "on_drop"):
            current.on_drop(paths)

    def _open_reconcile_from_autofill(
        self, excel_path: str, pdf_folder: str | None
    ) -> None:
        self.autofill.reset()
        self._current_tab = self.reconcile
        self._active_work_tab = self.reconcile
        self.notebook.select(self.reconcile)
        self.reconcile.open_from_autofill(excel_path, pdf_folder)

    def _jump_to_reconcile_row(self, row_idx: int) -> None:
        self._current_tab = self.reconcile
        self._active_work_tab = self.reconcile
        self.notebook.select(self.reconcile)
        iid = str(row_idx)
        if self.reconcile.tree.exists(iid):
            self.reconcile.tree.selection_set(iid)
            self.reconcile.tree.focus(iid)
            self.reconcile.tree.see(iid)
            self.reconcile._show_row(row_idx)

    def _work_tab(self, tab):
        if tab is self.settings_tab:
            return self.reconcile
        if tab is self.excel_view:
            return None
        return tab

    def _on_tab_changed(self, _event=None) -> None:
        new_tab = self.notebook.nametowidget(self.notebook.select())
        new_work = self._work_tab(new_tab)

        # Chuyển sang tab Xem Excel: không hỏi lưu, tự đồng bộ xem dữ liệu đang làm việc
        if new_tab is self.excel_view:
            self._current_tab = new_tab
            pref = "reconcile" if self._active_work_tab is self.reconcile else "autofill"
            self.excel_view.on_tab_activated(preferred_work=pref)
            return

        if new_work is not None and self._active_work_tab is not new_work:
            if not self._leave(self._active_work_tab):
                self.notebook.select(self._current_tab)
                return
            self._active_work_tab = new_work
        self._current_tab = new_tab

    def _leave(self, tab) -> bool:
        if not getattr(tab, "has_changes", False):
            return True
        name = "Auto fill Hồ sơ" if tab is self.autofill else "Đối soát & Sửa"
        ans = messagebox.askyesnocancel(
            "Lưu trước khi chuyển?",
            f'Tab "{name}" có thay đổi chưa lưu:\n{tab.session.path}\n\n'
            "Lưu trước khi chuyển tab?\n"
            "  • Yes: lưu (ghi đè file gốc) rồi chuyển\n"
            "  • No: không lưu, bỏ thay đổi rồi chuyển\n"
            "  • Cancel: ở lại tab này",
            icon="warning",
        )
        if ans is None:
            return False
        if ans:
            if not tab.save_now():
                return False
        tab.reset()
        return True

    def on_close(self) -> None:
        unsaved: list[str] = []
        if self.autofill.has_changes:
            unsaved.append("Auto fill Hồ sơ")
        if self.reconcile.has_changes:
            unsaved.append("Đối soát & Sửa")
        if unsaved:
            if not messagebox.askyesno(
                "Chưa lưu",
                f"Có thay đổi chưa lưu ở tab: {', '.join(unsaved)}.\n\nVẫn thoát?",
            ):
                return
        self.root.destroy()
