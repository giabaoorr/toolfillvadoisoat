"""Tab Cấu hình: chọn các cột cần kiểm tra ô trống cho tab Đối soát."""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

from settings_store import load_settings, save_settings
from ui_scale import px


class SettingsTab(ttk.Frame):
    def __init__(self, master, on_change=None) -> None:
        super().__init__(master, padding=px(12))
        self.on_change = on_change
        self.settings = load_settings()
        self.vars: dict[str, tk.BooleanVar] = {}
        self._build_widgets()
        self.set_columns(None)

    @property
    def check_letters(self) -> list[str]:
        return list(self.settings.get("check_columns", []))

    def _build_widgets(self) -> None:
        ttk.Label(
            self,
            text="Các cột cần kiểm tra ô trống (dùng cho tab Đối soát & Sửa):",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")

        self.hint_var = tk.StringVar()
        ttk.Label(self, textvariable=self.hint_var, foreground="gray").pack(
            anchor="w", pady=(px(4), px(8))
        )

        bar = ttk.Frame(self)
        bar.pack(fill="x", pady=(0, px(8)))
        ttk.Button(bar, text="Chọn tất cả", command=lambda: self._set_all(True)).pack(side="left")
        ttk.Button(bar, text="Bỏ chọn tất cả", command=lambda: self._set_all(False)).pack(
            side="left", padx=(px(8), 0)
        )

        holder = ttk.Frame(self)
        holder.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(holder, highlightthickness=0)
        scroll = ttk.Scrollbar(holder, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scroll.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.inner = ttk.Frame(self.canvas)
        self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind(
            "<Configure>",
            lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.bind(
            "<MouseWheel>",
            lambda e: self.canvas.yview_scroll(-1 * int(e.delta / 120), "units"),
        )

    def set_columns(self, headers: list[tuple[int, str, str]] | None) -> None:
        for child in self.inner.winfo_children():
            child.destroy()
        self.vars.clear()

        selected = set(self.check_letters)
        if not headers:
            self.hint_var.set(
                "Mở file Excel hồ sơ ở tab Đối soát để hiện danh sách cột. "
                f"Đang chọn mặc định: {', '.join(sorted(selected))}"
            )
            return

        self.hint_var.set("Tích vào các cột cần kiểm tra trống. Cấu hình tự lưu vào settings.json.")
        for _col, letter, name in headers:
            var = tk.BooleanVar(value=letter in selected)
            self.vars[letter] = var
            label = f"{letter} – {name}" if name else letter
            ttk.Checkbutton(
                self.inner, text=label, variable=var, command=self._changed
            ).pack(anchor="w", pady=px(2))

    def _set_all(self, value: bool) -> None:
        for var in self.vars.values():
            var.set(value)
        if self.vars:
            self._changed()

    def _changed(self) -> None:
        letters = [letter for letter, var in self.vars.items() if var.get()]
        self.settings["check_columns"] = letters
        save_settings(self.settings)
        if self.on_change:
            self.on_change()
