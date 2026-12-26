"""Các widget dùng chung: nút Mở, ô nhập tự xuống dòng WrapField, hộp thoại chọn nhiều Ngôn ngữ."""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import messagebox, ttk

from catalog import LANGUAGE_OPTIONS, format_languages, format_option_label, parse_languages
from ui_scale import px


def open_path(path: str) -> None:
    if not path or not os.path.exists(path):
        messagebox.showerror("Không mở được", f"Đường dẫn không tồn tại:\n{path}")
        return
    try:
        os.startfile(path)
    except Exception as exc:
        messagebox.showerror("Không mở được", str(exc))


def make_open_button(
    parent, variable: tk.StringVar, style: str = "TButton"
) -> ttk.Button:
    btn = ttk.Button(
        parent,
        text="Mở",
        style=style,
        command=lambda: open_path(variable.get()),
    )

    def sync(*_args):
        p = variable.get()
        if p and os.path.exists(p):
            btn.state(["!disabled"])
        else:
            btn.state(["disabled"])

    variable.trace_add("write", sync)
    sync()
    return btn


class WrapField(tk.Text):
    """Ô nhập tự xuống dòng, tự co giãn chiều cao theo nội dung, gắn 2 chiều với StringVar."""

    BORDER = "#c8c8c8"
    FOCUS = "#005fb8"
    READONLY_BG = "#f3f3f3"

    def __init__(
        self,
        master,
        variable: tk.StringVar,
        *,
        readonly: bool = False,
        max_lines: int = 5,
    ) -> None:
        super().__init__(
            master,
            wrap="word",
            height=1,
            undo=True,
            font="TkTextFont",
            relief="flat",
            bd=0,
            padx=px(6),
            pady=px(4),
            highlightthickness=1,
            highlightbackground=self.BORDER,
            highlightcolor=self.FOCUS,
            background=self.READONLY_BG if readonly else "white",
            foreground="#555555" if readonly else "#1c1c1c",
        )
        self.var = variable
        self.readonly = readonly
        self.max_lines = max_lines
        self._syncing = False
        self._fit_job = None

        self.var.trace_add("write", self._from_var)
        self.bind("<<Modified>>", self._on_modified)
        self.bind("<Configure>", lambda _e: self._schedule_fit())
        self.bind("<Return>", lambda _e: "break")
        self.bind("<KP_Enter>", lambda _e: "break")
        self.bind("<Tab>", self._focus_next)
        self.bind("<Shift-Tab>", self._focus_prev)

        self._from_var()
        if readonly:
            self.configure(state="disabled")
        self._schedule_fit()

    def _from_var(self, *_args) -> None:
        if self._syncing:
            return
        text = self.var.get()
        cur = self.get("1.0", "end-1c")
        if cur == text:
            return
        self._syncing = True
        try:
            was_disabled = self.cget("state") == "disabled"
            if was_disabled:
                self.configure(state="normal")
            self.delete("1.0", "end")
            self.insert("1.0", text)
            self.edit_modified(False)
            self.edit_reset()
            if was_disabled:
                self.configure(state="disabled")
        finally:
            self._syncing = False
        self._schedule_fit()

    def _on_modified(self, _event=None) -> None:
        if not self.edit_modified():
            return
        self.edit_modified(False)
        if self._syncing:
            return
        self._syncing = True
        try:
            self.var.set(self.get("1.0", "end-1c"))
        finally:
            self._syncing = False
        self._schedule_fit()

    def set_readonly(self, readonly: bool) -> None:
        self.readonly = readonly
        self.configure(
            state="disabled" if readonly else "normal",
            background=self.READONLY_BG if readonly else "white",
            foreground="#555555" if readonly else "#1c1c1c",
        )

    def _schedule_fit(self) -> None:
        if self._fit_job is not None:
            self.after_cancel(self._fit_job)
        self._fit_job = self.after_idle(self._fit)

    def _fit(self) -> None:
        self._fit_job = None
        if self.winfo_width() <= 1:
            return
        try:
            count = self.count("1.0", "end-1c", "displaylines")
            lines = count[0] if count else 1
        except Exception:
            lines = 1
        target = max(1, min(self.max_lines, int(lines)))
        if int(self.cget("height")) != target:
            self.configure(height=target)

    def _focus_next(self, _event=None):
        self.tk_focusNext().focus_set()
        return "break"

    def _focus_prev(self, _event=None):
        self.tk_focusPrev().focus_set()
        return "break"


def ask_languages_dialog(parent, current_value: str) -> str | None:
    """Mở hộp thoại chọn nhiều ngôn ngữ (01..11). Trả về chuỗi '01, 02' hoặc None nếu Hủy."""
    dlg = tk.Toplevel(parent)
    dlg.title("Chọn ngôn ngữ (có thể chọn nhiều)")
    dlg.resizable(False, False)
    dlg.transient(parent.winfo_toplevel())

    selected = set(parse_languages(current_value))
    result: dict[str, str | None] = {"value": None}

    frm = ttk.Frame(dlg, padding=px(12))
    frm.pack(fill="both", expand=True)

    ttk.Label(
        frm,
        text="Tích chọn một hoặc nhiều ngôn ngữ:",
        font=("Segoe UI", 10, "bold"),
    ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, px(8)))

    vars_map: dict[str, tk.BooleanVar] = {}
    for idx, (code, label) in enumerate(LANGUAGE_OPTIONS):
        var = tk.BooleanVar(value=code in selected)
        vars_map[code] = var
        col = idx // 6
        row = (idx % 6) + 1
        ttk.Checkbutton(
            frm,
            text=format_option_label(code, label),
            variable=var,
        ).grid(row=row, column=col, sticky="w", padx=(0, px(16)), pady=px(2))

    btn_bar = ttk.Frame(frm)
    btn_bar.grid(row=7, column=0, columnspan=2, sticky="ew", pady=(px(12), 0))

    def set_all(val: bool) -> None:
        for v in vars_map.values():
            v.set(val)

    def confirm() -> None:
        chosen = [code for code, var in vars_map.items() if var.get()]
        result["value"] = format_languages(chosen)
        dlg.destroy()

    ttk.Button(btn_bar, text="Chọn tất cả", command=lambda: set_all(True)).pack(side="left")
    ttk.Button(btn_bar, text="Bỏ chọn", command=lambda: set_all(False)).pack(
        side="left", padx=(px(6), 0)
    )
    ttk.Button(btn_bar, text="Hủy", command=dlg.destroy).pack(side="right")
    ttk.Button(
        btn_bar, text="Xác nhận", style="Accent.TButton", command=confirm
    ).pack(side="right", padx=(0, px(6)))

    dlg.bind("<Escape>", lambda _e: dlg.destroy())
    dlg.bind("<Return>", lambda _e: confirm())

    dlg.update_idletasks()
    top = parent.winfo_toplevel()
    x = top.winfo_rootx() + max(0, (top.winfo_width() - dlg.winfo_width()) // 2)
    y = top.winfo_rooty() + max(0, (top.winfo_height() - dlg.winfo_height()) // 2)
    dlg.geometry(f"+{x}+{y}")
    dlg.grab_set()
    dlg.wait_window()
    return result["value"]


def show_report_dialog(
    parent,
    title: str,
    summary_text: str,
    detail_text: str,
    *,
    has_errors: bool = False,
    actions: list[tuple[str, str, bool]] | None = None,
) -> str:
    """Hộp thoại thông báo kết quả & danh sách lỗi chi tiết (có thể cuộn và copy).

    actions: danh sách (action_id, label, is_accent). Trả về action_id người dùng bấm (hoặc 'close').
    """
    dlg = tk.Toplevel(parent)
    dlg.title(title)
    dlg.transient(parent.winfo_toplevel())
    dlg.minsize(px(560), px(380))

    choice: dict[str, str] = {"id": "close"}

    frm = ttk.Frame(dlg, padding=px(12))
    frm.pack(fill="both", expand=True)
    frm.rowconfigure(1, weight=1)
    frm.columnconfigure(0, weight=1)

    header_fg = "#c62828" if has_errors else "#2e7d32"
    summary_lbl = ttk.Label(
        frm,
        text=summary_text,
        font=("Segoe UI", 10, "bold"),
        foreground=header_fg,
        justify="left",
        anchor="w",
    )
    summary_lbl.grid(row=0, column=0, sticky="ew", pady=(0, px(8)))
    summary_lbl.bind(
        "<Configure>",
        lambda e: summary_lbl.configure(wraplength=max(e.width - px(8), px(300))),
    )

    body = ttk.Frame(frm)
    body.grid(row=1, column=0, sticky="nsew", pady=(0, px(10)))
    body.rowconfigure(0, weight=1)
    body.columnconfigure(0, weight=1)

    txt = tk.Text(body, wrap="word", font=("Consolas", 9), width=78, height=18)
    vbar = ttk.Scrollbar(body, orient="vertical", command=txt.yview)
    txt.configure(yscrollcommand=vbar.set)
    txt.grid(row=0, column=0, sticky="nsew")
    vbar.grid(row=0, column=1, sticky="ns")

    txt.insert("1.0", detail_text)
    txt.configure(state="disabled")

    btn_bar = ttk.Frame(frm)
    btn_bar.grid(row=2, column=0, sticky="ew")

    status_var = tk.StringVar(value="")

    def copy_report() -> None:
        dlg.clipboard_clear()
        dlg.clipboard_append(detail_text)
        status_var.set("Đã copy báo cáo!")

    ttk.Button(btn_bar, text="Sao chép báo cáo", command=copy_report).pack(side="left")
    ttk.Label(btn_bar, textvariable=status_var, foreground="#2e7d32").pack(
        side="left", padx=(px(8), 0)
    )

    def pick(act_id: str) -> None:
        choice["id"] = act_id
        dlg.destroy()

    if actions:
        for act_id, label, is_accent in reversed(actions):
            style = "Accent.TButton" if is_accent else "TButton"
            ttk.Button(
                btn_bar, text=label, style=style, command=lambda aid=act_id: pick(aid)
            ).pack(side="right", padx=(px(6), 0))
    else:
        ttk.Button(
            btn_bar, text="Đóng", style="Accent.TButton", command=lambda: pick("close")
        ).pack(side="right")

    dlg.bind("<Escape>", lambda _e: pick("close"))
    dlg.protocol("WM_DELETE_WINDOW", lambda: pick("close"))

    dlg.update_idletasks()
    top = parent.winfo_toplevel()
    w = min(px(760), max(px(580), dlg.winfo_reqwidth()))
    h = min(px(560), max(px(400), dlg.winfo_reqheight()))
    x = top.winfo_rootx() + max(0, (top.winfo_width() - w) // 2)
    y = top.winfo_rooty() + max(0, (top.winfo_height() - h) // 2)
    dlg.geometry(f"{w}x{h}+{x}+{y}")
    dlg.grab_set()
    dlg.wait_window()
    return choice["id"]

