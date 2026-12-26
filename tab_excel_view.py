"""Tab Xem Excel (tối ưu hiệu năng):
  - Đọc nhanh bằng iter_rows(values_only=True), file mở trực tiếp dùng read_only=True nhẹ RAM
  - Phân trang (mặc định 100 dòng/trang) giúp cuộn dọc/ngang mượt kể cả file hàng nghìn dòng
  - Chỉ mục tìm kiếm dựng sẵn 1 lần (lọc tức thì < 5ms), cache theo revision không tải lại thừa
  - Hỗ trợ Shift + lăn chuột để cuộn ngang nhanh qua nhiều cột
"""

from __future__ import annotations

from dataclasses import dataclass
import math
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.utils import get_column_letter

from catalog import normalize_text, to_display
from excel_hoso import EXCEL_EXTS, EXCEL_TYPES, H_FILE_PDF, hyperlink_path
from ui_scale import px
from widgets_common import make_open_button, open_path

ALL_COLS_LABEL = "Tất cả cột"
PAGE_SIZE_CHOICES = ["100", "200", "500", "Tất cả"]
DEFAULT_PAGE_SIZE = "100"
MAX_CELL_PREVIEW_LEN = 110


@dataclass(slots=True)
class _RowRecord:
    excel_row: int
    raw_vals: list[str]
    display_vals: list[str]
    search_vals: list[str]
    search_all: str
    is_num_row: bool
    pdf_path: str | None


def _clip(text: str) -> str:
    if len(text) <= MAX_CELL_PREVIEW_LEN:
        return text
    return text[: MAX_CELL_PREVIEW_LEN - 1] + "…"


class ExcelViewTab(ttk.Frame):
    def __init__(
        self,
        master,
        get_autofill_session=None,
        get_reconcile_session=None,
        on_jump_to_reconcile_row=None,
    ) -> None:
        super().__init__(master, padding=px(8))
        self.get_autofill_session = get_autofill_session
        self.get_reconcile_session = get_reconcile_session
        self.on_jump_to_reconcile_row = on_jump_to_reconcile_row

        # 'standalone' | 'autofill' | 'reconcile' | None
        self.source_mode: str | None = None
        self._standalone_path: str | None = None
        self._active_wb = None
        self._active_path: str | None = None
        self._loaded_sig: tuple | None = None

        self._headers: list[tuple[int, str, str]] = []
        self._rows_cache: list[_RowRecord] = []
        self._rows_by_num: dict[int, _RowRecord] = {}
        self._filtered_rows: list[_RowRecord] = []
        self._current_page: int = 1
        self._total_pages: int = 1
        self._search_job = None

        self.path_var = tk.StringVar(value="(chưa chọn)")
        self.source_var = tk.StringVar(value="Nguồn: chưa nạp")
        self.sheet_var = tk.StringVar(value="")
        self.search_var = tk.StringVar(value="")
        self.filter_col_var = tk.StringVar(value=ALL_COLS_LABEL)
        self.only_blank_var = tk.BooleanVar(value=False)
        self.stats_var = tk.StringVar(value="Chưa có dữ liệu Excel.")
        self.page_size_var = tk.StringVar(value=DEFAULT_PAGE_SIZE)
        self.page_info_var = tk.StringVar(value="Trang 0 / 0")

        self._build_widgets()

    def _build_widgets(self) -> None:
        style = ttk.Style()
        style.configure("View.TButton", font=("Segoe UI", 9), padding=(px(10), px(4)))

        # Thanh công cụ 1: Nguồn dữ liệu
        top1 = ttk.Frame(self)
        top1.pack(fill="x", pady=(0, px(4)))

        ttk.Button(
            top1, text="Mở file Excel...", style="View.TButton", command=self.choose_file
        ).pack(side="left")
        make_open_button(top1, self.path_var, style="View.TButton").pack(
            side="left", padx=(px(4), 0)
        )
        ttk.Button(
            top1,
            text="Xem từ Auto fill",
            style="View.TButton",
            command=lambda: self.load_from_tab("autofill", notify_empty=True, force=True),
        ).pack(side="left", padx=(px(8), 0))
        ttk.Button(
            top1,
            text="Xem từ Đối soát",
            style="View.TButton",
            command=lambda: self.load_from_tab("reconcile", notify_empty=True, force=True),
        ).pack(side="left", padx=(px(4), 0))
        ttk.Button(
            top1, text="Làm mới", style="View.TButton", command=self.refresh_data
        ).pack(side="left", padx=(px(8), 0))

        ttk.Label(
            top1,
            textvariable=self.source_var,
            foreground="#005fb8",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="right", padx=(px(8), 0))

        # Thanh công cụ 2: Sheet + lọc cột + tìm kiếm
        top2 = ttk.Frame(self)
        top2.pack(fill="x", pady=(0, px(4)))

        ttk.Label(top2, text="Sheet:").pack(side="left")
        self.sheet_box = ttk.Combobox(
            top2, textvariable=self.sheet_var, state="disabled", width=15
        )
        self.sheet_box.pack(side="left", padx=(px(4), px(10)))
        self.sheet_box.bind("<<ComboboxSelected>>", lambda _e: self._on_sheet_selected())

        ttk.Label(top2, text="Cột lọc:").pack(side="left")
        self.filter_col_box = ttk.Combobox(
            top2, textvariable=self.filter_col_var, state="disabled", width=22
        )
        self.filter_col_box.pack(side="left", padx=(px(4), px(8)))
        self.filter_col_box.bind("<<ComboboxSelected>>", lambda _e: self._apply_filter())

        ttk.Checkbutton(
            top2,
            text="Chỉ dòng trống ở cột lọc",
            variable=self.only_blank_var,
            command=self._apply_filter,
        ).pack(side="left", padx=(0, px(10)))

        ttk.Label(top2, text="Tìm:").pack(side="left")
        search_ent = ttk.Entry(top2, textvariable=self.search_var, width=20)
        search_ent.pack(side="left", padx=(px(4), 0), fill="x", expand=True)
        search_ent.bind("<Escape>", lambda _e: self.search_var.set(""))
        ttk.Button(top2, text="✕", width=3, command=self._clear_filters).pack(
            side="left", padx=(px(2), 0)
        )
        self.search_var.trace_add("write", lambda *_a: self._schedule_filter())

        # Dòng thông tin đường dẫn & thống kê
        info_bar = ttk.Frame(self)
        info_bar.pack(fill="x", pady=(0, px(4)))
        ttk.Label(
            info_bar, textvariable=self.path_var, foreground="#444444", font=("Segoe UI", 9)
        ).pack(side="left")
        ttk.Label(
            info_bar, textvariable=self.stats_var, foreground="#2e7d32", font=("Segoe UI", 9)
        ).pack(side="right")

        # Bảng dữ liệu Excel (chỉ render tối đa 1 trang để cuộn siêu mượt)
        holder = ttk.Frame(self)
        holder.pack(fill="both", expand=True)
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(holder, show="headings", selectmode="browse")
        self.tree.tag_configure("odd", background="#f7f9fc")
        self.tree.tag_configure("header_num", background="#eef3f8", foreground="#555555")

        vbar = ttk.Scrollbar(holder, orient="vertical", command=self.tree.yview)
        hbar = ttk.Scrollbar(holder, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")

        # Cuộn ngang mượt bằng Shift + lăn chuột
        self.tree.bind("<Shift-MouseWheel>", self._on_shift_wheel)
        self.tree.bind("<Double-1>", lambda _e: self.show_selected_row_detail())
        self.tree.bind("<Control-c>", lambda _e: self.copy_selected_row())
        self.tree.bind("<Control-C>", lambda _e: self.copy_selected_row())
        self.tree.bind("<Button-3>", self._on_right_click)

        # Thanh phân trang phía dưới (giữ Treeview luôn nhẹ & mượt)
        pager = ttk.Frame(self)
        pager.pack(fill="x", pady=(px(6), 0))

        self.btn_first = ttk.Button(
            pager, text="⏮ Đầu", width=7, command=lambda: self._go_page(1)
        )
        self.btn_first.pack(side="left")
        self.btn_prev = ttk.Button(
            pager, text="◀ Trước", width=8, command=lambda: self._go_page(self._current_page - 1)
        )
        self.btn_prev.pack(side="left", padx=(px(4), 0))

        ttk.Label(
            pager, textvariable=self.page_info_var, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(px(10), px(10)))

        self.btn_next = ttk.Button(
            pager, text="Sau ▶", width=8, command=lambda: self._go_page(self._current_page + 1)
        )
        self.btn_next.pack(side="left")
        self.btn_last = ttk.Button(
            pager, text="Cuối ⏭", width=7, command=lambda: self._go_page(self._total_pages)
        )
        self.btn_last.pack(side="left", padx=(px(4), 0))

        ttk.Label(
            pager,
            text="Mẹo: Giữ Shift + lăn chuột để cuộn ngang · Nhấp đúp dòng để xem đủ nội dung.",
            foreground="gray",
        ).pack(side="left", padx=(px(14), 0))

        page_size_box = ttk.Combobox(
            pager,
            textvariable=self.page_size_var,
            values=PAGE_SIZE_CHOICES,
            state="readonly",
            width=8,
        )
        page_size_box.pack(side="right")
        page_size_box.bind("<<ComboboxSelected>>", lambda _e: self._on_page_size_changed())
        ttk.Label(pager, text="Dòng/trang:").pack(side="right", padx=(0, px(4)))

        self._update_pager_buttons()

        self.menu = tk.Menu(self.tree, tearoff=False)
        self.menu.add_command(
            label="Xem chi tiết dòng này", command=self.show_selected_row_detail
        )
        self.menu.add_command(
            label="Copy dòng đang chọn", accelerator="Ctrl+C", command=self.copy_selected_row
        )
        self.menu.add_command(
            label="Mở file PDF của dòng này", command=self.open_selected_pdf
        )
        self.menu.add_separator()
        self.menu.add_command(
            label="Nhảy tới dòng này ở tab Đối soát", command=self.jump_to_reconcile
        )

    def _on_shift_wheel(self, event):
        steps = -1 * int(event.delta / 120) * 4
        if steps == 0:
            steps = -4 if event.delta > 0 else 4
        self.tree.xview_scroll(steps, "units")
        return "break"

    def on_tab_activated(self, preferred_work: str | None = None) -> None:
        """Tự đồng bộ xem file đang làm việc từ Tab Auto fill / Đối soát (chỉ tải lại khi có thay đổi)."""
        if self.source_mode == "standalone" and self._standalone_path is not None:
            return
        order = (
            ["reconcile", "autofill"]
            if preferred_work == "reconcile"
            else ["autofill", "reconcile"]
        )
        for mode in order:
            if self.load_from_tab(mode, notify_empty=False, force=False):
                return

    def choose_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Chọn file Excel để xem", filetypes=EXCEL_TYPES
        )
        if path:
            self.load_file(path)

    def load_file(self, path: str) -> None:
        """Mở file Excel độc lập bằng chế độ read_only=True để tải cực nhanh và nhẹ RAM."""
        top = self.winfo_toplevel()
        top.config(cursor="watch")
        top.update()
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            sheets = list(wb.sheetnames)
            sheet_name = wb.active.title if wb.active.title in sheets else (sheets[0] if sheets else "")
            headers, rows = self._extract_sheet_readonly(wb[sheet_name]) if sheet_name else ([], [])
            wb.close()
        except Exception as exc:
            messagebox.showerror("Lỗi mở Excel", f"Không mở được file:\n{path}\n\n{exc}")
            return
        finally:
            top.config(cursor="")

        self._standalone_path = path
        self._active_wb = None
        self._active_path = path
        self.source_mode = "standalone"
        self._loaded_sig = ("standalone", path, sheet_name)

        self.path_var.set(path)
        self.source_var.set("Nguồn: File mở trực tiếp")
        self.sheet_box.configure(values=sheets, state="readonly" if sheets else "disabled")
        self.sheet_var.set(sheet_name)
        self._apply_extracted_data(headers, rows)

    def load_from_tab(
        self, mode: str, *, notify_empty: bool = False, force: bool = False
    ) -> bool:
        getter = self.get_autofill_session if mode == "autofill" else self.get_reconcile_session
        session = getter() if getter else None
        if not session or not session.workbook:
            if notify_empty:
                label = "Auto fill Hồ sơ" if mode == "autofill" else "Đối soát & Sửa"
                messagebox.showinfo(
                    "Chưa có file", f"Tab '{label}' hiện chưa mở file Excel nào."
                )
            return False

        wb = session.workbook
        sheets = list(wb.sheetnames)
        cur_sheet = self.sheet_var.get()
        if cur_sheet not in sheets or self.source_mode != mode:
            cur_sheet = wb.active.title if wb.active.title in sheets else (sheets[0] if sheets else "")

        sig = (mode, id(wb), cur_sheet, getattr(session, "revision", 0))
        if not force and sig == self._loaded_sig:
            return True

        self.source_mode = mode
        self._standalone_path = None
        self._active_wb = wb
        self._active_path = session.path or "(bộ nhớ)"
        self._loaded_sig = sig

        tag = "Auto fill Hồ sơ" if mode == "autofill" else "Đối soát & Sửa"
        dirty = " (chưa lưu)" if session.has_changes else ""
        self.path_var.set(self._active_path)
        self.source_var.set(f"Nguồn: Tab {tag}{dirty}")
        self.sheet_box.configure(values=sheets, state="readonly" if sheets else "disabled")
        self.sheet_var.set(cur_sheet)

        if cur_sheet:
            headers, rows = self._extract_sheet_inmemory(wb[cur_sheet], session.path)
            self._apply_extracted_data(headers, rows)
        return True

    def _on_sheet_selected(self) -> None:
        sheet_name = self.sheet_var.get()
        if not sheet_name:
            return
        if self.source_mode == "standalone" and self._standalone_path:
            top = self.winfo_toplevel()
            top.config(cursor="watch")
            top.update()
            try:
                wb = openpyxl.load_workbook(
                    self._standalone_path, read_only=True, data_only=True
                )
                headers, rows = self._extract_sheet_readonly(wb[sheet_name])
                wb.close()
            except Exception as exc:
                messagebox.showerror("Lỗi đọc sheet", str(exc))
                return
            finally:
                top.config(cursor="")
            self._loaded_sig = ("standalone", self._standalone_path, sheet_name)
            self._apply_extracted_data(headers, rows)
        elif self._active_wb is not None and sheet_name in self._active_wb.sheetnames:
            excel_path = self._active_path if self._active_path != "(bộ nhớ)" else None
            headers, rows = self._extract_sheet_inmemory(self._active_wb[sheet_name], excel_path)
            self._apply_extracted_data(headers, rows)

    def refresh_data(self) -> None:
        if self.source_mode == "standalone" and self._standalone_path:
            self.load_file(self._standalone_path)
        elif self.source_mode in ("autofill", "reconcile"):
            self.load_from_tab(self.source_mode, notify_empty=True, force=True)
        else:
            self.on_tab_activated()

    def on_drop(self, paths: list[str]) -> None:
        excels = [p for p in paths if os.path.isfile(p) and p.lower().endswith(EXCEL_EXTS)]
        if not excels:
            messagebox.showwarning("Không nhận được", "Hãy kéo thả file Excel (.xlsx/.xlsm).")
            return
        self.load_file(excels[0])

    @staticmethod
    def _build_headers_and_rows(
        all_rows_iter,
        pdf_links_by_row: dict[int, str] | None = None,
    ) -> tuple[list[tuple[int, str, str]], list[_RowRecord]]:
        first_row = next(all_rows_iter, None)
        if first_row is None:
            return [], []

        raw_headers = ["" if v is None else str(v).strip() for v in first_row]
        while raw_headers and raw_headers[-1] == "":
            raw_headers.pop()
        col_count = len(raw_headers)
        if col_count == 0:
            col_count = len(first_row)
            raw_headers = [""] * col_count

        headers = [(i + 1, get_column_letter(i + 1), raw_headers[i]) for i in range(col_count)]
        records: list[_RowRecord] = []
        links = pdf_links_by_row or {}

        for excel_row, tup in enumerate(all_rows_iter, start=2):
            raw_vals: list[str] = []
            display_vals: list[str] = []
            search_vals: list[str] = []
            non_empty = False
            tup_len = len(tup)
            for i in range(col_count):
                v = tup[i] if i < tup_len else None
                txt = to_display(v) if v is not None else ""
                if txt:
                    non_empty = True
                raw_vals.append(txt)
                display_vals.append(_clip(txt))
                search_vals.append(normalize_text(txt) if txt else "")

            if not non_empty:
                continue

            is_num_row = excel_row == 2 and all((v == "" or v.isdigit()) for v in raw_vals)
            records.append(
                _RowRecord(
                    excel_row=excel_row,
                    raw_vals=raw_vals,
                    display_vals=display_vals,
                    search_vals=search_vals,
                    search_all="\x1f".join(search_vals),
                    is_num_row=is_num_row,
                    pdf_path=links.get(excel_row),
                )
            )
        return headers, records

    def _extract_sheet_readonly(self, ws) -> tuple[list[tuple[int, str, str]], list[_RowRecord]]:
        return self._build_headers_and_rows(ws.iter_rows(values_only=True))

    def _extract_sheet_inmemory(
        self, ws, excel_path: str | None
    ) -> tuple[list[tuple[int, str, str]], list[_RowRecord]]:
        # Chỉ đọc hyperlink ở cột 'File PDF' (nếu có) thay vì kiểm tra từng ô của tất cả 19 cột
        pdf_col = None
        for c in range(1, (ws.max_column or 0) + 1):
            if normalize_text(ws.cell(row=1, column=c).value) == H_FILE_PDF:
                pdf_col = c
                break

        pdf_links: dict[int, str] = {}
        if pdf_col is not None:
            for r in range(2, (ws.max_row or 0) + 1):
                cell = ws.cell(row=r, column=pdf_col)
                if cell.hyperlink and cell.hyperlink.target:
                    lp = hyperlink_path(cell, excel_path)
                    if lp:
                        pdf_links[r] = lp

        return self._build_headers_and_rows(ws.iter_rows(values_only=True), pdf_links)

    def _apply_extracted_data(
        self,
        headers: list[tuple[int, str, str]],
        records: list[_RowRecord],
    ) -> None:
        self._headers = headers
        self._rows_cache = records
        self._rows_by_num = {rec.excel_row: rec for rec in records}

        col_ids = ["_row"] + [f"c{c}" for c, _l, _t in headers]
        self.tree.delete(*self.tree.get_children())
        self.tree.configure(columns=col_ids)

        self.tree.heading("_row", text="Dòng", anchor="center")
        self.tree.column("_row", width=px(52), minwidth=px(44), stretch=False, anchor="center")

        filter_choices = [ALL_COLS_LABEL]
        for c, letter, title in headers:
            cid = f"c{c}"
            label = f"{letter} - {title}" if title else letter
            filter_choices.append(label)
            self.tree.heading(cid, text=label, anchor="w")
            norm = normalize_text(title)
            if norm in ("tiêu đề hồ sơ", "ghi chú", "file pdf"):
                width = px(230)
            elif norm in ("mã hồ sơ", "mã lưu trữ của tài liệu", "mã định danh tài liệu"):
                width = px(175)
            else:
                width = px(max(92, min(165, len(label) * 7 + 18)))
            self.tree.column(cid, width=width, minwidth=px(56), stretch=False, anchor="w")

        self.filter_col_box.configure(
            values=filter_choices, state="readonly" if headers else "disabled"
        )
        if self.filter_col_var.get() not in filter_choices:
            self.filter_col_var.set(ALL_COLS_LABEL)

        self._apply_filter()

    def _clear_filters(self) -> None:
        self.search_var.set("")
        self.filter_col_var.set(ALL_COLS_LABEL)
        self.only_blank_var.set(False)
        self._apply_filter()

    def _schedule_filter(self) -> None:
        if self._search_job is not None:
            self.after_cancel(self._search_job)
        self._search_job = self.after(160, self._apply_filter)

    def _selected_filter_col_pos(self) -> int | None:
        sel = self.filter_col_var.get()
        if not sel or sel == ALL_COLS_LABEL:
            return None
        for idx, (_c, letter, title) in enumerate(self._headers):
            label = f"{letter} - {title}" if title else letter
            if label == sel:
                return idx
        return None

    def _page_size(self) -> int | None:
        val = self.page_size_var.get()
        return int(val) if val.isdigit() else None

    def _apply_filter(self) -> None:
        self._search_job = None
        if not self._headers:
            self._filtered_rows = []
            self.tree.delete(*self.tree.get_children())
            self.stats_var.set("Sheet trống.")
            self._current_page = 0
            self._total_pages = 0
            self._update_pager_buttons()
            return

        query = normalize_text(self.search_var.get())
        col_pos = self._selected_filter_col_pos()
        only_blank = self.only_blank_var.get()

        if not query and not only_blank:
            matched = list(self._rows_cache)
        else:
            matched = []
            for rec in self._rows_cache:
                if only_blank:
                    if rec.is_num_row:
                        continue
                    if col_pos is not None:
                        if rec.raw_vals[col_pos] != "":
                            continue
                    else:
                        if all(v != "" for v in rec.raw_vals):
                            continue
                if query:
                    if col_pos is not None:
                        if query not in rec.search_vals[col_pos]:
                            continue
                    else:
                        if query not in rec.search_all:
                            continue
                matched.append(rec)

        self._filtered_rows = matched
        self._current_page = 1
        self._render_current_page()

    def _on_page_size_changed(self) -> None:
        self._current_page = 1
        self._render_current_page()

    def _go_page(self, page: int) -> None:
        if self._total_pages <= 0:
            return
        target = max(1, min(self._total_pages, page))
        if target == self._current_page:
            return
        self._current_page = target
        self._render_current_page()

    def _render_current_page(self) -> None:
        self.tree.delete(*self.tree.get_children())
        total_matched = len(self._filtered_rows)
        psize = self._page_size()

        if total_matched == 0:
            self._current_page = 0
            self._total_pages = 0
            self.stats_var.set(f"0/{len(self._rows_cache)} dòng · {len(self._headers)} cột")
            self._update_pager_buttons()
            return

        if psize is None:
            self._total_pages = 1
            self._current_page = 1
            start, end = 0, total_matched
        else:
            self._total_pages = max(1, math.ceil(total_matched / psize))
            self._current_page = max(1, min(self._current_page, self._total_pages))
            start = (self._current_page - 1) * psize
            end = min(total_matched, start + psize)

        insert = self.tree.insert
        for idx, rec in enumerate(self._filtered_rows[start:end]):
            if rec.is_num_row:
                tags = ("header_num",)
            elif idx & 1:
                tags = ("odd",)
            else:
                tags = ()
            insert(
                "",
                "end",
                iid=str(rec.excel_row),
                values=[rec.excel_row] + rec.display_vals,
                tags=tags,
            )

        self.tree.yview_moveto(0)
        self.stats_var.set(
            f"Đang xem {start + 1}–{end} / {total_matched} dòng khớp "
            f"(tổng {len(self._rows_cache)} dòng · {len(self._headers)} cột)"
        )
        self._update_pager_buttons()

    def _update_pager_buttons(self) -> None:
        if self._total_pages <= 0:
            self.page_info_var.set("Trang 0 / 0")
            for b in (self.btn_first, self.btn_prev, self.btn_next, self.btn_last):
                b.configure(state="disabled")
            return
        self.page_info_var.set(f"Trang {self._current_page} / {self._total_pages}")
        has_prev = self._current_page > 1
        has_next = self._current_page < self._total_pages
        self.btn_first.configure(state="normal" if has_prev else "disabled")
        self.btn_prev.configure(state="normal" if has_prev else "disabled")
        self.btn_next.configure(state="normal" if has_next else "disabled")
        self.btn_last.configure(state="normal" if has_next else "disabled")

    def _get_selected_record(self) -> _RowRecord | None:
        sel = self.tree.selection()
        if not sel or not sel[0].isdigit():
            return None
        return self._rows_by_num.get(int(sel[0]))

    def _on_right_click(self, event) -> None:
        iid = self.tree.identify_row(event.y)
        if iid:
            self.tree.selection_set(iid)
            self.tree.focus(iid)
        rec = self._get_selected_record()
        has_row = rec is not None
        has_pdf = bool(rec and rec.pdf_path and os.path.isfile(rec.pdf_path))
        can_jump = bool(
            has_row
            and self.source_mode == "reconcile"
            and self.on_jump_to_reconcile_row
        )
        self.menu.entryconfigure(0, state="normal" if has_row else "disabled")
        self.menu.entryconfigure(1, state="normal" if has_row else "disabled")
        self.menu.entryconfigure(2, state="normal" if has_pdf else "disabled")
        self.menu.entryconfigure(4, state="normal" if can_jump else "disabled")
        self.menu.tk_popup(event.x_root, event.y_root)

    def copy_selected_row(self):
        rec = self._get_selected_record()
        if not rec:
            return "break"
        self.clipboard_clear()
        self.clipboard_append("\t".join(rec.raw_vals))
        return "break"

    def open_selected_pdf(self) -> None:
        rec = self._get_selected_record()
        if not rec or not rec.pdf_path:
            messagebox.showinfo("Không có PDF", "Dòng này chưa có hyperlink PDF.")
            return
        open_path(rec.pdf_path)

    def jump_to_reconcile(self) -> None:
        rec = self._get_selected_record()
        if rec and self.on_jump_to_reconcile_row:
            self.on_jump_to_reconcile_row(rec.excel_row)

    def show_selected_row_detail(self) -> None:
        rec = self._get_selected_record()
        if not rec:
            return

        dlg = tk.Toplevel(self)
        dlg.title(f"Chi tiết dòng {rec.excel_row}")
        dlg.transient(self.winfo_toplevel())
        dlg.minsize(px(520), px(380))

        frm = ttk.Frame(dlg, padding=px(12))
        frm.pack(fill="both", expand=True)
        frm.rowconfigure(0, weight=1)
        frm.columnconfigure(0, weight=1)

        txt = tk.Text(frm, wrap="word", font=("Consolas", 9), width=70, height=20)
        vbar = ttk.Scrollbar(frm, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vbar.set)
        txt.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")

        lines: list[str] = [f"=== DÒNG {rec.excel_row} ===", ""]
        for (_c, letter, title), val in zip(self._headers, rec.raw_vals):
            label = f"{letter} – {title}" if title else letter
            lines.append(f"{label}: {val if val else '(trống)'}")
        if rec.pdf_path:
            lines.append("")
            lines.append(f"Đường dẫn Hyperlink PDF: {rec.pdf_path}")

        content = "\n".join(lines)
        txt.insert("1.0", content)
        txt.configure(state="disabled")

        bar = ttk.Frame(frm)
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(px(10), 0))
        ttk.Button(
            bar,
            text="Sao chép",
            command=lambda: (dlg.clipboard_clear(), dlg.clipboard_append(content)),
        ).pack(side="left")
        if rec.pdf_path and os.path.isfile(rec.pdf_path):
            ttk.Button(
                bar, text="Mở file PDF", command=lambda: open_path(rec.pdf_path)
            ).pack(side="left", padx=(px(6), 0))
        ttk.Button(bar, text="Đóng", style="Accent.TButton", command=dlg.destroy).pack(
            side="right"
        )

        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        dlg.update_idletasks()
        top = self.winfo_toplevel()
        x = top.winfo_rootx() + max(0, (top.winfo_width() - dlg.winfo_reqwidth()) // 2)
        y = top.winfo_rooty() + max(0, (top.winfo_height() - dlg.winfo_reqheight()) // 2)
        dlg.geometry(f"+{x}+{y}")
        dlg.grab_set()
