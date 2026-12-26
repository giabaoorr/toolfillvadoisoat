"""Tab 2: Đối soát & Sửa hồ sơ — danh sách hồ sơ | xem trước PDF tổng | chỉnh sửa trực tiếp các trường."""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk

from catalog import (
    MULTI_LANGUAGE_HEADER,
    SINGLE_CATALOG_BY_HEADER,
    extract_option_code,
    format_option_label,
    is_blank,
    normalize_text,
    option_display_for_code,
    to_display,
)
from excel_hoso import (
    DossierColumns,
    EXCEL_EXTS,
    EXCEL_TYPES,
    ExcelSession,
    column_headers,
    find_dossier_columns,
    hyperlink_path,
    iter_dossier_rows,
)
from pdf_finder import build_pdf_index, filter_dossier_pdfs, make_key
from pdf_page_convert import PageCountInfo, count_pages_converted, format_pages
from pdf_preview import PdfPreview
from reconcile_hoso import (
    ReconcileResult,
    RowCheckResult,
    check_single_row,
    format_reconcile_report,
    run_reconcile,
)
from ui_scale import px
from widgets_common import WrapField, ask_languages_dialog, make_open_button, show_report_dialog

OK_COLOR = "#2e7d32"
BAD_COLOR = "#c62828"
ORPHAN_COLOR = "#ef6c00"

KIND_ALL = "Tất cả"
KIND_MISSING = "Thiếu trường thông tin"
KIND_PDF = "Lỗi PDF / Số trang"
KIND_CATALOG_DATE = "Lỗi danh mục / Ngày"


class ReconcileHosoTab(ttk.Frame):
    def __init__(self, master, get_check_letters, on_headers_loaded=None) -> None:
        super().__init__(master, padding=px(8))
        self.get_check_letters = get_check_letters
        self.on_headers_loaded = on_headers_loaded

        self.session = ExcelSession(save_as_suffix="_doi_soat_hoso")
        self.cols: DossierColumns | None = None
        self.headers: list[tuple[int, str, str]] = []
        self.header_names: dict[int, str] = {}
        self.header_norms: dict[int, str] = {}

        self.pdf_folder: str | None = None

        self.checked: bool = False
        self.settings_changed: bool = False
        self.check_cols: list[int] = []
        self.result: ReconcileResult | None = None
        self._dossier_pdfs: dict[str, str] | None = None
        self._duplicate_ma: dict[str, list[int]] = {}
        self._page_cache: dict[str, PageCountInfo | str] = {}

        self.current_row: int | None = None
        self._loading_form: bool = False
        self._preview_path: str | None = None
        self._search_job = None
        self._panes_placed: bool = False
        self._status_need: int = px(180)

        self.field_vars: dict[int, tk.StringVar] = {}
        self.field_labels: dict[int, ttk.Label] = {}
        self.field_widgets: dict[int, tk.Widget] = {}

        self.excel_var = tk.StringVar(value="(chưa chọn)")
        self.pdf_var = tk.StringVar(value="(chưa chọn)")
        self.summary_var = tk.StringVar(value="Chưa chọn file Excel hồ sơ.")
        self.only_bad_var = tk.BooleanVar(value=False)
        self.kind_var = tk.StringVar(value=KIND_ALL)
        self.search_var = tk.StringVar(value="")
        self.row_title_var = tk.StringVar(value="Chưa chọn hồ sơ")

        self._build_widgets()

    @property
    def has_changes(self) -> bool:
        return self.session.has_changes

    def _build_widgets(self) -> None:
        style = ttk.Style()
        style.configure("Mid.TButton", font=("Segoe UI", 9), padding=(px(10), px(4)))
        style.configure("Mid.Accent.TButton", font=("Segoe UI", 9, "bold"), padding=(px(12), px(4)))

        # Thanh công cụ 1: Excel hồ sơ + Save/Save As
        top1 = ttk.Frame(self)
        top1.pack(fill="x", pady=(0, px(4)))
        ttk.Button(
            top1, text="Chọn Excel hồ sơ", style="Mid.TButton", command=self.choose_excel
        ).pack(side="left")
        make_open_button(top1, self.excel_var, style="Mid.TButton").pack(
            side="left", padx=(px(4), 0)
        )
        ttk.Label(top1, textvariable=self.excel_var, font=("Segoe UI", 9)).pack(
            side="left", padx=(px(8), 0)
        )
        ttk.Button(top1, text="Save As", style="Mid.TButton", command=self.save_as).pack(
            side="right", padx=(px(4), 0)
        )
        ttk.Button(top1, text="Save", style="Mid.TButton", command=self.save).pack(side="right")

        # Thanh công cụ 2: Thư mục PDF + Đối soát
        top2 = ttk.Frame(self)
        top2.pack(fill="x", pady=(0, px(6)))
        ttk.Button(
            top2, text="Chọn thư mục PDF", style="Mid.TButton", command=self.choose_pdf_folder
        ).pack(side="left")
        make_open_button(top2, self.pdf_var, style="Mid.TButton").pack(
            side="left", padx=(px(4), 0)
        )
        ttk.Label(top2, textvariable=self.pdf_var, font=("Segoe UI", 9)).pack(
            side="left", padx=(px(8), 0)
        )

        ttk.Button(
            top2, text="Đối soát", style="Mid.Accent.TButton", command=self.run_check
        ).pack(side="right")
        self.report_btn = ttk.Button(
            top2,
            text="Báo cáo lỗi",
            style="Mid.TButton",
            command=self.show_error_report,
            state="disabled",
        )
        self.report_btn.pack(side="right", padx=(0, px(6)))

        # 3 khung chính
        bg = style.lookup("TFrame", "background") or "#fafafa"
        self.paned = tk.PanedWindow(
            self,
            orient="horizontal",
            opaqueresize=True,
            sashwidth=px(6),
            sashrelief="flat",
            bd=0,
            background=bg,
        )
        self.paned.pack(fill="both", expand=True)

        self.paned.add(self._build_list(self.paned), stretch="always", minsize=px(240))
        self.preview = PdfPreview(self.paned)
        self.paned.add(self.preview, stretch="always", minsize=px(260))
        self.paned.add(self._build_form(self.paned), stretch="always", minsize=px(240))

        self.paned.bind("<Configure>", self._place_sashes)

    def _place_sashes(self, event) -> None:
        if self._panes_placed or event.width < px(600):
            return
        self._panes_placed = True
        w = event.width
        self.after_idle(lambda: (self.paned.sash_place(0, int(w * 0.30), 0), self.paned.sash_place(1, int(w * 0.72), 0)))

    def _build_list(self, master) -> ttk.Frame:
        frame = ttk.Frame(master, padding=(0, 0, px(4), 0))
        summary = ttk.Label(
            frame, textvariable=self.summary_var, justify="left", anchor="w"
        )
        summary.pack(fill="x", pady=(0, px(4)))
        summary.bind(
            "<Configure>",
            lambda e: summary.configure(wraplength=max(e.width - px(8), px(120))),
        )

        bar = ttk.Frame(frame)
        bar.pack(fill="x", pady=(0, px(4)))
        bar.columnconfigure(2, weight=1)
        ttk.Checkbutton(
            bar, text="Chỉ lỗi", variable=self.only_bad_var, command=self.refresh_list
        ).grid(row=0, column=0, sticky="w")
        ttk.Label(bar, text="Tìm:").grid(row=0, column=1, sticky="e", padx=(px(8), px(4)))
        search_entry = ttk.Entry(bar, textvariable=self.search_var, width=14)
        search_entry.grid(row=0, column=2, sticky="ew")
        search_entry.bind("<Escape>", lambda _e: self.search_var.set(""))
        ttk.Button(
            bar, text="✕", width=3, command=lambda: self.search_var.set("")
        ).grid(row=0, column=3, padx=(px(2), 0))
        self.search_var.trace_add("write", lambda *_a: self._schedule_refresh())

        kind_bar = ttk.Frame(frame)
        kind_bar.pack(fill="x", pady=(0, px(4)))
        kind_bar.columnconfigure(1, weight=1)
        ttk.Label(kind_bar, text="Lọc lỗi:").grid(row=0, column=0, sticky="w", padx=(0, px(4)))
        self.kind_box = ttk.Combobox(
            kind_bar,
            textvariable=self.kind_var,
            state="disabled",
            values=[KIND_ALL, KIND_MISSING, KIND_PDF, KIND_CATALOG_DATE],
        )
        self.kind_box.grid(row=0, column=1, sticky="ew")
        self.kind_box.bind("<<ComboboxSelected>>", lambda _e: self.refresh_list())

        holder = ttk.Frame(frame)
        holder.pack(fill="both", expand=True)
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            holder,
            columns=("row", "status"),
            show="tree headings",
            selectmode="browse",
        )
        self.tree.heading("#0", text="Mã hồ sơ", anchor="center")
        self.tree.heading("row", text="Dòng", anchor="center")
        self.tree.heading("status", text="Tình trạng", anchor="center")
        self.tree.column("#0", width=px(185), stretch=False)
        self.tree.column("row", width=px(48), stretch=False, anchor="center")
        self.tree.column("status", width=px(200), stretch=False)

        self.tree.tag_configure("ok", foreground=OK_COLOR)
        self.tree.tag_configure("bad", foreground=BAD_COLOR)
        self.tree.tag_configure("orphan", foreground=ORPHAN_COLOR)

        vbar = ttk.Scrollbar(holder, orient="vertical", command=self.tree.yview)
        hbar = ttk.Scrollbar(holder, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Configure>", lambda _e: self._apply_status_width())
        return frame

    def _build_form(self, master) -> ttk.Frame:
        frame = ttk.Frame(master, padding=(px(6), 0, 0, 0))
        ttk.Label(
            frame,
            textvariable=self.row_title_var,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, px(4)))

        # Khung cảnh báo lỗi chi tiết cho hồ sơ đang chọn (chỉ hiện khi có lỗi)
        self.row_error_frame = tk.Frame(
            frame,
            background="#ffebee",
            highlightbackground="#ef9a9a",
            highlightthickness=1,
            padx=px(8),
            pady=px(6),
        )
        self.row_error_var = tk.StringVar(value="")
        self.row_error_label = tk.Label(
            self.row_error_frame,
            textvariable=self.row_error_var,
            background="#ffebee",
            foreground="#b71c1c",
            justify="left",
            anchor="w",
            font=("Segoe UI", 9),
        )
        self.row_error_label.pack(fill="x")
        self.row_error_frame.bind(
            "<Configure>",
            lambda e: self.row_error_label.configure(
                wraplength=max(e.width - px(20), px(140))
            ),
        )

        holder = ttk.Frame(frame)
        holder.pack(fill="both", expand=True)

        self.form_canvas = tk.Canvas(holder, highlightthickness=0)
        scroll = ttk.Scrollbar(holder, orient="vertical", command=self.form_canvas.yview)
        self.form_canvas.configure(yscrollcommand=scroll.set)
        self.form_canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.form = ttk.Frame(self.form_canvas, padding=(0, 0, px(6), 0))
        win = self.form_canvas.create_window((0, 0), window=self.form, anchor="nw")
        self.form.columnconfigure(0, weight=1)

        self.form.bind(
            "<Configure>",
            lambda _e: self.form_canvas.configure(scrollregion=self.form_canvas.bbox("all")),
        )
        self.form_canvas.bind(
            "<Configure>",
            lambda e: self.form_canvas.itemconfigure(win, width=e.width),
        )
        self.form_canvas.bind(
            "<Enter>",
            lambda _e: self.form_canvas.bind_all("<MouseWheel>", self._on_form_wheel),
        )
        self.form_canvas.bind(
            "<Leave>",
            lambda _e: self.form_canvas.unbind_all("<MouseWheel>"),
        )
        return frame

    def _on_form_wheel(self, event) -> None:
        self.form_canvas.yview_scroll(-1 * int(event.delta / 120) * 3, "units")

    def _build_fields(self) -> None:
        for child in self.form.winfo_children():
            child.destroy()
        self.field_vars.clear()
        self.field_labels.clear()
        self.field_widgets.clear()

        if not self.cols:
            return

        row_pos = 0
        for col_idx, letter, name in self.headers:
            norm = normalize_text(name)
            lbl = ttk.Label(self.form, text=f"{letter} – {name}")
            lbl.grid(row=row_pos, column=0, sticky="w", pady=(px(6), px(2)))
            self.field_labels[col_idx] = lbl
            row_pos += 1

            var = tk.StringVar()
            self.field_vars[col_idx] = var

            # Cột danh mục chọn đơn -> Combobox
            if norm in SINGLE_CATALOG_BY_HEADER:
                options = SINGLE_CATALOG_BY_HEADER[norm]
                vals = [""] + [format_option_label(c, t) for c, t in options]
                cb = ttk.Combobox(self.form, textvariable=var, values=vals, state="readonly")
                cb.grid(row=row_pos, column=0, sticky="ew")
                cb.bind(
                    "<<ComboboxSelected>>",
                    lambda _e, c=col_idx: self._on_field_changed(c),
                )
                self.field_widgets[col_idx] = cb
            # Cột Ngôn ngữ -> ô nhập + nút Chọn... (multi-select)
            elif norm == MULTI_LANGUAGE_HEADER:
                box = ttk.Frame(self.form)
                box.grid(row=row_pos, column=0, sticky="ew")
                box.columnconfigure(0, weight=1)
                ent = ttk.Entry(box, textvariable=var)
                ent.grid(row=0, column=0, sticky="ew")
                ttk.Button(
                    box,
                    text="Chọn...",
                    command=lambda c=col_idx: self._pick_field_languages(c),
                ).grid(row=0, column=1, padx=(px(4), 0))
                var.trace_add("write", lambda *_a, c=col_idx: self._on_field_changed(c))
                self.field_widgets[col_idx] = ent
            # Cột Số lượng trang -> ô nhập + nút Tính từ PDF
            elif col_idx == self.cols.page_col:
                box = ttk.Frame(self.form)
                box.grid(row=row_pos, column=0, sticky="ew")
                box.columnconfigure(0, weight=1)
                ent = ttk.Entry(box, textvariable=var)
                ent.grid(row=0, column=0, sticky="ew")
                ttk.Button(
                    box, text="Tính từ PDF", command=self._recalc_current_pages
                ).grid(row=0, column=1, padx=(px(4), 0))
                var.trace_add("write", lambda *_a, c=col_idx: self._on_field_changed(c))
                self.field_widgets[col_idx] = ent
            # Cột File PDF -> chỉ đọc
            elif col_idx == self.cols.pdf_col:
                wf = WrapField(self.form, var, readonly=True, max_lines=2)
                wf.grid(row=row_pos, column=0, sticky="ew")
                self.field_widgets[col_idx] = wf
            else:
                wf = WrapField(self.form, var, readonly=False, max_lines=5)
                wf.grid(row=row_pos, column=0, sticky="ew")
                var.trace_add("write", lambda *_a, c=col_idx: self._on_field_changed(c))
                self.field_widgets[col_idx] = wf

            row_pos += 1

        self._update_field_labels()

    def _pick_field_languages(self, col_idx: int) -> None:
        if self.current_row is None:
            return
        cur = self.field_vars[col_idx].get()
        chosen = ask_languages_dialog(self, cur)
        if chosen is not None:
            self.field_vars[col_idx].set(chosen)

    def _recalc_current_pages(self) -> None:
        if self.current_row is None or not self.cols or self.cols.page_col is None:
            return
        path = self._preview_path
        if not path or not os.path.isfile(path):
            messagebox.showwarning("Thiếu PDF", "Hồ sơ này chưa có file PDF tổng để tính trang.")
            return
        try:
            info = count_pages_converted(path)
        except Exception as exc:
            messagebox.showerror("Lỗi đọc PDF", str(exc))
            return
        self._page_cache[path] = info
        self.field_vars[self.cols.page_col].set(format_pages(info.a4_pages))
        self.preview.set_status(f"Đã cập nhật: {info.breakdown_text()}")

    def reset(self) -> None:
        self.session.reset()
        self.cols = None
        self.headers.clear()
        self.header_names.clear()
        self.header_norms.clear()
        self.pdf_folder = None
        self.checked = False
        self.settings_changed = False
        self.result = None
        self._dossier_pdfs = None
        self._duplicate_ma.clear()
        self._page_cache.clear()
        self.current_row = None
        self._preview_path = None

        self.excel_var.set("(chưa chọn)")
        self.pdf_var.set("(chưa chọn)")
        self.search_var.set("")
        self.kind_var.set(KIND_ALL)
        self.only_bad_var.set(False)
        self.row_title_var.set("Chưa chọn hồ sơ")
        self.report_btn.configure(state="disabled")
        self._update_row_error_banner(None)
        self.tree.delete(*self.tree.get_children())
        self._build_fields()
        self.preview.show_message("Chưa chọn file Excel hồ sơ.")
        self._update_summary()

    def choose_excel(self) -> None:
        if not self.session.confirm_discard():
            return
        path = filedialog.askopenfilename(
            title="Chọn file Excel mẫu cấp Hồ sơ để đối soát", filetypes=EXCEL_TYPES
        )
        if path:
            self.load_excel(path)

    def load_excel(self, path: str) -> None:
        top = self.winfo_toplevel()
        top.config(cursor="watch")
        top.update()
        try:
            self.session.load(path)
            ws = self.session.ws
            self.cols = find_dossier_columns(ws)
            self.headers = column_headers(ws, self.cols.header_row)
            self.header_names = {c: name or letter for c, letter, name in self.headers}
            self.header_norms = {c: normalize_text(name) for c, _l, name in self.headers}
        except Exception as exc:
            messagebox.showerror("Lỗi", f"Không mở được file Excel hồ sơ:\n{exc}")
            return
        finally:
            top.config(cursor="")

        self.excel_var.set(path)
        self.checked = False
        self.settings_changed = False
        self.result = None
        self.report_btn.configure(state="disabled")
        self._update_row_error_banner(None)
        if self.pdf_folder and self._dossier_pdfs is None:
            self._index_pdf_folder(self.pdf_folder)
        self._duplicate_ma.clear()
        self._page_cache.clear()
        self.current_row = None

        if self.on_headers_loaded:
            self.on_headers_loaded(self.headers)

        self._build_fields()
        self.refresh_list()
        self._update_summary()

        # Chọn dòng đầu tiên nếu có
        children = self.tree.get_children()
        if children:
            self.tree.selection_set(children[0])
            self.tree.focus(children[0])
            self._on_select()
        else:
            self.preview.show_message("File Excel không có dòng hồ sơ nào.")

    def choose_pdf_folder(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục chứa file PDF tổng")
        if folder:
            self.set_pdf_folder(folder)

    def _index_pdf_folder(self, folder: str) -> None:
        all_idx, _dups = build_pdf_index(folder)
        self._dossier_pdfs, _children = filter_dossier_pdfs(all_idx)

    def set_pdf_folder(self, folder: str) -> None:
        self.pdf_folder = folder
        self.pdf_var.set(folder)
        top = self.winfo_toplevel()
        top.config(cursor="watch")
        top.update()
        try:
            self._index_pdf_folder(folder)
            self._page_cache.clear()
        finally:
            top.config(cursor="")
        if self.current_row is not None:
            self._show_preview(self.current_row)

    def on_drop(self, paths: list[str]) -> None:
        excels = [p for p in paths if os.path.isfile(p) and p.lower().endswith(EXCEL_EXTS)]
        folders = [p for p in paths if os.path.isdir(p)]
        if not excels and not folders:
            messagebox.showwarning(
                "Không nhận được", "Hãy kéo thả file Excel (.xlsx/.xlsm) hoặc thư mục PDF."
            )
            return
        if excels and self.session.confirm_discard():
            self.load_excel(excels[0])
        if folders:
            self.set_pdf_folder(folders[0])

    def on_settings_changed(self) -> None:
        if self.checked:
            self.settings_changed = True
            self._update_summary()

    def _reload_if_changed(self) -> bool:
        if not self.session.changed_on_disk():
            return True
        if self.session.has_changes:
            ask = messagebox.askyesno(
                "File Excel đã thay đổi",
                f"File Excel đã bị sửa bên ngoài kể từ lúc mở:\n{self.session.path}\n\n"
                "Đọc lại file mới? (Các sửa chưa lưu trong tool sẽ bị bỏ.)\n"
                "Chọn No để giữ bản đang mở trong tool.",
            )
            if not ask:
                return True
        try:
            self.load_excel(self.session.path)
            return True
        except Exception as exc:
            messagebox.showerror("Lỗi đọc lại file", str(exc))
            return False

    def open_from_autofill(
        self, excel_path: str, pdf_folder: str | None = None, *, show_dialog: bool = True
    ) -> None:
        """Nạp trực tiếp file vừa fill xong từ Tab 1 sang Tab 2 và tự động chạy Đối soát."""
        self.load_excel(excel_path)
        if pdf_folder and os.path.isdir(pdf_folder):
            self.set_pdf_folder(pdf_folder)
        if self.session.workbook:
            self.run_check(show_dialog=show_dialog)

    def run_check(self, *, show_dialog: bool = True) -> None:
        if not self.session.workbook or not self.cols:
            messagebox.showwarning("Thiếu dữ liệu", "Hãy chọn file Excel hồ sơ trước.")
            return
        if not self._reload_if_changed():
            return

        letters = set(self.get_check_letters())
        self.check_cols = [c for c, letter, _name in self.headers if letter in letters]

        top = self.winfo_toplevel()
        top.config(cursor="watch")
        top.update()
        try:
            (
                self.result,
                self._dossier_pdfs,
                _meta_counts,
                self._duplicate_ma,
                self._page_cache,
            ) = run_reconcile(
                ws=self.session.ws,
                check_cols=self.check_cols,
                excel_path=self.session.path,
                pdf_folder=self.pdf_folder,
                meta_excel_path=None,
            )
        except Exception as exc:
            messagebox.showerror("Không đối soát được", str(exc))
            return
        finally:
            top.config(cursor="")

        if self.result.dates_fixed > 0 or self.result.relinked_count > 0:
            self.session.has_changes = True

        self.checked = True
        self.settings_changed = False
        self.report_btn.configure(state="normal")
        self.refresh_list()
        self._update_summary()
        if self.current_row is not None:
            self._show_row(self.current_row)

        if show_dialog:
            self.show_error_report()

    def show_error_report(self) -> None:
        if not self.checked or not self.result:
            messagebox.showinfo("Chưa đối soát", "Hãy bấm 'Đối soát' trước để xem báo cáo lỗi.")
            return
        res = self.result
        has_err = (
            res.bad_count > 0
            or bool(res.orphan_pdfs)
            or bool(res.duplicate_pdfs)
        )
        if has_err:
            parts = [f"Phát hiện {res.bad_count}/{len(res.rows)} hồ sơ có lỗi"]
            if res.orphan_pdfs:
                parts.append(f"{len(res.orphan_pdfs)} PDF tổng mồ côi")
            if res.duplicate_pdfs:
                parts.append(f"{len(res.duplicate_pdfs)} nhóm PDF trùng tên")
            summary = " · ".join(parts) + "."
            actions = [
                ("filter_bad", "Chỉ hiện mục lỗi", True),
                ("close", "Đóng", False),
            ]
        else:
            summary = f"Đối soát hoàn tất: tất cả {len(res.rows)} hồ sơ đều hợp lệ, không phát hiện lỗi!"
            actions = [("close", "Đóng", True)]

        detail = format_reconcile_report(
            res,
            self.header_names,
            excel_path=self.session.path,
            pdf_folder=self.pdf_folder,
        )
        act = show_report_dialog(
            self,
            title="Báo cáo kết quả đối soát",
            summary_text=summary,
            detail_text=detail,
            has_errors=has_err,
            actions=actions,
        )
        if act == "filter_bad":
            self.only_bad_var.set(True)
            self.refresh_list()

    def _schedule_refresh(self) -> None:
        if self._search_job is not None:
            self.after_cancel(self._search_job)
        self._search_job = self.after(180, self.refresh_list)

    def _row_matches_kind(self, row_res: RowCheckResult, kind: str) -> bool:
        if kind == KIND_ALL:
            return True
        if kind == KIND_MISSING:
            return bool(row_res.missing_cols)
        if kind == KIND_PDF:
            return any(
                e.startswith(("Thiếu file PDF", "Link PDF", "Lệch số trang", "Lỗi đọc PDF"))
                for e in row_res.errors
            )
        if kind == KIND_CATALOG_DATE:
            return any(
                not e.startswith(("Thiếu file PDF", "Link PDF", "Lệch số trang", "Lỗi đọc PDF"))
                for e in row_res.errors
            )
        return True

    def refresh_list(self) -> None:
        self._search_job = None
        selected = self.tree.selection()
        prev_iid = selected[0] if selected else None
        self.tree.delete(*self.tree.get_children())

        if not self.session.workbook or not self.cols:
            self.kind_box.configure(state="disabled")
            return

        self.kind_box.configure(state="readonly" if self.checked else "disabled")
        only_bad = self.only_bad_var.get()
        kind = self.kind_var.get()
        query = normalize_text(self.search_var.get())
        ws = self.session.ws

        if self.checked and self.result:
            for row_res in self.result.rows:
                if only_bad and row_res.ok:
                    continue
                if kind != KIND_ALL and not self._row_matches_kind(row_res, kind):
                    continue
                if query:
                    title_txt = to_display(ws.cell(row=row_res.row, column=2).value)
                    if query not in normalize_text(row_res.ma_ho_so) and query not in normalize_text(title_txt):
                        continue
                mark = "✔" if row_res.ok else "✖"
                tag = "ok" if row_res.ok else "bad"
                status = row_res.status_text(self.header_names)
                self.tree.insert(
                    "",
                    "end",
                    iid=str(row_res.row),
                    text=f"{mark} {row_res.ma_ho_so}",
                    values=(row_res.row, status),
                    tags=(tag,),
                )

            # File PDF tổng mồ côi
            if self.result.orphan_pdfs and kind in (KIND_ALL, KIND_PDF):
                filtered_orphans = [
                    p
                    for p in self.result.orphan_pdfs
                    if not query or query in normalize_text(os.path.basename(p))
                ]
                if filtered_orphans:
                    parent_iid = "orphans_root"
                    self.tree.insert(
                        "",
                        "end",
                        iid=parent_iid,
                        text=f"⚠ PDF tổng không có trong Excel ({len(filtered_orphans)})",
                        values=("", "Có trong thư mục, Excel không có Mã hồ sơ này"),
                        tags=("orphan",),
                        open=True,
                    )
                    for idx, p in enumerate(filtered_orphans):
                        self.tree.insert(
                            parent_iid,
                            "end",
                            iid=f"orphan_{idx}",
                            text=os.path.basename(p),
                            values=("", p),
                            tags=("orphan",),
                        )
        else:
            for r_idx, ma in iter_dossier_rows(ws, self.cols.header_row, self.cols.ma_col):
                if query:
                    title_txt = to_display(ws.cell(row=r_idx, column=2).value)
                    if query not in normalize_text(ma) and query not in normalize_text(title_txt):
                        continue
                self.tree.insert(
                    "",
                    "end",
                    iid=str(r_idx),
                    text=ma,
                    values=(r_idx, ""),
                )

        if prev_iid and self.tree.exists(prev_iid):
            self.tree.selection_set(prev_iid)
            self.tree.see(prev_iid)

        self._fit_status_column()

    def _fit_status_column(self) -> None:
        try:
            f = tkfont.nametofont("TkDefaultFont")
        except Exception:
            self._status_need = px(200)
            self._apply_status_width()
            return
        max_w = px(140)
        stack = list(self.tree.get_children())
        while stack:
            iid = stack.pop()
            vals = self.tree.item(iid, "values")
            if vals and len(vals) >= 2:
                w = f.measure(str(vals[1])) + px(24)
                if w > max_w:
                    max_w = w
            stack.extend(self.tree.get_children(iid))
        self._status_need = min(max_w, px(900))
        self._apply_status_width()

    def _apply_status_width(self) -> None:
        free = self.tree.winfo_width() - self.tree.column("#0", "width") - self.tree.column("row", "width") - px(4)
        self.tree.column("status", width=max(self._status_need, free, px(120)))

    def _update_summary(self) -> None:
        if not self.session.workbook or not self.cols:
            self.summary_var.set("Chưa chọn file Excel hồ sơ.")
            return
        ws = self.session.ws
        total = sum(1 for _ in iter_dossier_rows(ws, self.cols.header_row, self.cols.ma_col))
        if not self.checked or not self.result:
            txt = f"{total} hồ sơ. Bấm 'Đối soát' để kiểm tra."
            if self.session.added_pdf_col:
                txt += f"\nLưu ý: đã tự thêm cột File PDF vào cột {self.session.added_pdf_col} (chưa lưu)."
            self.summary_var.set(txt)
            return

        parts = [f"{len(self.result.rows)} hồ sơ: ✔ {self.result.ok_count} đủ, ✖ {self.result.bad_count} lỗi"]
        if self.result.orphan_pdfs:
            parts.append(f"⚠ {len(self.result.orphan_pdfs)} PDF mồ côi")
        if self.result.relinked_count:
            parts.append(f"Đã sửa {self.result.relinked_count} link PDF")
        if self.result.dates_fixed:
            parts.append(f"Đã sửa {self.result.dates_fixed} ô ngày")

        notes: list[str] = []
        if not self.pdf_folder:
            notes.append("chưa chọn thư mục PDF")
        if self.settings_changed:
            notes.append("cấu hình đã đổi, bấm Đối soát lại")

        text = "  ·  ".join(parts)
        if notes:
            text += "\nLưu ý: " + "; ".join(notes)
        self.summary_var.set(text)

    def _on_select(self, _event=None) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]
        if iid.isdigit():
            self._show_row(int(iid))
        elif iid.startswith("orphan_"):
            vals = self.tree.item(iid, "values")
            path = vals[1] if vals and len(vals) >= 2 else ""
            self.current_row = None
            self.row_title_var.set(f"PDF mồ côi: {os.path.basename(path)}")
            self._clear_form_values()
            self._update_row_error_banner(None)
            if path and os.path.isfile(path):
                self._preview_path = path
                self.preview.open(path)
            else:
                self.preview.show_message("Không tìm thấy file PDF.")
        else:
            self.current_row = None
            self.row_title_var.set("Chọn một hồ sơ để xem và sửa")
            self._clear_form_values()
            self._update_row_error_banner(None)

    def _clear_form_values(self) -> None:
        self._loading_form = True
        try:
            for var in self.field_vars.values():
                var.set("")
        finally:
            self._loading_form = False
        self._update_field_labels()

    def _show_row(self, row_idx: int) -> None:
        if not self.session.workbook or not self.cols:
            return
        self.current_row = row_idx
        ws = self.session.ws
        ma = to_display(ws.cell(row=row_idx, column=self.cols.ma_col).value)
        self.row_title_var.set(f"Dòng {row_idx} – {ma}")

        self._loading_form = True
        try:
            for col_idx, _letter, _name in self.headers:
                val = ws.cell(row=row_idx, column=col_idx).value
                norm = self.header_norms.get(col_idx, "")
                if norm in SINGLE_CATALOG_BY_HEADER:
                    disp = option_display_for_code(SINGLE_CATALOG_BY_HEADER[norm], to_display(val))
                    self.field_vars[col_idx].set(disp)
                else:
                    self.field_vars[col_idx].set(to_display(val))
        finally:
            self._loading_form = False

        self._update_field_labels()
        self._update_row_error_banner(row_idx)
        self._show_preview(row_idx)

    def _update_row_error_banner(self, row_idx: int | None) -> None:
        if (
            row_idx is None
            or not self.checked
            or not self.result
            or row_idx not in self.result.by_row
        ):
            self.row_error_var.set("")
            if self.row_error_frame.winfo_ismapped():
                self.row_error_frame.pack_forget()
            return

        r_res = self.result.by_row[row_idx]
        if r_res.ok:
            self.row_error_var.set("")
            if self.row_error_frame.winfo_ismapped():
                self.row_error_frame.pack_forget()
            return

        lines: list[str] = [f"Lỗi của hồ sơ {r_res.ma_ho_so} (Dòng {row_idx}):"]
        if r_res.pdf_path:
            lines.append(f"File: {os.path.basename(r_res.pdf_path)}")
        if r_res.missing_cols:
            names = [self.header_names.get(c, str(c)) for c in r_res.missing_cols]
            lines.append("• Thiếu cột: " + ", ".join(names))
        for err in r_res.errors:
            lines.append(f"• {err}")

        self.row_error_var.set("\n".join(lines))
        if not self.row_error_frame.winfo_ismapped():
            self.row_error_frame.pack(
                fill="x",
                pady=(0, px(6)),
                before=self.form_canvas.master,
            )

    def _show_preview(self, row_idx: int) -> None:
        if not self.session.workbook or not self.cols:
            return
        ws = self.session.ws
        path = None
        page_info = None
        if self.checked and self.result and row_idx in self.result.by_row:
            r_res = self.result.by_row[row_idx]
            if r_res.pdf_path and os.path.isfile(r_res.pdf_path):
                path = r_res.pdf_path
                page_info = r_res.page_info

        # Ưu tiên tìm theo thư mục PDF đang chọn (quét cả thư mục con) nếu link cũ trống hoặc bị đổi ổ đĩa
        link_path = hyperlink_path(ws.cell(row=row_idx, column=self.cols.pdf_col), self.session.path)
        if not path and link_path and os.path.isfile(link_path):
            path = link_path

        if not path and self.pdf_folder:
            if self._dossier_pdfs is None:
                self._index_pdf_folder(self.pdf_folder)
            ma = to_display(ws.cell(row=row_idx, column=self.cols.ma_col).value)
            folder_pdf = (self._dossier_pdfs or {}).get(make_key(ma))
            if folder_pdf and os.path.isfile(folder_pdf):
                path = folder_pdf

        self._preview_path = path
        if not path:
            if link_path:
                self.preview.show_message(
                    f"Không tìm thấy file PDF tổng theo link cũ:\n{link_path}\n\n"
                    "Hãy chọn đúng 'Thư mục PDF' chứa các file tổng rồi bấm 'Đối soát' để tự cập nhật link."
                )
            else:
                self.preview.show_message(
                    "Hồ sơ này chưa có file PDF tổng (cột File PDF chưa có link).\n"
                    "Dùng tab 'Auto fill Hồ sơ' hoặc chọn thư mục PDF rồi bấm 'Đối soát'."
                )
            return
        self.preview.open(path, page_info=page_info)

    def _on_field_changed(self, col_idx: int) -> None:
        if self._loading_form or self.current_row is None or not self.session.workbook or not self.cols:
            return
        row_idx = self.current_row
        ws = self.session.ws
        norm = self.header_norms.get(col_idx, "")
        raw_text = self.field_vars[col_idx].get()

        cell = ws.cell(row=row_idx, column=col_idx)
        if norm in SINGLE_CATALOG_BY_HEADER:
            code = extract_option_code(raw_text)
            cell.value = code if code else None
            if code:
                cell.number_format = "@"
        elif col_idx == self.cols.total_doc_col:
            stripped = raw_text.strip()
            if stripped == "":
                cell.value = None
            elif stripped.isdigit():
                cell.value = int(stripped)
            else:
                cell.value = stripped
        elif col_idx == self.cols.page_col:
            stripped = raw_text.strip()
            if stripped == "":
                cell.value = None
            else:
                cell.value = stripped
                cell.number_format = "@"
        else:
            stripped = raw_text.strip()
            cell.value = stripped if stripped != "" else None
            if stripped and (norm in ("mã hồ sơ", "ngôn ngữ", "thời gian bắt đầu", "thời gian kết thúc")):
                cell.number_format = "@"

        self.session.has_changes = True
        self._recheck_current_row()
        self._update_field_labels()

    def _recheck_current_row(self) -> None:
        if not self.checked or not self.result or self.current_row is None or not self.cols:
            return
        row_idx = self.current_row
        ws = self.session.ws
        ma = to_display(ws.cell(row=row_idx, column=self.cols.ma_col).value)
        new_res = check_single_row(
            ws=ws,
            cols=self.cols,
            row_idx=row_idx,
            ma_ho_so=ma,
            check_cols=self.check_cols,
            excel_path=self.session.path,
            dossier_pdfs=self._dossier_pdfs,
            meta_counts=None,
            duplicate_ma_rows=self._duplicate_ma,
            page_cache=self._page_cache,
        )
        self.result.by_row[row_idx] = new_res
        for i, item in enumerate(self.result.rows):
            if item.row == row_idx:
                self.result.rows[i] = new_res
                break

        iid = str(row_idx)
        if self.tree.exists(iid):
            mark = "✔" if new_res.ok else "✖"
            tag = "ok" if new_res.ok else "bad"
            self.tree.item(
                iid,
                text=f"{mark} {ma}",
                values=(row_idx, new_res.status_text(self.header_names)),
                tags=(tag,),
            )
        self._update_row_error_banner(row_idx)
        self._update_summary()

    def _update_field_labels(self) -> None:
        if not self.cols:
            return
        check_set = set(self.check_cols) if self.checked else set()
        rr_val = (
            extract_option_code(self.field_vars[self.cols.risk_recovery_col].get())
            if self.cols.risk_recovery_col in self.field_vars
            else ""
        )
        for col_idx, letter, name in self.headers:
            lbl = self.field_labels.get(col_idx)
            if not lbl:
                continue
            val = self.field_vars[col_idx].get().strip() if col_idx in self.field_vars else ""
            base = f"{letter} – {name}"
            fg = ""
            if col_idx == self.cols.pdf_col:
                base += " (gán ở tab Auto fill / Đối soát)"
            elif col_idx == self.cols.risk_status_col and rr_val == "1" and not val:
                base += " * (bắt buộc khi Chế độ dự phòng = 1)"
                fg = BAD_COLOR
            elif col_idx in check_set and not val and self.current_row is not None:
                base += " * (trống)"
                fg = BAD_COLOR
            lbl.configure(text=base, foreground=fg)

    def save(self) -> None:
        self.session.ask_save()

    def save_as(self) -> None:
        self.session.ask_save_as()

    def save_now(self) -> bool:
        return self.session.save_now()
