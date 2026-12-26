"""Tab 1: Auto fill Hồ sơ — gán PDF tổng, quy đổi trang A3/A4/A5, đếm tài liệu từ meta chi tiết và fill danh mục."""

from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from autofill_hoso import BatchDefaults, auto_fill_hoso
from catalog import (
    CONFIDENCE_LEVEL_OPTIONS,
    MAINTENANCE_OPTIONS,
    MODE_OPTIONS,
    PHYSICAL_FORMAT_OPTIONS,
    RISK_RECOVERY_OPTIONS,
    RISK_RECOVERY_STATUS_OPTIONS,
    extract_option_code,
    format_option_label,
    parse_languages,
)
from excel_hoso import EXCEL_EXTS, EXCEL_TYPES, ExcelSession
from ui_scale import px
from widgets_common import ask_languages_dialog, make_open_button, show_report_dialog

NO_FILL = "— Không điền —"


def _combo_values(options: list[tuple[str, str]]) -> list[str]:
    return [NO_FILL] + [format_option_label(c, lbl) for c, lbl in options]


class AutoFillHosoTab(ttk.Frame):
    def __init__(self, master, on_open_reconcile=None) -> None:
        super().__init__(master, padding=px(12))
        self.on_open_reconcile = on_open_reconcile
        self.session = ExcelSession(save_as_suffix="_da_fill_hoso")
        self.pdf_folder: str | None = None
        self.meta_excel_path: str | None = None

        self.excel_var = tk.StringVar(value="(chưa chọn)")
        self.pdf_var = tk.StringVar(value="(chưa chọn)")
        self.meta_var = tk.StringVar(value="(tùy chọn — dùng để đếm cột I)")

        self.maint_var = tk.StringVar(value=NO_FILL)
        self.mode_var = tk.StringVar(value=NO_FILL)
        self.lang_var = tk.StringVar(value="")
        self.phys_var = tk.StringVar(value=NO_FILL)
        self.conf_var = tk.StringVar(value=NO_FILL)
        self.rr_var = tk.StringVar(value=NO_FILL)
        self.rs_var = tk.StringVar(value=NO_FILL)
        self.overwrite_var = tk.BooleanVar(value=False)

        self._build_widgets()

    @property
    def has_changes(self) -> bool:
        return self.session.has_changes

    @property
    def excel_path(self) -> str | None:
        return self.session.path

    def _build_widgets(self) -> None:
        self.columnconfigure(1, weight=1)
        style = ttk.Style()
        style.configure("Big.TButton", font=("Segoe UI", 10), padding=(px(12), px(6)))
        style.configure("Big.Accent.TButton", font=("Segoe UI", 10, "bold"), padding=(px(14), px(6)))

        # Hàng 0: File Excel mẫu hồ sơ
        ttk.Button(
            self, text="Chọn Excel hồ sơ", style="Big.TButton", command=self.choose_excel
        ).grid(row=0, column=0, sticky="ew", pady=(0, px(6)))
        r0 = ttk.Frame(self)
        r0.grid(row=0, column=1, sticky="ew", padx=(px(8), 0), pady=(0, px(6)))
        make_open_button(r0, self.excel_var).pack(side="left")
        ttk.Label(r0, textvariable=self.excel_var, font=("Segoe UI", 10)).pack(
            side="left", padx=(px(8), 0)
        )

        # Hàng 1: Thư mục PDF tổng
        ttk.Button(
            self, text="Chọn thư mục PDF", style="Big.TButton", command=self.choose_pdf_folder
        ).grid(row=1, column=0, sticky="ew", pady=(0, px(6)))
        r1 = ttk.Frame(self)
        r1.grid(row=1, column=1, sticky="ew", padx=(px(8), 0), pady=(0, px(6)))
        make_open_button(r1, self.pdf_var).pack(side="left")
        ttk.Label(r1, textvariable=self.pdf_var, font=("Segoe UI", 10)).pack(
            side="left", padx=(px(8), 0)
        )

        # Hàng 2: File Excel meta chi tiết (tùy chọn)
        ttk.Button(
            self,
            text="Chọn Excel meta chi tiết",
            style="Big.TButton",
            command=self.choose_meta_excel,
        ).grid(row=2, column=0, sticky="ew", pady=(0, px(8)))
        r2 = ttk.Frame(self)
        r2.grid(row=2, column=1, sticky="ew", padx=(px(8), 0), pady=(0, px(8)))
        make_open_button(r2, self.meta_var).pack(side="left")
        ttk.Button(r2, text="✕", width=3, command=self.clear_meta_excel).pack(
            side="left", padx=(px(4), 0)
        )
        ttk.Label(r2, textvariable=self.meta_var, font=("Segoe UI", 10)).pack(
            side="left", padx=(px(8), 0)
        )

        # Hàng 3: Khung giá trị danh mục mặc định điền hàng loạt
        defaults_box = ttk.LabelFrame(
            self,
            text="Giá trị mặc định điền hàng loạt (chọn nếu muốn tự điền cho các dòng hồ sơ)",
            padding=px(10),
        )
        defaults_box.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(0, px(10)))
        defaults_box.columnconfigure(1, weight=1)
        defaults_box.columnconfigure(3, weight=1)

        # Cột trái
        ttk.Label(defaults_box, text="Thời hạn lưu trữ (C):").grid(
            row=0, column=0, sticky="w", pady=px(3), padx=(0, px(6))
        )
        ttk.Combobox(
            defaults_box,
            textvariable=self.maint_var,
            values=_combo_values(MAINTENANCE_OPTIONS),
            state="readonly",
            width=26,
        ).grid(row=0, column=1, sticky="ew", pady=px(3), padx=(0, px(16)))

        ttk.Label(defaults_box, text="Chế độ sử dụng (D):").grid(
            row=1, column=0, sticky="w", pady=px(3), padx=(0, px(6))
        )
        ttk.Combobox(
            defaults_box,
            textvariable=self.mode_var,
            values=_combo_values(MODE_OPTIONS),
            state="readonly",
            width=26,
        ).grid(row=1, column=1, sticky="ew", pady=px(3), padx=(0, px(16)))

        ttk.Label(defaults_box, text="Ngôn ngữ (E) [chọn nhiều]:").grid(
            row=2, column=0, sticky="w", pady=px(3), padx=(0, px(6))
        )
        lang_row = ttk.Frame(defaults_box)
        lang_row.grid(row=2, column=1, sticky="ew", pady=px(3), padx=(0, px(16)))
        lang_row.columnconfigure(0, weight=1)
        ttk.Entry(lang_row, textvariable=self.lang_var, state="readonly").grid(
            row=0, column=0, sticky="ew"
        )
        ttk.Button(lang_row, text="Chọn...", command=self._pick_languages).grid(
            row=0, column=1, padx=(px(4), 0)
        )
        ttk.Button(lang_row, text="✕", width=3, command=lambda: self.lang_var.set("")).grid(
            row=0, column=2, padx=(px(2), 0)
        )

        ttk.Label(defaults_box, text="Tình trạng vật lý (L):").grid(
            row=3, column=0, sticky="w", pady=px(3), padx=(0, px(6))
        )
        ttk.Combobox(
            defaults_box,
            textvariable=self.phys_var,
            values=_combo_values(PHYSICAL_FORMAT_OPTIONS),
            state="readonly",
            width=26,
        ).grid(row=3, column=1, sticky="ew", pady=px(3), padx=(0, px(16)))

        # Cột phải
        ttk.Label(defaults_box, text="Mức độ tin cậy (N):").grid(
            row=0, column=2, sticky="w", pady=px(3), padx=(0, px(6))
        )
        ttk.Combobox(
            defaults_box,
            textvariable=self.conf_var,
            values=_combo_values(CONFIDENCE_LEVEL_OPTIONS),
            state="readonly",
            width=28,
        ).grid(row=0, column=3, sticky="ew", pady=px(3))

        ttk.Label(defaults_box, text="Chế độ dự phòng (P):").grid(
            row=1, column=2, sticky="w", pady=px(3), padx=(0, px(6))
        )
        self.rr_combo = ttk.Combobox(
            defaults_box,
            textvariable=self.rr_var,
            values=_combo_values(RISK_RECOVERY_OPTIONS),
            state="readonly",
            width=28,
        )
        self.rr_combo.grid(row=1, column=3, sticky="ew", pady=px(3))
        self.rr_combo.bind("<<ComboboxSelected>>", self._sync_risk_status)

        self.rs_label = ttk.Label(defaults_box, text="Tình trạng dự phòng (Q):")
        self.rs_label.grid(row=2, column=2, sticky="w", pady=px(3), padx=(0, px(6)))
        self.rs_combo = ttk.Combobox(
            defaults_box,
            textvariable=self.rs_var,
            values=_combo_values(RISK_RECOVERY_STATUS_OPTIONS),
            state="readonly",
            width=28,
        )
        self.rs_combo.grid(row=2, column=3, sticky="ew", pady=px(3))

        ttk.Checkbutton(
            defaults_box,
            text="Ghi đè ô đã có dữ liệu (mặc định chỉ điền vào ô trống)",
            variable=self.overwrite_var,
        ).grid(row=3, column=2, columnspan=2, sticky="w", pady=(px(4), 0))

        # Hàng 4: Thanh nút hành động
        actions = ttk.Frame(self)
        actions.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(0, px(8)))
        ttk.Button(
            actions,
            text="Tự động fill hồ sơ",
            style="Big.Accent.TButton",
            command=self.run_auto_fill,
        ).pack(side="left")
        ttk.Button(actions, text="Save", style="Big.TButton", command=self.save).pack(
            side="left", padx=(px(10), 0)
        )
        ttk.Button(actions, text="Save As", style="Big.TButton", command=self.save_as).pack(
            side="left", padx=(px(6), 0)
        )

        # Hàng 5: Log kết quả
        log_frame = ttk.Frame(self)
        log_frame.grid(row=5, column=0, columnspan=2, sticky="nsew")
        self.rowconfigure(5, weight=1)

        self.log_text = tk.Text(
            log_frame, wrap="word", state="disabled", font=("Consolas", 9)
        )
        self.log_text.tag_configure("err", foreground="#c62828")
        self.log_text.tag_configure("warn", foreground="#ef6c00")
        self.log_text.tag_configure("ok", foreground="#2e7d32")
        scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.hint_label = ttk.Label(
            self,
            text="Quy đổi trang PDF tổng tự động: 1 A3 = 2 A4, 2 A5 = 1 A4 (làm tròn lên khi lẻ 1 trang A5).",
            foreground="gray",
        )
        self.hint_label.grid(row=6, column=0, columnspan=2, sticky="w", pady=(px(6), 0))

    def set_hint(self, text: str) -> None:
        self.hint_label.configure(text=text)

    def _pick_languages(self) -> None:
        res = ask_languages_dialog(self, self.lang_var.get())
        if res is not None:
            self.lang_var.set(res)

    def _sync_risk_status(self, _event=None) -> None:
        rr_code = extract_option_code(self.rr_var.get())
        if rr_code == "0":
            self.rs_var.set(NO_FILL)
            self.rs_combo.configure(state="disabled")
            self.rs_label.configure(foreground="gray")
        elif rr_code == "1":
            self.rs_combo.configure(state="readonly")
            self.rs_label.configure(foreground="#c62828")
        else:
            self.rs_combo.configure(state="readonly")
            self.rs_label.configure(foreground="")

    def log(self, message: str, tag: str | None = None) -> None:
        self.log_text.configure(state="normal")
        if tag:
            self.log_text.insert("end", message + "\n", tag)
        else:
            self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def reset(self) -> None:
        self.session.reset()
        self.pdf_folder = None
        self.meta_excel_path = None
        self.excel_var.set("(chưa chọn)")
        self.pdf_var.set("(chưa chọn)")
        self.meta_var.set("(tùy chọn — dùng để đếm cột I)")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def save_now(self) -> bool:
        return self.session.save_now()

    def choose_excel(self) -> None:
        if not self.session.confirm_discard():
            return
        path = filedialog.askopenfilename(
            title="Chọn file Excel mẫu cấp Hồ sơ", filetypes=EXCEL_TYPES
        )
        if path:
            self.load_excel(path)

    def load_excel(self, path: str) -> None:
        top = self.winfo_toplevel()
        top.config(cursor="watch")
        top.update()
        try:
            self.session.load(path)
        except Exception as exc:
            messagebox.showerror("Lỗi", f"Không mở được file Excel hồ sơ:\n{exc}")
            return
        finally:
            top.config(cursor="")

        self.excel_var.set(path)
        self.log(f"Đã mở Excel hồ sơ: {path}")
        if self.session.added_pdf_col:
            self.log(
                f"  -> File chưa có cột 'File PDF', đã tự thêm vào cột {self.session.added_pdf_col} (chưa lưu)."
            )

    def choose_pdf_folder(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục chứa file PDF tổng")
        if folder:
            self.set_pdf_folder(folder)

    def set_pdf_folder(self, folder: str) -> None:
        self.pdf_folder = folder
        self.pdf_var.set(folder)
        self.log(f"Đã chọn thư mục PDF: {folder}")

    def choose_meta_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Chọn file Excel metadata chi tiết (cấp tài liệu)", filetypes=EXCEL_TYPES
        )
        if path:
            self.meta_excel_path = path
            self.meta_var.set(path)
            self.log(f"Đã chọn Excel meta chi tiết: {path}")

    def clear_meta_excel(self) -> None:
        self.meta_excel_path = None
        self.meta_var.set("(tùy chọn — dùng để đếm cột I)")

    def on_drop(self, paths: list[str]) -> None:
        excels = [p for p in paths if os.path.isfile(p) and p.lower().endswith(EXCEL_EXTS)]
        folders = [p for p in paths if os.path.isdir(p)]
        if not excels and not folders:
            messagebox.showwarning(
                "Không nhận được", "Hãy kéo thả file Excel (.xlsx/.xlsm) hoặc thư mục PDF."
            )
            return
        if excels:
            if self.session.confirm_discard():
                self.load_excel(excels[0])
        if folders:
            self.set_pdf_folder(folders[0])

    def _collect_defaults(self) -> BatchDefaults:
        return BatchDefaults(
            maintenance=extract_option_code(self.maint_var.get()),
            mode=extract_option_code(self.mode_var.get()),
            languages=parse_languages(self.lang_var.get()),
            physical_format=extract_option_code(self.phys_var.get()),
            confidence_level=extract_option_code(self.conf_var.get()),
            risk_recovery=extract_option_code(self.rr_var.get()),
            risk_recovery_status=extract_option_code(self.rs_var.get()),
            overwrite_existing=self.overwrite_var.get(),
        )

    def run_auto_fill(self, *, show_dialog: bool = True) -> None:
        if not self.session.workbook:
            messagebox.showwarning("Thiếu dữ liệu", "Hãy chọn file Excel mẫu hồ sơ trước.")
            return

        defaults = self._collect_defaults()
        has_any_default = any([
            defaults.maintenance,
            defaults.mode,
            defaults.languages,
            defaults.physical_format,
            defaults.confidence_level,
            defaults.risk_recovery,
            defaults.risk_recovery_status,
        ])
        if not self.pdf_folder and not self.meta_excel_path and not has_any_default:
            messagebox.showwarning(
                "Chưa có nguồn dữ liệu",
                "Hãy chọn thư mục PDF, file Excel meta chi tiết, hoặc ít nhất một giá trị mặc định cần điền.",
            )
            return

        if defaults.risk_recovery == "1" and not defaults.risk_recovery_status:
            if not messagebox.askyesno(
                "Thiếu Tình trạng dự phòng",
                "Chế độ dự phòng đang chọn '1 - Có' nhưng bạn chưa chọn Tình trạng dự phòng (01/02).\n"
                "Theo chuẩn CSDL, trường này bắt buộc nhập khi Chế độ dự phòng = 1.\n\nVẫn tiếp tục?",
            ):
                return

        top = self.winfo_toplevel()
        top.config(cursor="watch")
        top.update()
        try:
            res = auto_fill_hoso(
                ws=self.session.ws,
                pdf_folder=self.pdf_folder,
                meta_excel_path=self.meta_excel_path,
                defaults=defaults,
            )
        except Exception as exc:
            messagebox.showerror("Lỗi khi tự động fill", str(exc))
            return
        finally:
            top.config(cursor="")

        if res.modified:
            self.session.has_changes = True

        report_lines: list[str] = []

        def emit(msg: str, tag: str | None = None) -> None:
            self.log(msg, tag=tag)
            report_lines.append(msg)

        emit("----- Kết quả tự động fill hồ sơ -----")
        emit(f"File Excel hồ sơ: {self.session.path}")
        if self.pdf_folder:
            emit(f"Thư mục PDF: {self.pdf_folder}")
        if self.meta_excel_path:
            emit(f"File Excel meta chi tiết: {self.meta_excel_path}")
        emit(f"Tổng số dòng hồ sơ trong Excel: {res.total_dossiers}")

        total_issues = 0

        if self.pdf_folder:
            emit(f"Số file PDF tổng tìm thấy trong thư mục: {res.pdf_total_found}")
            emit(f"Đã gán hyperlink PDF tổng (cột S): {res.pdf_linked}", tag="ok")
            if res.pdf_not_found:
                total_issues += len(res.pdf_not_found)
                emit(
                    f"\n[LỖI] Không tìm thấy file PDF tổng ({len(res.pdf_not_found)} hồ sơ):",
                    tag="err",
                )
                for row_idx, ma in res.pdf_not_found:
                    emit(
                        f"   • Dòng {row_idx} | Mã hồ sơ: {ma} | Thiếu file '{ma}.pdf' trong thư mục PDF",
                        tag="err",
                    )
            if res.has_page_col:
                emit(f"Đã điền Số lượng trang quy đổi A4 (cột K): {res.pages_filled}", tag="ok")
                if res.pages_skipped:
                    emit(f"Bỏ qua ô Số lượng trang đã có sẵn: {res.pages_skipped}")
                if res.page_conversions:
                    emit(
                        f"Chi tiết hồ sơ có trang A3/A5 được quy đổi ({len(res.page_conversions)} hồ sơ):"
                    )
                    for row_idx, ma, info in res.page_conversions:
                        emit(f"   • Dòng {row_idx} ({ma}): {info.breakdown_text()}")
                if res.page_errors:
                    total_issues += len(res.page_errors)
                    emit(
                        f"\n[LỖI] Không đọc được số trang PDF ({len(res.page_errors)} file):",
                        tag="err",
                    )
                    for row_idx, ma, fpath, err in res.page_errors:
                        emit(
                            f"   • Dòng {row_idx} | Mã hồ sơ: {ma} | File: {fpath} | Lỗi: {err}",
                            tag="err",
                        )
            if res.pdf_duplicates:
                total_issues += len(res.pdf_duplicates)
                emit(
                    f"\n[CẢNH BÁO] Tên file PDF tổng bị trùng ({len(res.pdf_duplicates)} nhóm — đã dùng file đầu tiên):",
                    tag="warn",
                )
                for key, paths in res.pdf_duplicates.items():
                    emit(f"   • {key}.pdf: " + " | ".join(paths), tag="warn")

        if self.meta_excel_path:
            if res.meta_summary:
                emit(
                    f"File meta chi tiết: {res.meta_summary.total_rows} tài liệu / "
                    f"{res.meta_summary.dossier_count} hồ sơ"
                )
                if res.meta_summary.duplicate_codes:
                    total_issues += len(res.meta_summary.duplicate_codes)
                    emit(
                        f"\n[CẢNH BÁO] File meta chi tiết có mã lưu trữ bị trùng ({len(res.meta_summary.duplicate_codes)} mã):",
                        tag="warn",
                    )
                    for ma_k, rows in res.meta_summary.duplicate_codes.items():
                        emit(
                            f"   • Mã '{ma_k}' lặp tại các dòng: {', '.join(map(str, rows))}",
                            tag="warn",
                        )
            if res.has_total_doc_col:
                emit(f"Đã điền Tổng số tài liệu (cột I): {res.docs_filled}", tag="ok")
                if res.docs_skipped:
                    emit(f"Bỏ qua ô Tổng số tài liệu đã có sẵn: {res.docs_skipped}")
                if res.docs_not_found:
                    total_issues += len(res.docs_not_found)
                    emit(
                        f"\n[LỖI] Hồ sơ không có trong file meta chi tiết ({len(res.docs_not_found)} hồ sơ):",
                        tag="err",
                    )
                    for row_idx, ma in res.docs_not_found:
                        emit(
                            f"   • Dòng {row_idx} | Mã hồ sơ: {ma} | Không tìm thấy dòng tài liệu nào trong file meta chi tiết",
                            tag="err",
                        )
            else:
                emit(
                    "[CẢNH BÁO] File Excel hồ sơ không có cột 'Tổng số tài liệu trong hồ sơ'.",
                    tag="warn",
                )

        if has_any_default:
            emit(f"Đã điền giá trị danh mục mặc định: {res.defaults_filled_cells} ô", tag="ok")
            if res.defaults_skipped_cells:
                emit(f"Bỏ qua ô danh mục đã có dữ liệu: {res.defaults_skipped_cells} ô")

        for w in res.warnings:
            total_issues += 1
            emit(f"[CẢNH BÁO] {w}", tag="warn")

        if res.modified:
            emit("\nLưu ý: kết quả chưa được lưu ra file, hãy bấm Save / Save As hoặc lưu để mở Đối soát.")
        else:
            emit("\nKhông có ô nào thay đổi.")
        self.log("")

        if not show_dialog:
            return

        if total_issues > 0:
            summary = (
                f"Đã fill xong {res.total_dossiers} hồ sơ — phát hiện {total_issues} lỗi/cảnh báo cần kiểm tra! "
                "Lưu file để mở ngay tab 'Đối soát & Sửa' hoặc xem chi tiết bên dưới."
            )
        else:
            summary = (
                f"Đã fill xong {res.total_dossiers} hồ sơ (không có lỗi)! "
                "Bạn có thể lưu file và chuyển sang tab 'Đối soát & Sửa' để kiểm tra trực quan."
            )

        actions: list[tuple[str, str, bool]] = []
        if self.on_open_reconcile:
            actions.append(("save_reconcile", "Lưu & Mở Đối soát", True))
            actions.append(("save_as_reconcile", "Save As & Mở Đối soát", False))
            actions.append(("close", "Đóng (xem log)", False))
        else:
            actions.append(("close", "Đóng", True))

        act = show_report_dialog(
            self,
            title="Hoàn thành Auto fill Hồ sơ",
            summary_text=summary,
            detail_text="\n".join(report_lines),
            has_errors=(total_issues > 0),
            actions=actions,
        )
        if act == "save_reconcile" and self.on_open_reconcile:
            saved_ok = True if not self.session.has_changes else self.session.ask_save()
            if saved_ok and self.session.path:
                self.log(f"Đã lưu: {self.session.path}", tag="ok")
                self.on_open_reconcile(self.session.path, self.pdf_folder)
        elif act == "save_as_reconcile" and self.on_open_reconcile:
            if self.session.ask_save_as() and self.session.path:
                self.log(f"Đã lưu: {self.session.path}", tag="ok")
                self.on_open_reconcile(self.session.path, self.pdf_folder)

    def save(self) -> None:
        if self.session.ask_save():
            self.log(f"Đã lưu: {self.session.path}")

    def save_as(self) -> None:
        if self.session.ask_save_as():
            self.log(f"Đã lưu: {self.session.path}")
