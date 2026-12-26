"""Đọc, nhận diện cột, ghi hyperlink và quản lý phiên làm việc với file Excel cấp Hồ sơ."""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass
import os
from tkinter import filedialog, messagebox
from urllib.parse import unquote, urlparse
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

from catalog import is_blank, normalize_text

MAX_HEADER_SEARCH_ROWS = 10
EXCEL_TYPES = [("Excel", "*.xlsx *.xlsm"), ("Tất cả", "*.*")]
EXCEL_EXTS = (".xlsx", ".xlsm")

# Tên tiêu đề chuẩn hóa cho mẫu Excel cấp Hồ sơ
H_MA_HO_SO = "mã hồ sơ"
H_TIEU_DE = "tiêu đề hồ sơ"
H_THOI_HAN = "thời hạn lưu trữ"
H_CHE_DO_SD = "chế độ sử dụng"
H_NGON_NGU = "ngôn ngữ"
H_BAT_DAU = "thời gian bắt đầu"
H_KET_THUC = "thời gian kết thúc"
H_TU_KHOA = "từ khóa"
H_TONG_TAILIEU = "tổng số tài liệu trong hồ sơ"
H_SO_TO = "số lượng tờ"
H_SO_TRANG = "số lượng trang"
H_TINH_TRANG_VL = "tình trạng vật lý"
H_KY_HIEU = "ký hiệu thông tin"
H_TIN_CAY = "mức độ tin cậy"
H_MA_GOC_GIAY = "mã hồ sơ gốc giấy (nếu có)"
H_CHE_DO_DP = "chế độ dự phòng"
H_TINH_TRANG_DP = "tình trạng dự phòng"
H_GHI_CHU = "ghi chú"
H_FILE_PDF = "file pdf"


@dataclass
class DossierColumns:
    header_row: int
    ma_col: int
    pdf_col: int
    page_col: int | None
    total_doc_col: int | None
    start_date_col: int | None
    end_date_col: int | None
    maintenance_col: int | None
    mode_col: int | None
    language_col: int | None
    physical_col: int | None
    confidence_col: int | None
    risk_recovery_col: int | None
    risk_status_col: int | None
    by_norm_name: dict[str, int]


def load_workbook(path: str):
    return openpyxl.load_workbook(path)


def save_workbook(wb, path: str) -> None:
    try:
        wb.save(path)
    except PermissionError as exc:
        raise PermissionError(
            f"Không ghi được file:\n{path}\n\n"
            "Có thể file đang mở trong Excel, hãy đóng lại rồi thử lại."
        ) from exc
    except OSError as exc:
        raise OSError(f"Không ghi được file:\n{path}\n\n{exc}") from exc


def insert_column_after(ws, header_row: int, col: int, title: str) -> int:
    """Chèn cột mới ngay sau cột `col`, giữ định dạng, độ rộng và dời hyperlink/merged cells."""
    new_col = col + 1
    last_col = ws.max_column

    # Lưu hyperlink các cột phía sau trước khi chèn
    saved_links: list[tuple[int, int, Hyperlink]] = []
    for row in ws.iter_rows(min_col=new_col, max_col=last_col):
        for cell in row:
            if cell.hyperlink:
                saved_links.append((cell.row, cell.column, copy(cell.hyperlink)))
                cell.hyperlink = None

    # Lưu độ rộng / ẩn của cột phía sau
    saved_dims: dict[int, tuple[float | None, bool]] = {}
    for c in range(new_col, last_col + 1):
        letter = get_column_letter(c)
        dim = ws.column_dimensions.get(letter)
        if dim:
            saved_dims[c] = (dim.width, bool(dim.hidden))

    ws.insert_cols(new_col, amount=1)

    # Khôi phục hyperlink đã dịch sang phải 1 cột
    for r, c, link in saved_links:
        dst = ws.cell(row=r, column=c + 1)
        link.ref = dst.coordinate
        dst.hyperlink = link

    # Khôi phục độ rộng cột
    for c in range(last_col, new_col - 1, -1):
        if c in saved_dims:
            w, h = saved_dims[c]
            dim = ws.column_dimensions[get_column_letter(c + 1)]
            dim.width = w
            dim.hidden = h

    # Chép độ rộng từ cột gốc sang cột mới
    src_dim = ws.column_dimensions.get(get_column_letter(col))
    if src_dim and src_dim.width:
        ws.column_dimensions[get_column_letter(new_col)].width = max(src_dim.width, 28)
    else:
        ws.column_dimensions[get_column_letter(new_col)].width = 28

    # Chép định dạng từ cột bên trái cho toàn bộ dòng
    for r in range(1, ws.max_row + 1):
        src = ws.cell(row=r, column=col)
        dst = ws.cell(row=r, column=new_col)
        if src.has_style:
            dst._style = copy(src._style)

    ws.cell(row=header_row, column=new_col, value=title)
    return new_col


def ensure_pdf_column(ws) -> str | None:
    """Nếu file có cột 'Mã hồ sơ' nhưng chưa có cột 'File PDF', chèn ngay sau cột 'Ghi chú'."""
    for r in range(1, min(MAX_HEADER_SEARCH_ROWS, ws.max_row) + 1):
        headers = {
            normalize_text(ws.cell(row=r, column=c).value): c
            for c in range(1, ws.max_column + 1)
        }
        if H_MA_HO_SO in headers:
            if H_FILE_PDF in headers:
                return None
            if H_GHI_CHU in headers:
                new_col = insert_column_after(ws, r, headers[H_GHI_CHU], "File PDF")
                return get_column_letter(new_col)
            # Nếu cũng không có Ghi chú thì chèn cuối bảng
            new_col = insert_column_after(ws, r, ws.max_column, "File PDF")
            return get_column_letter(new_col)
    return None


def find_dossier_columns(ws) -> DossierColumns:
    """Tìm dòng tiêu đề và vị trí các cột trong mẫu Excel cấp Hồ sơ."""
    for r in range(1, min(MAX_HEADER_SEARCH_ROWS, ws.max_row) + 1):
        by_name: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            norm = normalize_text(ws.cell(row=r, column=c).value)
            if norm and norm not in by_name:
                by_name[norm] = c
        if H_MA_HO_SO in by_name and H_FILE_PDF in by_name:
            return DossierColumns(
                header_row=r,
                ma_col=by_name[H_MA_HO_SO],
                pdf_col=by_name[H_FILE_PDF],
                page_col=by_name.get(H_SO_TRANG),
                total_doc_col=by_name.get(H_TONG_TAILIEU),
                start_date_col=by_name.get(H_BAT_DAU),
                end_date_col=by_name.get(H_KET_THUC),
                maintenance_col=by_name.get(H_THOI_HAN),
                mode_col=by_name.get(H_CHE_DO_SD),
                language_col=by_name.get(H_NGON_NGU),
                physical_col=by_name.get(H_TINH_TRANG_VL),
                confidence_col=by_name.get(H_TIN_CAY),
                risk_recovery_col=by_name.get(H_CHE_DO_DP),
                risk_status_col=by_name.get(H_TINH_TRANG_DP),
                by_norm_name=by_name,
            )

    raise ValueError(
        f"Không tìm thấy cột 'Mã hồ sơ' và 'File PDF' trong {MAX_HEADER_SEARCH_ROWS} dòng đầu "
        f"của sheet '{ws.title}'.\nHãy chắc chắn bạn đã chọn đúng mẫu Excel cấp Hồ sơ."
    )


def column_headers(ws, header_row: int) -> list[tuple[int, str, str]]:
    """Danh sách (số cột, chữ cột, tên tiêu đề) từ cột A đến cột cuối có tiêu đề."""
    headers: list[tuple[int, str, str]] = []
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=header_row, column=c).value
        text = "" if val is None else str(val).strip()
        headers.append((c, get_column_letter(c), text))
    while headers and headers[-1][2] == "":
        headers.pop()
    return headers


def iter_dossier_rows(ws, header_row: int, ma_col: int):
    """Duyệt các dòng dữ liệu hồ sơ: trả về (row_idx, ma_ho_so).

    Tự động bỏ qua dòng trống và dòng đánh số cột (1, 2, 3...).
    """
    for r in range(header_row + 1, ws.max_row + 1):
        val = ws.cell(row=r, column=ma_col).value
        if is_blank(val):
            continue
        ma = str(val).strip()
        if ma.isdigit():
            continue
        yield r, ma


def set_pdf_hyperlink(cell, pdf_path: str) -> None:
    """Gán hyperlink tới file PDF tổng và đặt tên hiển thị là tên file."""
    filename = os.path.basename(pdf_path)
    cell.value = filename
    cell.hyperlink = Hyperlink(ref=cell.coordinate, target=pdf_path)
    cell.style = "Hyperlink"


def hyperlink_path(cell, excel_path: str | None) -> str | None:
    """Lấy đường dẫn thật mà hyperlink của ô đang trỏ tới."""
    link = cell.hyperlink
    if not link or not link.target:
        return None
    target = link.target
    if target.lower().startswith("file:"):
        parsed = urlparse(target)
        decoded = unquote(parsed.path)
        if parsed.netloc:
            return f"//{parsed.netloc}{decoded}"
        if decoded.startswith("/") and len(decoded) >= 3 and decoded[2] == ":":
            decoded = decoded[1:]
        return os.path.normpath(decoded)
    decoded = unquote(target)
    if os.path.isabs(decoded):
        return os.path.normpath(decoded)
    if excel_path:
        return os.path.normpath(os.path.join(os.path.dirname(excel_path), decoded))
    return os.path.normpath(decoded)


class ExcelSession:
    """Quản lý phiên làm việc với file Excel: mở, theo dõi thay đổi, Save / Save As."""

    def __init__(self, save_as_suffix: str = "_da_fill_hoso") -> None:
        self.save_as_suffix = save_as_suffix
        self.path: str | None = None
        self.workbook = None
        self._has_changes: bool = False
        self.revision: int = 0
        self._mtime: float | None = None
        self.added_pdf_col: str | None = None

    @property
    def has_changes(self) -> bool:
        return self._has_changes

    @has_changes.setter
    def has_changes(self, value: bool) -> None:
        self._has_changes = bool(value)
        self.revision += 1

    @property
    def ws(self):
        return self.workbook.active if self.workbook is not None else None

    def load(self, path: str) -> None:
        wb = load_workbook(path)
        added = ensure_pdf_column(wb.active)
        # Xác thực đúng cấu trúc mẫu hồ sơ ngay lúc mở
        find_dossier_columns(wb.active)
        self.workbook = wb
        self.path = path
        self.added_pdf_col = added
        self._has_changes = bool(added)
        self.revision += 1
        try:
            self._mtime = os.path.getmtime(path)
        except OSError:
            self._mtime = None

    def reset(self) -> None:
        self.path = None
        self.workbook = None
        self._has_changes = False
        self.revision += 1
        self._mtime = None
        self.added_pdf_col = None

    def changed_on_disk(self) -> bool:
        if not self.path or self._mtime is None:
            return False
        try:
            return os.path.getmtime(self.path) != self._mtime
        except OSError:
            return False

    def write(self, path: str) -> None:
        save_workbook(self.workbook, path)
        self.path = path
        self.has_changes = False
        self.added_pdf_col = None
        try:
            self._mtime = os.path.getmtime(path)
        except OSError:
            self._mtime = None

    def confirm_discard(self) -> bool:
        if not self.has_changes:
            return True
        return messagebox.askyesno(
            "Chưa lưu",
            f"Có thay đổi chưa lưu trong:\n{self.path}\n\nBỏ qua và tiếp tục?",
        )

    def ask_save(self) -> bool:
        if not self.workbook or not self.path:
            messagebox.showwarning("Thiếu dữ liệu", "Chưa mở file Excel.")
            return False
        if self.changed_on_disk():
            question = (
                "File đã bị thay đổi bên ngoài (hoặc ở tab khác) kể từ lúc mở.\n"
                "Ghi đè sẽ làm mất các thay đổi đó.\n\nVẫn ghi đè file gốc?"
            )
        else:
            question = f"Ghi đè file gốc?\n{self.path}"
        if not messagebox.askyesno("Xác nhận", question):
            return False
        return self._write_with_message(self.path)

    def save_now(self) -> bool:
        if not self.workbook or not self.path:
            return False
        return self._write_with_message(self.path, silent_success=True)

    def ask_save_as(self) -> bool:
        if not self.workbook or not self.path:
            messagebox.showwarning("Thiếu dữ liệu", "Chưa mở file Excel.")
            return False
        base, ext = os.path.splitext(os.path.basename(self.path))
        default_name = f"{base}{self.save_as_suffix}{ext or '.xlsx'}"
        target = filedialog.asksaveasfilename(
            title="Lưu thành file mới",
            initialdir=os.path.dirname(self.path),
            initialfile=default_name,
            defaultextension=ext or ".xlsx",
            filetypes=EXCEL_TYPES,
        )
        if not target:
            return False
        return self._write_with_message(target)

    def _write_with_message(self, path: str, *, silent_success: bool = False) -> bool:
        try:
            self.write(path)
        except Exception as exc:
            messagebox.showerror("Lỗi khi lưu", f"Chưa lưu gì:\n{exc}")
            return False
        if not silent_success:
            messagebox.showinfo("Đã lưu", f"Đã lưu file:\n{path}")
        return True
