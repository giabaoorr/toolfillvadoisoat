"""Động cơ đối soát toàn diện cho mẫu Excel cấp Hồ sơ:
  - Kiểm tra ô trống theo danh sách cột ở tab Cấu hình
  - Tự động sửa lại hyperlink PDF tổng nếu bị hỏng / chưa gán (khi có thư mục PDF)
  - Kiểm tra thiếu PDF tổng, trùng mã hồ sơ, file PDF tổng mồ côi
  - Đối chiếu Số lượng trang (cột K) với số trang quy đổi A4 từ file PDF tổng (1 A3 = 2 A4, 2 A5 = 1 A4)
  - Đối chiếu Tổng số tài liệu (cột I) với file Excel meta chi tiết (nếu đã chọn)
  - Kiểm tra hợp lệ danh mục CSDL (C, D, E, L, N, P, Q) và ràng buộc P=1 bắt buộc nhập Q
  - Kiểm tra & tự động sửa định dạng ngày (cột F, G) và kiểm tra Thời gian bắt đầu <= Kết thúc
"""

from __future__ import annotations

from dataclasses import dataclass, field
import os

from catalog import (
    MULTI_LANGUAGE_HEADER,
    SINGLE_CATALOG_BY_HEADER,
    date_error,
    fixed_date,
    is_blank,
    normalize_text,
    parse_comparable_date,
    validate_languages,
    validate_risk_recovery_pair,
    validate_single_catalog,
)
from excel_hoso import (
    DossierColumns,
    column_headers,
    find_dossier_columns,
    hyperlink_path,
    iter_dossier_rows,
    set_pdf_hyperlink,
)
from meta_doc_counter import count_docs_from_meta_excel
from pdf_finder import build_pdf_index, filter_dossier_pdfs, make_key
from pdf_page_convert import PageCountInfo, count_pages_converted, format_pages


@dataclass
class RowCheckResult:
    row: int
    ma_ho_so: str
    pdf_path: str | None = None
    page_info: PageCountInfo | None = None
    meta_doc_count: int | None = None
    missing_cols: list[int] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.missing_cols and not self.errors

    def status_text(self, header_names: dict[int, str]) -> str:
        parts: list[str] = []
        if self.missing_cols:
            names = [header_names.get(c, str(c)) for c in self.missing_cols]
            parts.append("Thiếu: " + ", ".join(names))
        if self.errors:
            parts.extend(self.errors)
        return "; ".join(parts) if parts else "Đủ"


@dataclass
class ReconcileResult:
    rows: list[RowCheckResult] = field(default_factory=list)
    by_row: dict[int, RowCheckResult] = field(default_factory=dict)
    orphan_pdfs: list[str] = field(default_factory=list)
    duplicate_pdfs: dict[str, list[str]] = field(default_factory=dict)
    relinked_count: int = 0
    dates_fixed: int = 0
    folder_checked: bool = False
    meta_checked: bool = False

    @property
    def ok_count(self) -> int:
        return sum(1 for r in self.rows if r.ok)

    @property
    def bad_count(self) -> int:
        return len(self.rows) - self.ok_count


def _parse_int(value: object) -> int | None:
    if is_blank(value):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float) and value.is_integer():
        return int(value)
    text = str(value).strip()
    if text.isdigit():
        return int(text)
    return None


def check_single_row(
    ws,
    cols: DossierColumns,
    row_idx: int,
    ma_ho_so: str,
    check_cols: list[int],
    excel_path: str | None,
    dossier_pdfs: dict[str, str] | None = None,
    meta_counts: dict[str, int] | None = None,
    duplicate_ma_rows: dict[str, list[int]] | None = None,
    page_cache: dict[str, PageCountInfo | str] | None = None,
) -> RowCheckResult:
    """Kiểm tra toàn bộ lỗi của một dòng hồ sơ (dùng cả khi đối soát và khi vừa sửa tay 1 ô)."""
    result = RowCheckResult(row=row_idx, ma_ho_so=ma_ho_so)
    key = make_key(ma_ho_so)

    # 1. Kiểm tra ô trống theo cấu hình
    for c in check_cols:
        if is_blank(ws.cell(row=row_idx, column=c).value):
            result.missing_cols.append(c)

    # 2. Kiểm tra trùng mã hồ sơ trong Excel
    if duplicate_ma_rows and key in duplicate_ma_rows and len(duplicate_ma_rows[key]) > 1:
        others = [str(r) for r in duplicate_ma_rows[key] if r != row_idx]
        result.errors.append(f"Trùng mã hồ sơ (dòng {', '.join(others)})")

    # 3. Kiểm tra PDF tổng
    pdf_cell = ws.cell(row=row_idx, column=cols.pdf_col)
    linked_path = hyperlink_path(pdf_cell, excel_path)
    if dossier_pdfs is not None:
        folder_pdf = dossier_pdfs.get(key)
        if folder_pdf:
            result.pdf_path = folder_pdf
        else:
            result.errors.append("Thiếu file PDF tổng")
            if linked_path and os.path.isfile(linked_path):
                result.pdf_path = linked_path
    else:
        if linked_path:
            if os.path.isfile(linked_path):
                result.pdf_path = linked_path
            else:
                result.errors.append("Link PDF hỏng (không thấy file)")

    # 4. Đối chiếu Số lượng trang quy đổi A4 từ PDF tổng
    if result.pdf_path and cols.page_col is not None:
        cache = page_cache if page_cache is not None else {}
        cached = cache.get(result.pdf_path)
        if cached is None:
            try:
                cached = count_pages_converted(result.pdf_path)
            except Exception as exc:
                cached = str(exc)
            cache[result.pdf_path] = cached

        if isinstance(cached, PageCountInfo):
            result.page_info = cached
            excel_pages = _parse_int(ws.cell(row=row_idx, column=cols.page_col).value)
            if excel_pages is not None and excel_pages != cached.a4_pages:
                result.errors.append(
                    f"Lệch số trang (Excel {excel_pages:02d} ≠ PDF {format_pages(cached.a4_pages)} A4)"
                )
        else:
            fname = os.path.basename(result.pdf_path)
            result.errors.append(f"Lỗi đọc PDF ({fname}): {cached}")

    # 5. Đối chiếu Tổng số tài liệu với file Excel meta chi tiết
    if meta_counts is not None and cols.total_doc_col is not None:
        expected_docs = meta_counts.get(key)
        result.meta_doc_count = expected_docs
        excel_docs = _parse_int(ws.cell(row=row_idx, column=cols.total_doc_col).value)
        if expected_docs is None:
            result.errors.append("Không có hồ sơ này trong file meta chi tiết")
        elif excel_docs is not None and excel_docs != expected_docs:
            result.errors.append(
                f"Lệch tổng tài liệu (Excel {excel_docs} ≠ Meta {expected_docs})"
            )

    # 6. Kiểm tra danh mục CSDL (C, D, E, L, N, P, Q)
    for norm_name, col_idx in cols.by_norm_name.items():
        val = ws.cell(row=row_idx, column=col_idx).value
        if norm_name in SINGLE_CATALOG_BY_HEADER:
            err = validate_single_catalog(norm_name, val)
            if err:
                result.errors.append(f"{norm_name.capitalize()}: {err}")
        elif norm_name == MULTI_LANGUAGE_HEADER:
            err = validate_languages(val)
            if err:
                result.errors.append(f"Ngôn ngữ: {err}")

    if cols.risk_recovery_col is not None and cols.risk_status_col is not None:
        rr_val = ws.cell(row=row_idx, column=cols.risk_recovery_col).value
        rs_val = ws.cell(row=row_idx, column=cols.risk_status_col).value
        pair_err = validate_risk_recovery_pair(rr_val, rs_val)
        if pair_err:
            result.errors.append(pair_err)

    # 7. Kiểm tra định dạng ngày (F, G) và logic bắt đầu <= kết thúc
    start_val = ws.cell(row=row_idx, column=cols.start_date_col).value if cols.start_date_col else None
    end_val = ws.cell(row=row_idx, column=cols.end_date_col).value if cols.end_date_col else None
    if cols.start_date_col:
        err = date_error(start_val)
        if err:
            result.errors.append(f"Ngày bắt đầu: {err}")
    if cols.end_date_col:
        err = date_error(end_val)
        if err:
            result.errors.append(f"Ngày kết thúc: {err}")
    if cols.start_date_col and cols.end_date_col:
        d_start = parse_comparable_date(start_val, as_end=False)
        d_end = parse_comparable_date(end_val, as_end=True)
        if d_start and d_end and d_start > d_end:
            result.errors.append("Thời gian bắt đầu lớn hơn thời gian kết thúc")

    return result


def run_reconcile(
    ws,
    check_cols: list[int],
    excel_path: str | None = None,
    pdf_folder: str | None = None,
    meta_excel_path: str | None = None,
) -> tuple[ReconcileResult, dict[str, str] | None, dict[str, int] | None, dict[str, list[int]], dict[str, PageCountInfo | str]]:
    """Chạy đối soát toàn bộ bảng hồ sơ, tự sửa ngày thiếu số 0 và relink PDF hỏng."""
    cols = find_dossier_columns(ws)
    res = ReconcileResult(
        folder_checked=bool(pdf_folder),
        meta_checked=bool(meta_excel_path),
    )

    dossier_pdfs: dict[str, str] | None = None
    if pdf_folder:
        all_index, duplicates = build_pdf_index(pdf_folder)
        dossier_pdfs, _children = filter_dossier_pdfs(all_index)
        res.duplicate_pdfs = {
            k: paths for k, paths in duplicates.items() if k in dossier_pdfs
        }

    meta_counts: dict[str, int] | None = None
    if meta_excel_path:
        meta_counts = count_docs_from_meta_excel(meta_excel_path).counts

    # Gom danh sách dòng & phát hiện trùng Mã hồ sơ
    row_items = list(iter_dossier_rows(ws, cols.header_row, cols.ma_col))
    duplicate_ma_rows: dict[str, list[int]] = {}
    excel_keys: set[str] = set()
    for r_idx, ma in row_items:
        k = make_key(ma)
        excel_keys.add(k)
        duplicate_ma_rows.setdefault(k, []).append(r_idx)

    # Tự động sửa ngày thiếu số 0 / kiểu ngày Excel về DD/MM/YYYY
    for date_col in (cols.start_date_col, cols.end_date_col):
        if date_col is None:
            continue
        for r_idx, _ma in row_items:
            cell = ws.cell(row=r_idx, column=date_col)
            fixed = fixed_date(cell.value)
            if fixed is not None:
                cell.value = fixed
                cell.number_format = "@"
                res.dates_fixed += 1

    # Tự động gán lại link hỏng / thiếu link nếu tìm thấy PDF tổng đúng tên trong thư mục
    page_cache: dict[str, PageCountInfo | str] = {}
    if dossier_pdfs is not None:
        for r_idx, ma in row_items:
            k = make_key(ma)
            folder_pdf = dossier_pdfs.get(k)
            if not folder_pdf:
                continue
            pdf_cell = ws.cell(row=r_idx, column=cols.pdf_col)
            cur_path = hyperlink_path(pdf_cell, excel_path)
            wrong_name = False
            if cur_path:
                stem = os.path.splitext(os.path.basename(cur_path))[0]
                wrong_name = make_key(stem) != k
            if not cur_path or not os.path.isfile(cur_path) or wrong_name:
                set_pdf_hyperlink(pdf_cell, folder_pdf)
                res.relinked_count += 1
                if cols.page_col is not None:
                    try:
                        info = count_pages_converted(folder_pdf)
                        page_cache[folder_pdf] = info
                        p_cell = ws.cell(row=r_idx, column=cols.page_col)
                        if is_blank(p_cell.value):
                            p_cell.value = format_pages(info.a4_pages)
                            p_cell.number_format = "@"
                    except Exception as exc:
                        page_cache[folder_pdf] = str(exc)

        # File PDF tổng mồ côi (có trong thư mục nhưng không có dòng Excel)
        for k, path in sorted(dossier_pdfs.items()):
            if k not in excel_keys:
                res.orphan_pdfs.append(path)

    # Kiểm tra từng dòng hồ sơ
    for r_idx, ma in row_items:
        row_res = check_single_row(
            ws=ws,
            cols=cols,
            row_idx=r_idx,
            ma_ho_so=ma,
            check_cols=check_cols,
            excel_path=excel_path,
            dossier_pdfs=dossier_pdfs,
            meta_counts=meta_counts,
            duplicate_ma_rows=duplicate_ma_rows,
            page_cache=page_cache,
        )
        res.rows.append(row_res)
        res.by_row[r_idx] = row_res

    return res, dossier_pdfs, meta_counts, duplicate_ma_rows, page_cache


def format_reconcile_report(
    res: ReconcileResult,
    header_names: dict[int, str],
    excel_path: str | None = None,
    pdf_folder: str | None = None,
) -> str:
    """Tạo báo cáo chi tiết các lỗi đối soát: file nào, dòng nào, mã hồ sơ nào, lỗi cụ thể gì."""
    lines: list[str] = []
    if excel_path:
        lines.append(f"File Excel: {excel_path}")
    if pdf_folder:
        lines.append(f"Thư mục PDF: {pdf_folder}")
    lines.append(
        f"Kết quả: {len(res.rows)} hồ sơ — ✔ {res.ok_count} đủ | ✖ {res.bad_count} lỗi"
    )
    if res.relinked_count:
        lines.append(f"Đã tự cập nhật lại {res.relinked_count} link PDF tổng (chưa lưu).")
    if res.dates_fixed:
        lines.append(f"Đã tự chuẩn hóa {res.dates_fixed} ô ngày về DD/MM/YYYY (chưa lưu).")
    lines.append("")

    bad_rows = [r for r in res.rows if not r.ok]
    if bad_rows:
        lines.append(f"=== CHI TIẾT HỒ SƠ BỊ LỖI ({len(bad_rows)} hồ sơ) ===")
        for idx, r in enumerate(bad_rows, start=1):
            lines.append(f"{idx}. Dòng {r.row} | Mã hồ sơ: {r.ma_ho_so}")
            if r.pdf_path:
                lines.append(f"   File PDF: {r.pdf_path}")
            if r.missing_cols:
                names = [header_names.get(c, str(c)) for c in r.missing_cols]
                lines.append(f"   - Thiếu dữ liệu cột: {', '.join(names)}")
            for err in r.errors:
                lines.append(f"   - {err}")
        lines.append("")

    if res.duplicate_pdfs:
        lines.append(f"=== FILE PDF TỔNG BỊ TRÙNG TÊN ({len(res.duplicate_pdfs)} nhóm) ===")
        for key, paths in res.duplicate_pdfs.items():
            lines.append(f"• {key}.pdf:")
            for p in paths:
                lines.append(f"   - {p}")
        lines.append("")

    if res.orphan_pdfs:
        lines.append(
            f"=== FILE PDF TỔNG KHÔNG CÓ TRONG EXCEL ({len(res.orphan_pdfs)} file) ==="
        )
        for p in res.orphan_pdfs:
            lines.append(f"• {os.path.basename(p)}  ({p})")
        lines.append("")

    if not bad_rows and not res.duplicate_pdfs and not res.orphan_pdfs:
        lines.append("Không phát hiện lỗi nào. Toàn bộ hồ sơ đều hợp lệ!")

    return "\n".join(lines).rstrip()

