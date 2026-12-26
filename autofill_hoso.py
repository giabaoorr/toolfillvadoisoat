"""Động cơ tự động điền dữ liệu hàng loạt vào mẫu Excel cấp Hồ sơ:
  - Gán hyperlink file PDF tổng vào cột S (File PDF)
  - Đếm và quy đổi số trang PDF tổng theo khổ giấy (1 A3 = 2 A4, 2 A5 = 1 A4) vào cột K
  - Đếm Tổng số tài liệu trong hồ sơ từ file Excel meta chi tiết vào cột I
  - Điền các giá trị danh mục mặc định vào cột C, D, E, L, N, P, Q
"""

from __future__ import annotations

from dataclasses import dataclass, field

from catalog import (
    CONFIDENCE_LEVEL_OPTIONS,
    MAINTENANCE_OPTIONS,
    MODE_OPTIONS,
    PHYSICAL_FORMAT_OPTIONS,
    RISK_RECOVERY_OPTIONS,
    RISK_RECOVERY_STATUS_OPTIONS,
    format_languages,
    is_blank,
    normalize_code,
)
from excel_hoso import (
    find_dossier_columns,
    iter_dossier_rows,
    set_pdf_hyperlink,
)
from meta_doc_counter import MetaDocSummary, count_docs_from_meta_excel
from pdf_finder import build_pdf_index, filter_dossier_pdfs, make_key
from pdf_page_convert import PageCountInfo, count_pages_converted, format_pages


@dataclass
class BatchDefaults:
    maintenance: str = ""          # Cột C: 01..07
    mode: str = ""                 # Cột D: 01..03
    languages: list[str] = field(default_factory=list)  # Cột E: ['01', '02'] -> '01, 02'
    physical_format: str = ""      # Cột L: 01..03
    confidence_level: str = ""     # Cột N: 01..03
    risk_recovery: str = ""        # Cột P: '1' hoặc '0'
    risk_recovery_status: str = "" # Cột Q: '01' hoặc '02' (chỉ điền khi P == '1')
    overwrite_existing: bool = False


@dataclass
class AutoFillHosoResult:
    total_dossiers: int = 0
    pdf_total_found: int = 0
    pdf_linked: int = 0
    pdf_not_found: list[tuple[int, str]] = field(default_factory=list)
    pdf_duplicates: dict[str, list[str]] = field(default_factory=dict)

    has_page_col: bool = False
    pages_filled: int = 0
    pages_skipped: int = 0
    page_errors: list[tuple[int, str, str, str]] = field(default_factory=list)
    page_conversions: list[tuple[int, str, PageCountInfo]] = field(default_factory=list)

    has_meta_file: bool = False
    has_total_doc_col: bool = False
    docs_filled: int = 0
    docs_skipped: int = 0
    docs_not_found: list[tuple[int, str]] = field(default_factory=list)
    meta_summary: MetaDocSummary | None = None

    defaults_filled_cells: int = 0
    defaults_skipped_cells: int = 0
    warnings: list[str] = field(default_factory=list)

    @property
    def modified(self) -> bool:
        return (
            self.pdf_linked > 0
            or self.pages_filled > 0
            or self.docs_filled > 0
            or self.defaults_filled_cells > 0
        )


def _write_text_cell(cell, value: str, overwrite: bool) -> bool:
    if not overwrite and not is_blank(cell.value):
        return False
    cell.value = value
    cell.number_format = "@"
    return True


def _write_int_cell(cell, value: int, overwrite: bool) -> bool:
    if not overwrite and not is_blank(cell.value):
        return False
    cell.value = value
    return True


def auto_fill_hoso(
    ws,
    pdf_folder: str | None = None,
    meta_excel_path: str | None = None,
    defaults: BatchDefaults | None = None,
) -> AutoFillHosoResult:
    """Thực thi auto-fill hàng loạt vào worksheet mẫu cấp Hồ sơ."""
    cols = find_dossier_columns(ws)
    defaults = defaults or BatchDefaults()
    overwrite = defaults.overwrite_existing

    res = AutoFillHosoResult(
        has_page_col=cols.page_col is not None,
        has_total_doc_col=cols.total_doc_col is not None,
        has_meta_file=bool(meta_excel_path),
    )

    # 1. Quét thư mục PDF (nếu có)
    dossier_pdfs: dict[str, str] = {}
    if pdf_folder:
        all_index, duplicates = build_pdf_index(pdf_folder)
        dossier_pdfs, _children = filter_dossier_pdfs(all_index)
        res.pdf_total_found = len(dossier_pdfs)
        res.pdf_duplicates = {
            k: paths for k, paths in duplicates.items() if k in dossier_pdfs
        }

    # 2. Đọc file Excel meta chi tiết (nếu có)
    meta_counts: dict[str, int] = {}
    if meta_excel_path:
        summary = count_docs_from_meta_excel(meta_excel_path)
        res.meta_summary = summary
        meta_counts = summary.counts

    # 3. Chuẩn bị danh sách giá trị mặc định cần điền (cột, giá trị)
    default_entries: list[tuple[int | None, str, bool]] = []
    if defaults.maintenance:
        default_entries.append(
            (cols.maintenance_col, normalize_code(defaults.maintenance, MAINTENANCE_OPTIONS), True)
        )
    if defaults.mode:
        default_entries.append(
            (cols.mode_col, normalize_code(defaults.mode, MODE_OPTIONS), True)
        )
    if defaults.languages:
        lang_str = format_languages(defaults.languages)
        if lang_str:
            default_entries.append((cols.language_col, lang_str, True))
    if defaults.physical_format:
        default_entries.append(
            (cols.physical_col, normalize_code(defaults.physical_format, PHYSICAL_FORMAT_OPTIONS), True)
        )
    if defaults.confidence_level:
        default_entries.append(
            (cols.confidence_col, normalize_code(defaults.confidence_level, CONFIDENCE_LEVEL_OPTIONS), True)
        )
    rr_code = normalize_code(defaults.risk_recovery, RISK_RECOVERY_OPTIONS) if defaults.risk_recovery else ""
    if rr_code:
        default_entries.append((cols.risk_recovery_col, rr_code, True))
    rs_code = (
        normalize_code(defaults.risk_recovery_status, RISK_RECOVERY_STATUS_OPTIONS)
        if defaults.risk_recovery_status
        else ""
    )
    if rr_code == "1":
        if rs_code:
            default_entries.append((cols.risk_status_col, rs_code, True))
        else:
            res.warnings.append(
                "Chế độ dự phòng đang chọn '1 - Có' nhưng chưa chọn Tình trạng dự phòng (01/02)."
            )
    elif rr_code == "" and rs_code:
        default_entries.append((cols.risk_status_col, rs_code, True))

    # 4. Duyệt từng dòng hồ sơ
    for row_idx, ma_ho_so in iter_dossier_rows(ws, cols.header_row, cols.ma_col):
        res.total_dossiers += 1
        key = make_key(ma_ho_so)

        # 4a. Gán PDF tổng & tính số trang quy đổi A4
        if pdf_folder:
            pdf_path = dossier_pdfs.get(key)
            if pdf_path:
                pdf_cell = ws.cell(row=row_idx, column=cols.pdf_col)
                set_pdf_hyperlink(pdf_cell, pdf_path)
                res.pdf_linked += 1

                if cols.page_col is not None:
                    page_cell = ws.cell(row=row_idx, column=cols.page_col)
                    if overwrite or is_blank(page_cell.value):
                        try:
                            info = count_pages_converted(pdf_path)
                            page_cell.value = format_pages(info.a4_pages)
                            page_cell.number_format = "@"
                            res.pages_filled += 1
                            if info.a3_count or info.a5_count or info.other_count:
                                res.page_conversions.append((row_idx, ma_ho_so, info))
                        except Exception as exc:
                            res.page_errors.append((row_idx, ma_ho_so, pdf_path, str(exc)))
                    else:
                        res.pages_skipped += 1
            else:
                res.pdf_not_found.append((row_idx, ma_ho_so))

        # 4b. Điền Tổng số tài liệu trong hồ sơ từ file Excel meta chi tiết
        if meta_excel_path and cols.total_doc_col is not None:
            doc_count = meta_counts.get(key)
            if doc_count is not None:
                doc_cell = ws.cell(row=row_idx, column=cols.total_doc_col)
                if _write_int_cell(doc_cell, doc_count, overwrite):
                    res.docs_filled += 1
                else:
                    res.docs_skipped += 1
            else:
                res.docs_not_found.append((row_idx, ma_ho_so))

        # 4c. Điền giá trị mặc định các cột danh mục
        for col_idx, val_str, as_text in default_entries:
            if col_idx is None:
                continue
            cell = ws.cell(row=row_idx, column=col_idx)
            if as_text:
                if _write_text_cell(cell, val_str, overwrite):
                    res.defaults_filled_cells += 1
                else:
                    res.defaults_skipped_cells += 1

    return res
