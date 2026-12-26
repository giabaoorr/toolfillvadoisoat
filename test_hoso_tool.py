"""Bộ kiểm thử tự động toàn diện cho HoSoTool."""

from __future__ import annotations

from datetime import datetime
import os
import tkinter as tk
import openpyxl
import pymupdf
import pytest

from autofill_hoso import BatchDefaults, auto_fill_hoso
from catalog import (
    date_error,
    fixed_date,
    format_languages,
    validate_languages,
    validate_risk_recovery_pair,
    validate_single_catalog,
)
from excel_hoso import ensure_pdf_column, find_dossier_columns, hyperlink_path
from gui import HoSoApp
from meta_doc_counter import count_docs_from_meta_excel
from pdf_finder import build_pdf_index, filter_dossier_pdfs, make_key
from pdf_page_convert import count_pages_converted, format_pages
from reconcile_hoso import format_reconcile_report, run_reconcile

# Kích thước khổ giấy ISO 216 tính theo point (1 mm = 72/25.4 pt)
MM = 72.0 / 25.4
A6_SIZE = (105 * MM, 148 * MM)
A5_SIZE = (148 * MM, 210 * MM)
B5_SIZE = (176 * MM, 250 * MM)  # Lớn hơn A5, nhỏ hơn A4 -> tính là A5
A4_SIZE = (210 * MM, 297 * MM)
A3_SIZE = (297 * MM, 420 * MM)
A3_LANDSCAPE = (420 * MM, 297 * MM)


def _make_pdf(path: str, page_sizes: list[tuple[float, float]]) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    doc = pymupdf.open()
    for w, h in page_sizes:
        page = doc.new_page(width=w, height=h)
        page.insert_text((36, 50), "Ho so luu tru")
    doc.save(path)
    doc.close()


def _make_hoso_excel(path: str, rows: list[list], *, include_pdf_col: bool = True) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    headers = [
        "Mã hồ sơ",
        "Tiêu đề hồ sơ",
        "Thời hạn lưu trữ",
        "Chế độ sử dụng",
        "Ngôn ngữ",
        "Thời gian bắt đầu",
        "Thời gian kết thúc",
        "Từ khóa",
        "Tổng số tài liệu trong hồ sơ",
        "Số lượng tờ",
        "Số lượng trang",
        "Tình trạng vật lý",
        "Ký hiệu thông tin",
        "Mức độ tin cậy",
        "Mã hồ sơ gốc giấy (nếu có)",
        "Chế độ dự phòng",
        "Tình trạng dự phòng",
        "Ghi chú",
    ]
    if include_pdf_col:
        headers.append("File PDF")
    ws.append(headers)
    ws.append(list(range(1, 19)) + ([""] if include_pdf_col else []))
    for r in rows:
        ws.append(r)
    wb.save(path)


def _make_detail_meta_excel(path: str, doc_codes: list[str]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Stt", "Mã định danh tài liệu", "Mã lưu trữ của tài liệu", "File PDF"])
    ws.append([1, 2, 3, 4])
    for idx, code in enumerate(doc_codes, start=1):
        prefix = code.rsplit(".", 1)[0]
        ws.append([idx, prefix, code, ""])
    wb.save(path)


def test_pdf_page_conversion_a3_a4_a5(tmp_path):
    pdf1 = str(tmp_path / "mixed.pdf")
    # 3 A4 (3) + 2 A3 (4, gồm 1 xoay ngang) + 2 A5 (1) = 8 trang A4
    _make_pdf(
        pdf1,
        [A4_SIZE, A4_SIZE, A4_SIZE, A3_SIZE, A3_LANDSCAPE, A5_SIZE, A5_SIZE],
    )
    info1 = count_pages_converted(pdf1)
    assert info1.raw_pages == 7
    assert info1.a4_count == 3
    assert info1.a3_count == 2
    assert info1.a5_count == 2
    assert info1.a4_pages == 8
    assert format_pages(info1.a4_pages) == "08"

    # Lẻ 3 trang A5 = 1.5 A4 -> làm tròn lên 2 A4
    pdf2 = str(tmp_path / "odd_a5.pdf")
    _make_pdf(pdf2, [A5_SIZE, A5_SIZE, A5_SIZE])
    info2 = count_pages_converted(pdf2)
    assert info2.a5_count == 3
    assert info2.a4_pages == 2

    # Nhỏ hơn A5 (A6) và giữa A5–A4 (B5) đều tính là A5 (0.5 A4)
    pdf3 = str(tmp_path / "sub_a4_variants.pdf")
    _make_pdf(pdf3, [A6_SIZE, B5_SIZE])
    info3 = count_pages_converted(pdf3)
    assert info3.a5_count == 2
    assert info3.a4_pages == 1

    # 1 tờ nhỏ hơn A5 duy nhất -> làm tròn lên tối thiểu 1 trang A4
    pdf4 = str(tmp_path / "single_a6.pdf")
    _make_pdf(pdf4, [A6_SIZE])
    info4 = count_pages_converted(pdf4)
    assert info4.a5_count == 1
    assert info4.a4_pages == 1


def test_pdf_finder_separates_dossier_and_child_pdfs(tmp_path):
    sub = tmp_path / "001"
    for i in range(1, 5):
        _make_pdf(str(sub / f"H36.17.02.1996.0001-2.000000{i}.pdf"), [A4_SIZE])
    _make_pdf(str(sub / "H36.17.02.1996.0001-2.pdf"), [A4_SIZE, A3_SIZE])

    all_idx, dups = build_pdf_index(str(tmp_path))
    assert not dups
    dossiers, children = filter_dossier_pdfs(all_idx)

    k = make_key("H36.17.02.1996.0001-2")
    assert list(dossiers.keys()) == [k]
    assert len(children[k]) == 4


def test_meta_doc_counter(tmp_path):
    meta_path = str(tmp_path / "meta_chi_tiet.xlsx")
    _make_detail_meta_excel(
        meta_path,
        [
            "H36.17.02.1996.0001-2.0000001",
            "H36.17.02.1996.0001-2.0000002",
            "H36.17.02.1996.0001-2.0000003",
            "H36.17.02.1996.0001-2.0000004",
            "H36.17.02.2006.0001-5.0000001",
            "H36.17.02.2006.0001-5.0000002",
        ],
    )
    summary = count_docs_from_meta_excel(meta_path)
    assert summary.total_rows == 6
    assert summary.dossier_count == 2
    assert summary.counts[make_key("H36.17.02.1996.0001-2")] == 4
    assert summary.counts[make_key("H36.17.02.2006.0001-5")] == 2


def test_catalog_validations_and_dates():
    assert validate_single_catalog("thời hạn lưu trữ", "01") is None
    assert validate_single_catalog("thời hạn lưu trữ", "08") is not None
    assert validate_single_catalog("chế độ sử dụng", "03") is None
    assert validate_single_catalog("chế độ dự phòng", "1") is None
    assert validate_single_catalog("chế độ dự phòng", "2") is not None

    assert format_languages(["02", "01", "01", "11"]) == "01, 02, 11"
    assert validate_languages("01, 02, 11") is None
    assert validate_languages("01, 12") is not None
    assert validate_languages("01, 01") is not None

    assert validate_risk_recovery_pair("1", "") is not None
    assert validate_risk_recovery_pair("1", "01") is None
    assert validate_risk_recovery_pair("0", "") is None

    assert fixed_date("5/3/1998") == "05/03/1998"
    assert fixed_date(datetime(2006, 4, 4)) == "04/04/2006"
    assert date_error("04/04/2006") is None
    assert date_error("04/2006") is None
    assert date_error("2006") is None
    assert date_error("31/02/2006") is not None


def test_autofill_and_reconcile_end_to_end(tmp_path):
    pdf_dir = tmp_path / "pdfs"
    # Hồ sơ 1: 2 A4 + 1 A3 = 4 A4
    _make_pdf(str(pdf_dir / "001" / "H36.17.02.2006.0001-5.pdf"), [A4_SIZE, A4_SIZE, A3_SIZE])
    _make_pdf(str(pdf_dir / "001" / "H36.17.02.2006.0001-5.0000001.pdf"), [A4_SIZE])
    # PDF mồ côi không có trong Excel
    _make_pdf(str(pdf_dir / "002" / "H36.17.02.2099.9999-5.pdf"), [A4_SIZE])

    meta_path = str(tmp_path / "meta.xlsx")
    _make_detail_meta_excel(
        meta_path,
        [
            "H36.17.02.2006.0001-5.0000001",
            "H36.17.02.2006.0001-5.0000002",
            "H36.17.02.2006.0001-5.0000003",
        ],
    )

    hoso_path = str(tmp_path / "hoso.xlsx")
    _make_hoso_excel(
        hoso_path,
        [
            [
                "H36.17.02.2006.0001-5",
                "Hồ sơ ông Lê Đoan",
                None, None, None,
                "10/10/1982", "4/4/2006",  # thiếu số 0 -> reconcile tự sửa
                None, None, "08", None,
                None, None, None, None, None, None, None,
            ],
            [
                "H36.17.02.2022.0003-5",
                "Hồ sơ ông Đặng Thế Quyền",
                "02", None, None,
                "12/05/2025", "18/04/2022",  # ngày bắt đầu > kết thúc -> lỗi
                None, None, "09", None,
                None, None, None, None, None, None, None,
            ],
        ],
        include_pdf_col=False,  # Kiểm tra tự chèn cột File PDF
    )

    wb = openpyxl.load_workbook(hoso_path)
    ws = wb.active
    added_col = ensure_pdf_column(ws)
    assert added_col == "S"
    cols = find_dossier_columns(ws)
    assert cols.pdf_col == 19

    defaults = BatchDefaults(
        maintenance="01",
        mode="01",
        languages=["01", "02"],
        physical_format="01",
        confidence_level="02",
        risk_recovery="1",
        risk_recovery_status="01",
        overwrite_existing=False,
    )
    res = auto_fill_hoso(ws, str(pdf_dir), meta_path, defaults)
    assert res.total_dossiers == 2
    assert res.pdf_linked == 1
    assert len(res.pdf_not_found) == 1
    assert res.pages_filled == 1
    assert res.docs_filled == 1
    assert len(res.page_conversions) == 1

    # Kiểm tra dòng 3 (H36.17.02.2006.0001-5)
    assert ws.cell(3, cols.maintenance_col).value == "01"
    assert ws.cell(3, cols.mode_col).value == "01"
    assert ws.cell(3, cols.language_col).value == "01, 02"
    assert ws.cell(3, cols.total_doc_col).value == 3
    assert ws.cell(3, cols.page_col).value == "04"  # 2 A4 + 1 A3 = 4 A4
    assert ws.cell(3, cols.physical_col).value == "01"
    assert ws.cell(3, cols.confidence_col).value == "02"
    assert ws.cell(3, cols.risk_recovery_col).value == "1"
    assert ws.cell(3, cols.risk_status_col).value == "01"
    assert hyperlink_path(ws.cell(3, cols.pdf_col), hoso_path).endswith(
        "H36.17.02.2006.0001-5.pdf"
    )

    # Kiểm tra dòng 4: overwrite=False nên cột C vẫn giữ '02'
    assert ws.cell(4, cols.maintenance_col).value == "02"

    wb.save(hoso_path)

    # Chạy đối soát
    wb2 = openpyxl.load_workbook(hoso_path)
    ws2 = wb2.active
    rec, *_rest = run_reconcile(
        ws2,
        check_cols=[1, 2, 3, 4, 5, 6, 7, 9, 11, 12, 14, 16, 19],
        excel_path=hoso_path,
        pdf_folder=str(pdf_dir),
        meta_excel_path=meta_path,
    )
    assert rec.dates_fixed == 1
    assert ws2.cell(3, cols.end_date_col).value == "04/04/2006"
    assert rec.by_row[3].ok is True
    assert rec.by_row[4].ok is False
    assert any("Thiếu file PDF tổng" in e for e in rec.by_row[4].errors)
    assert any("bắt đầu lớn hơn" in e for e in rec.by_row[4].errors)
    assert len(rec.orphan_pdfs) == 1

    # Kiểm tra báo cáo lỗi ghi rõ dòng, mã hồ sơ, file và nội dung lỗi
    report = format_reconcile_report(
        rec,
        {1: "Mã hồ sơ", 19: "File PDF"},
        excel_path=hoso_path,
        pdf_folder=str(pdf_dir),
    )
    assert "Dòng 4 | Mã hồ sơ: H36.17.02.2022.0003-5" in report
    assert "Thiếu file PDF tổng" in report
    assert "H36.17.02.2099.9999-5.pdf" in report


def test_gui_smoke(tmp_path):
    hoso_path = str(tmp_path / "gui_hoso.xlsx")
    _make_hoso_excel(
        hoso_path,
        [
            [
                "H36.17.02.2006.0001-5",
                "Hồ sơ test GUI",
                "01", "01", "01",
                "10/10/1982", "04/04/2006",
                None, 2, "04", "04",
                "01", None, "02", None, "1", "", None, None,
            ]
        ],
    )
    root = tk.Tk()
    root.withdraw()
    try:
        app = HoSoApp(root)
        app.reconcile.load_excel(hoso_path)
        app.reconcile.run_check(show_dialog=False)
        # Dòng 3 đang có P=1 mà Q rỗng -> phải báo lỗi và hiện banner lỗi trên form phải
        assert app.reconcile.result.by_row[3].ok is False
        assert "Tình trạng dự phòng" in app.reconcile.row_error_var.get()
        # Sửa Q trên form sang '01 - Đã dự phòng'
        q_col = app.reconcile.cols.risk_status_col
        app.reconcile.field_vars[q_col].set("01 - Đã dự phòng")
        app.reconcile._on_field_changed(q_col)
        assert app.reconcile.session.ws.cell(3, q_col).value == "01"
        assert app.reconcile.has_changes is True
    finally:
        root.destroy()


def test_reconcile_preview_resolves_broken_drive_link_from_subfolder(tmp_path):
    """Link cũ trỏ ổ đĩa không tồn tại (vd Z:\\...) vẫn tự mở PDF từ thư mục con sau khi chọn thư mục PDF."""
    pdf_root = tmp_path / "HDKC_OCR"
    actual_pdf = str(pdf_root / "001" / "H36.17.02.1996.0001-2.pdf")
    _make_pdf(actual_pdf, [A4_SIZE, A4_SIZE])

    hoso_path = str(tmp_path / "broken_link.xlsx")
    _make_hoso_excel(
        hoso_path,
        [
            [
                "H36.17.02.1996.0001-2",
                "Hồ sơ link ổ cũ",
                "01", "01", "01",
                "23/11/1984", "13/05/1996",
                None, 4, "06", "02",
                "01", None, "02", None, "0", "", None, "H36.17.02.1996.0001-2.pdf",
            ]
        ],
    )
    # Gán hyperlink hỏng trỏ ổ không tồn tại
    wb = openpyxl.load_workbook(hoso_path)
    ws = wb.active
    from openpyxl.worksheet.hyperlink import Hyperlink
    ws.cell(3, 19).hyperlink = Hyperlink(ref="S3", target=r"Z:\NON_EXISTENT\001\H36.17.02.1996.0001-2.pdf")
    wb.save(hoso_path)

    root = tk.Tk()
    root.withdraw()
    try:
        app = HoSoApp(root)
        app.reconcile.load_excel(hoso_path)
        assert app.reconcile._preview_path is None
        # Chọn thư mục PDF -> tự quét thư mục con 001 và mở xem trước ngay cả trước khi bấm Đối soát
        app.reconcile.set_pdf_folder(str(pdf_root))
        assert app.reconcile._preview_path == actual_pdf
        assert app.reconcile.preview.doc is not None
        # Bấm Đối soát -> tự động sửa luôn link hỏng trong Excel
        app.reconcile.run_check(show_dialog=False)
        assert app.reconcile.result.relinked_count == 1
        assert hyperlink_path(app.reconcile.session.ws.cell(3, 19), hoso_path) == os.path.normpath(actual_pdf)
    finally:
        root.destroy()


def test_excel_view_tab_sync_search_and_blank_filter(tmp_path):
    hoso_path = str(tmp_path / "view_test.xlsx")
    _make_hoso_excel(
        hoso_path,
        [
            [
                "H36.17.02.2006.0001-5", "Hồ sơ ông Lê Đoan",
                "01", "01", "01", "10/10/1982", "04/04/2006",
                None, 3, "08", "08", "01", None, "02", None, "0", "", None, "",
            ],
            [
                "H36.17.02.2022.0003-5", "Hồ sơ ông Đặng Thế Quyền",
                "01", "01", "01", "12/05/1972", "18/04/2022",
                None, None, "09", "", "01", None, "02", None, "0", "", None, "",
            ],
        ],
    )
    root = tk.Tk()
    root.withdraw()
    try:
        app = HoSoApp(root)
        # Nạp ở tab Đối soát -> mở tab Xem Excel tự đồng bộ luôn
        app.reconcile.load_excel(hoso_path)
        app.excel_view.on_tab_activated(preferred_work="reconcile")
        assert app.excel_view.source_mode == "reconcile"
        # Có 3 dòng cache (dòng 2 đánh số + dòng 3 + dòng 4)
        assert len(app.excel_view.tree.get_children()) == 3

        # Tìm kiếm 'Lê Đoan' -> chỉ còn dòng 3
        app.excel_view.search_var.set("Lê Đoan")
        app.excel_view._apply_filter()
        assert list(app.excel_view.tree.get_children()) == ["3"]

        # Xóa tìm kiếm, lọc chỉ dòng trống ở cột K - Số lượng trang -> chỉ còn dòng 4
        app.excel_view._clear_filters()
        app.excel_view.filter_col_var.set("K - Số lượng trang")
        app.excel_view.only_blank_var.set(True)
        app.excel_view._apply_filter()
        assert list(app.excel_view.tree.get_children()) == ["4"]

        # Mở file độc lập trực tiếp (read_only=True)
        app.excel_view.load_file(hoso_path)
        assert app.excel_view.source_mode == "standalone"
    finally:
        root.destroy()


def test_excel_view_pagination_large_sheet(tmp_path):
    """Kiểm tra phân trang 100 dòng/trang với 250 hồ sơ (3 trang) và tìm kiếm siêu nhanh."""
    rows = [
        [
            f"H36.17.02.2006.{i:04d}-5",
            f"Hồ sơ trợ cấp liệt sỹ số {i}",
            "01", "01", "01", "01/01/1980", "01/01/2006",
            None, 4, "08", "08", "01", None, "02", None, "0", "", None, "",
        ]
        for i in range(1, 251)
    ]
    hoso_path = str(tmp_path / "large_250.xlsx")
    _make_hoso_excel(hoso_path, rows)

    root = tk.Tk()
    root.withdraw()
    try:
        app = HoSoApp(root)
        app.excel_view.load_file(hoso_path)
        # 251 dòng (gồm dòng 2 đánh số) -> 3 trang với 100 dòng/trang
        assert app.excel_view._total_pages == 3
        assert len(app.excel_view.tree.get_children()) == 100

        app.excel_view._go_page(3)
        assert app.excel_view._current_page == 3
        assert len(app.excel_view.tree.get_children()) == 51

        # Tìm mã cụ thể ở trang 3 -> tự nhảy về trang 1 với đúng 1 dòng
        app.excel_view.search_var.set("0245-5")
        app.excel_view._apply_filter()
        assert app.excel_view._current_page == 1
        assert len(app.excel_view.tree.get_children()) == 1
    finally:
        root.destroy()
