"""Đọc file Excel metadata chi tiết (cấp tài liệu) để đếm Tổng số tài liệu của từng hồ sơ.

Ví dụ: trong file meta chi tiết có các dòng mã lưu trữ:
  H36.17.02.1996.0001-2.0000001
  H36.17.02.1996.0001-2.0000002
  ...
  H36.17.02.1996.0001-2.000000n
=> Tổng số tài liệu của hồ sơ H36.17.02.1996.0001-2 là n.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import openpyxl

from catalog import is_blank, normalize_text
from pdf_finder import make_key

MAX_HEADER_SEARCH_ROWS = 10
HEADER_MA_LUU_TRU = "mã lưu trữ của tài liệu"
HEADER_MA_DINH_DANH = "mã định danh tài liệu"
HEADER_MA_HO_SO = "mã hồ sơ"


@dataclass
class MetaDocSummary:
    counts: dict[str, int] = field(default_factory=dict)
    total_rows: int = 0
    dossier_count: int = 0
    duplicate_codes: dict[str, list[int]] = field(default_factory=dict)


def _split_doc_code(ma: str) -> tuple[str | None, str | None]:
    """Tách '<mã hồ sơ>.<số thứ tự>' (vd '001.00000001' hoặc 'H36.17.02.1996.0001-2.0000001')."""
    text = ma.strip()
    if "." not in text:
        return None, None
    prefix, seq = text.rsplit(".", 1)
    if prefix and seq.isdigit():
        return prefix, seq
    return None, None


def count_docs_from_meta_excel(path: str) -> MetaDocSummary:
    """Đọc file Excel metadata chi tiết (read_only) và đếm số tài liệu theo từng mã hồ sơ."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        header_row = None
        ma_col = None
        id_col = None

        for r_idx, row in enumerate(
            ws.iter_rows(min_row=1, max_row=MAX_HEADER_SEARCH_ROWS, values_only=True),
            start=1,
        ):
            found_ma = None
            found_id = None
            for c_idx, val in enumerate(row):
                h = normalize_text(val)
                if h == HEADER_MA_LUU_TRU:
                    found_ma = c_idx
                elif h in (HEADER_MA_DINH_DANH, HEADER_MA_HO_SO):
                    found_id = c_idx
            if found_ma is not None or found_id is not None:
                header_row = r_idx
                ma_col = found_ma
                id_col = found_id
                break

        if header_row is None:
            raise ValueError(
                f"Không tìm thấy cột 'Mã lưu trữ của tài liệu' hoặc 'Mã định danh tài liệu' "
                f"trong {MAX_HEADER_SEARCH_ROWS} dòng đầu của sheet '{ws.title}'."
            )

        counts: dict[str, int] = {}
        seen_ma: dict[str, list[int]] = {}
        total_rows = 0

        for r_idx, row in enumerate(
            ws.iter_rows(min_row=header_row + 1, values_only=True),
            start=header_row + 1,
        ):
            raw_ma = row[ma_col] if (ma_col is not None and ma_col < len(row)) else None
            raw_id = row[id_col] if (id_col is not None and id_col < len(row)) else None

            ma_str = "" if is_blank(raw_ma) else str(raw_ma).strip()
            id_str = "" if is_blank(raw_id) else str(raw_id).strip()

            # Bỏ qua dòng trống hoặc dòng đánh số cột (chỉ gồm chữ số)
            if not ma_str and not id_str:
                continue
            if (not ma_str or ma_str.isdigit()) and (not id_str or id_str.isdigit()):
                continue

            dossier_code = ""
            if ma_str:
                prefix, _seq = _split_doc_code(ma_str)
                dossier_code = prefix or id_str
                ma_key = make_key(ma_str)
                seen_ma.setdefault(ma_key, []).append(r_idx)
            elif id_str:
                dossier_code = id_str

            if not dossier_code:
                continue

            d_key = make_key(dossier_code)
            counts[d_key] = counts.get(d_key, 0) + 1
            total_rows += 1

        duplicates = {k: rows for k, rows in seen_ma.items() if len(rows) > 1}
        return MetaDocSummary(
            counts=counts,
            total_rows=total_rows,
            dossier_count=len(counts),
            duplicate_codes=duplicates,
        )
    finally:
        wb.close()
