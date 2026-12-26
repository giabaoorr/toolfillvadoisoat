"""Quét thư mục PDF (gồm thư mục con) để lập chỉ mục file PDF tổng và file PDF con."""

from __future__ import annotations

import os
import unicodedata


def make_key(name: str) -> str:
    """Khóa tra cứu: NFC, bỏ khoảng trắng đầu/cuối, không phân biệt hoa thường."""
    return unicodedata.normalize("NFC", name).strip().lower()


def split_child_stem(stem: str) -> tuple[str | None, str | None]:
    """Tách '<mã hồ sơ>.<số thứ tự>' (vd 'H36.17.02.1996.0001-2.0000001').

    Trả về (mã_hồ_sơ, số_thứ_tự) nếu phần sau dấu chấm cuối là chuỗi chữ số
    và phần trước vẫn có dấu '-' hoặc dấu '.' (nhận diện mã hồ sơ).
    Nếu là file PDF tổng (vd 'H36.17.02.1996.0001-2'), trả về (None, None).
    """
    text = stem.strip()
    if "." not in text:
        return None, None
    prefix, seq = text.rsplit(".", 1)
    if prefix and seq.isdigit() and len(seq) >= 5:
        return prefix, seq
    return None, None


def build_pdf_index(folder: str) -> tuple[dict[str, str], dict[str, list[str]]]:
    """Quét thư mục (gồm cả thư mục con) lấy tất cả file .pdf.

    Trả về (index, duplicates):
      - index: {khóa tên file không đuôi: đường dẫn đầy đủ} (lấy file gặp đầu tiên)
      - duplicates: {khóa tên file: [các đường dẫn]} cho tên bị trùng
    """
    index: dict[str, str] = {}
    duplicates: dict[str, list[str]] = {}
    for root, _dirs, files in os.walk(folder):
        files.sort()
        for filename in files:
            stem, ext = os.path.splitext(filename)
            if ext.lower() != ".pdf":
                continue
            key = make_key(stem)
            full_path = os.path.join(root, filename)
            if key in index:
                duplicates.setdefault(key, [index[key]]).append(full_path)
            else:
                index[key] = full_path
    return index, duplicates


def filter_dossier_pdfs(
    all_index: dict[str, str],
) -> tuple[dict[str, str], dict[str, list[str]]]:
    """Tách từ bảng chỉ mục PDF tổng thể ra:
      - dossier_pdfs: {key: path} cho file PDF tổng (không phải file con .0000001)
      - children_by_dossier: {dossier_key: [child_paths]} cho các file PDF tài liệu con
    """
    dossier_pdfs: dict[str, str] = {}
    children_by_dossier: dict[str, list[str]] = {}
    for key, path in all_index.items():
        stem = os.path.splitext(os.path.basename(path))[0]
        parent_code, _seq = split_child_stem(stem)
        if parent_code is not None:
            children_by_dossier.setdefault(make_key(parent_code), []).append(path)
        else:
            dossier_pdfs[key] = path
    return dossier_pdfs, children_by_dossier
