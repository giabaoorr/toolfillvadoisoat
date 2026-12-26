"""Đếm số trang PDF và tự động quy đổi theo khổ giấy về chuẩn A4.

Quy tắc quy đổi:
  - Nhóm A5 (< 0.90 × diện tích A4 — gồm: nhỏ hơn A5, đúng A5, và lớn hơn A5 nhưng nhỏ hơn A4):
      2 trang = 1 trang A4 (mỗi trang = 0.5 A4)
  - Nhóm A4 (0.90 .. 1.45 × diện tích A4 — chuẩn A4 ± dung sai scan, Letter...):
      1 trang = 1 trang A4
  - Nhóm A3 (1.45 .. 2.85 × diện tích A4):
      1 trang A3 = 2 trang A4
  - Khổ lớn hơn A3 (A2, A1, A0...): làm tròn theo tỉ lệ diện tích so với A4 (A2 = 4, A1 = 8...)
  - Nếu tổng quy đổi lẻ 0.5 (vd 1 trang A5 = 0.5 A4, 3 trang A5 = 1.5 A4):
      làm tròn lên thành số nguyên trang A4 (math.ceil, tối thiểu 1 nếu có trang).
"""

from __future__ import annotations

from dataclasses import dataclass
import math
import pymupdf

# Diện tích chuẩn A4 tính theo PDF point (1 mm = 72 / 25.4 pt)
# A4: 210 x 297 mm = 595.276 x 841.890 pt => 501,156.9 pt^2
A4_AREA_PT2: float = (210.0 * 72.0 / 25.4) * (297.0 * 72.0 / 25.4)

# Ngưỡng tỉ lệ diện tích so với A4:
# - Dưới 0.90 × A4 (gồm <= A5 và khoảng A5 < tờ < A4 như B5, chừa ~10% dung sai cắt viền A4) -> A5 (0.5 A4)
# - Từ 0.90 đến 1.45 × A4 (A4 ± dung sai scan, Letter...) -> A4 (1.0 A4)
# - Từ 1.45 đến 2.85 × A4 -> A3 (2.0 A4)
THRESHOLD_A5_MAX: float = 0.90
THRESHOLD_A4_MAX: float = 1.45
THRESHOLD_A3_MAX: float = 2.85


@dataclass(frozen=True)
class PageCountInfo:
    raw_pages: int
    a5_count: int
    a4_count: int
    a3_count: int
    other_count: int
    other_a4_units: float
    a4_units_exact: float
    a4_pages: int

    def breakdown_text(self) -> str:
        parts: list[str] = []
        if self.a4_count:
            parts.append(f"{self.a4_count} A4")
        if self.a3_count:
            parts.append(f"{self.a3_count} A3")
        if self.a5_count:
            parts.append(f"{self.a5_count} A5")
        if self.other_count:
            parts.append(f"{self.other_count} khổ lớn")
        detail = ", ".join(parts) if parts else "0 trang"
        return f"{self.raw_pages} trang gốc → {self.a4_pages} trang A4 ({detail})"


def classify_page_size(width_pt: float, height_pt: float) -> tuple[str, float]:
    """Phân loại khổ trang từ kích thước (pt) và trả về (tên_khổ, hệ_số_A4)."""
    area = abs(width_pt) * abs(height_pt)
    if area <= 0:
        return ("A4", 1.0)
    ratio = area / A4_AREA_PT2
    if ratio < THRESHOLD_A5_MAX:
        return ("A5", 0.5)
    if ratio <= THRESHOLD_A4_MAX:
        return ("A4", 1.0)
    if ratio <= THRESHOLD_A3_MAX:
        return ("A3", 2.0)
    # Khổ lớn hơn A3 (A2=4, A1=8, A0=16...)
    units = max(3.0, float(round(ratio)))
    return ("OTHER", units)


def count_pages_converted(path: str) -> PageCountInfo:
    """Mở file PDF, đếm và quy đổi số trang theo khổ giấy về A4.

    Ném ValueError nếu file có mật khẩu hoặc không đọc được.
    """
    with pymupdf.open(path) as doc:
        if doc.needs_pass:
            raise ValueError("file có mật khẩu")
        a5 = a4 = a3 = other = 0
        other_units = 0.0
        for page in doc:
            rect = page.rect
            kind, units = classify_page_size(rect.width, rect.height)
            if kind == "A5":
                a5 += 1
            elif kind == "A4":
                a4 += 1
            elif kind == "A3":
                a3 += 1
            else:
                other += 1
                other_units += units
        exact = a5 * 0.5 + a4 * 1.0 + a3 * 2.0 + other_units
        converted = int(math.ceil(exact - 1e-9)) if exact > 0 else 0
        return PageCountInfo(
            raw_pages=doc.page_count,
            a5_count=a5,
            a4_count=a4,
            a3_count=a3,
            other_count=other,
            other_a4_units=other_units,
            a4_units_exact=exact,
            a4_pages=converted,
        )


def format_pages(count: int) -> str:
    """Định dạng số trang dạng chuỗi tối thiểu 2 chữ số: 1 -> '01', 12 -> '12', 105 -> '105'."""
    return f"{count:02d}"
