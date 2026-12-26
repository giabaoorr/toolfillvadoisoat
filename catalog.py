"""Danh mục chuẩn CSDL và kiểm tra hợp lệ cho mẫu Excel cấp Hồ sơ."""

from __future__ import annotations

from datetime import date, datetime
import re
import unicodedata


# Bảng mã danh mục theo tài liệu thiết kế CSDL (mục 3..17)
MAINTENANCE_OPTIONS: list[tuple[str, str]] = [
    ("01", "Vĩnh viễn"),
    ("02", "70 năm"),
    ("03", "50 năm"),
    ("04", "30 năm"),
    ("05", "20 năm"),
    ("06", "10 năm"),
    ("07", "Khác"),
]

MODE_OPTIONS: list[tuple[str, str]] = [
    ("01", "Công khai"),
    ("02", "Sử dụng có điều kiện"),
    ("03", "Mật"),
]

LANGUAGE_OPTIONS: list[tuple[str, str]] = [
    ("01", "Tiếng Việt"),
    ("02", "Tiếng Anh"),
    ("03", "Tiếng Pháp"),
    ("04", "Tiếng Nga"),
    ("05", "Tiếng Trung"),
    ("06", "Việt Anh"),
    ("07", "Việt Nga"),
    ("08", "Việt Pháp"),
    ("09", "Hán Nôm"),
    ("10", "Việt Trung"),
    ("11", "Khác"),
]

PHYSICAL_FORMAT_OPTIONS: list[tuple[str, str]] = [
    ("01", "Tốt"),
    ("02", "Bình thường"),
    ("03", "Hỏng"),
]

CONFIDENCE_LEVEL_OPTIONS: list[tuple[str, str]] = [
    ("01", "Gốc điện tử"),
    ("02", "Số hóa"),
    ("03", "Hỗn hợp (bản gốc điện tử, bản số hóa)"),
]

RISK_RECOVERY_OPTIONS: list[tuple[str, str]] = [
    ("1", "Có"),
    ("0", "Không"),
]

RISK_RECOVERY_STATUS_OPTIONS: list[tuple[str, str]] = [
    ("01", "Đã dự phòng"),
    ("02", "Chưa dự phòng"),
]

# Khóa chuẩn hóa tiêu đề cột -> danh sách mã hợp lệ (chọn đơn)
SINGLE_CATALOG_BY_HEADER: dict[str, list[tuple[str, str]]] = {
    "thời hạn lưu trữ": MAINTENANCE_OPTIONS,
    "chế độ sử dụng": MODE_OPTIONS,
    "tình trạng vật lý": PHYSICAL_FORMAT_OPTIONS,
    "mức độ tin cậy": CONFIDENCE_LEVEL_OPTIONS,
    "chế độ dự phòng": RISK_RECOVERY_OPTIONS,
    "tình trạng dự phòng": RISK_RECOVERY_STATUS_OPTIONS,
}

MULTI_LANGUAGE_HEADER = "ngôn ngữ"

DATE_RE = re.compile(r"^(?:(?:(\d{2})/)?(\d{2})/)?(\d{4})$")
LOOSE_DATE_RE = re.compile(r"^(?:(\d{1,2})/)?(\d{1,2})/(\d{4})$")


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFC", str(value)).strip().lower()
    return " ".join(text.split())


def is_blank(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    return False


def format_option_label(code: str, label: str) -> str:
    return f"{code} - {label}"


def extract_option_code(display: str) -> str:
    text = display.strip()
    if not text or text.startswith("—"):
        return ""
    if " - " in text:
        return text.split(" - ", 1)[0].strip()
    return text


def option_display_for_code(options: list[tuple[str, str]], code: str) -> str:
    clean = normalize_code(code, options)
    for opt_code, opt_label in options:
        if opt_code == clean:
            return format_option_label(opt_code, opt_label)
    return str(code).strip() if code is not None else ""


def normalize_code(value: object, options: list[tuple[str, str]]) -> str:
    """Chuẩn hóa mã nhập vào (vd số 1 -> '01' nếu danh mục 2 chữ số, giữ '0'/'1' cho boolean)."""
    if is_blank(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        raw = str(int(value))
    else:
        raw = str(value).strip()
    valid_codes = {c for c, _ in options}
    if raw in valid_codes:
        return raw
    if raw.isdigit() and len(raw) == 1 and f"0{raw}" in valid_codes:
        return f"0{raw}"
    return raw


def parse_languages(value: object) -> list[str]:
    """Tách chuỗi ngôn ngữ (vd '01, 02' hoặc '01;02') thành danh sách mã chuẩn."""
    if is_blank(value):
        return []
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value.is_integer():
            raw = str(int(value))
        else:
            raw = str(value)
    else:
        raw = str(value)
    parts = [p.strip() for p in re.split(r"[,;]+", raw) if p.strip()]
    result: list[str] = []
    for p in parts:
        result.append(normalize_code(p, LANGUAGE_OPTIONS))
    return result


def format_languages(codes: list[str]) -> str:
    """Nối danh sách mã ngôn ngữ bằng dấu phẩy + khoảng trắng, bỏ trùng, giữ thứ tự danh mục."""
    order = {code: idx for idx, (code, _) in enumerate(LANGUAGE_OPTIONS)}
    seen: set[str] = set()
    cleaned: list[str] = []
    for c in codes:
        norm = normalize_code(c, LANGUAGE_OPTIONS)
        if norm and norm not in seen:
            seen.add(norm)
            cleaned.append(norm)
    cleaned.sort(key=lambda x: order.get(x, 999))
    return ", ".join(cleaned)


def validate_single_catalog(
    header_norm: str, value: object
) -> str | None:
    """Trả về thông báo lỗi nếu giá trị không nằm trong danh mục; None nếu trống hoặc hợp lệ."""
    if is_blank(value):
        return None
    options = SINGLE_CATALOG_BY_HEADER.get(header_norm)
    if not options:
        return None
    valid_codes = [c for c, _ in options]
    raw = str(int(value)) if isinstance(value, float) and value.is_integer() else str(value).strip()
    if raw not in valid_codes:
        return f"Giá trị '{raw}' không hợp lệ (chỉ nhận {', '.join(valid_codes)})"
    return None


def validate_languages(value: object) -> str | None:
    """Kiểm tra cột Ngôn ngữ (01..11, phân cách bằng ', ')."""
    if is_blank(value):
        return None
    raw = str(int(value)) if isinstance(value, float) and value.is_integer() else str(value).strip()
    valid_codes = {c for c, _ in LANGUAGE_OPTIONS}
    parts = [p.strip() for p in raw.split(",")]
    if any(p == "" for p in parts):
        return f"Định dạng ngôn ngữ '{raw}' có dấu phẩy thừa"
    seen: set[str] = set()
    for p in parts:
        if p not in valid_codes:
            return f"Mã ngôn ngữ '{p}' không hợp lệ (chỉ nhận 01..11, cách nhau bằng ', ')"
        if p in seen:
            return f"Trùng mã ngôn ngữ '{p}'"
        seen.add(p)
    return None


def validate_risk_recovery_pair(
    risk_recovery_val: object, risk_status_val: object
) -> str | None:
    """Nếu Chế độ dự phòng = 1 (Có) thì bắt buộc nhập Tình trạng dự phòng (01/02)."""
    rr = normalize_code(risk_recovery_val, RISK_RECOVERY_OPTIONS)
    if rr == "1" and is_blank(risk_status_val):
        return "Chế độ dự phòng = 1 (Có) bắt buộc nhập Tình trạng dự phòng (01/02)"
    return None


def fixed_date(value: object) -> str | None:
    """Chuẩn hóa ô ngày Excel hoặc ngày thiếu số 0 về chuỗi DD/MM/YYYY hoặc MM/YYYY."""
    if is_blank(value):
        return None
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    text = str(value).strip()
    if DATE_RE.match(text):
        return None
    m = LOOSE_DATE_RE.match(text)
    if not m:
        return None
    g1, g2, g3 = m.groups()
    year = int(g3)
    if g1 is not None:
        day, month = int(g1), int(g2)
        try:
            date(year, month, day)
        except ValueError:
            return None
        return f"{day:02d}/{month:02d}/{year:04d}"
    month = int(g2)
    if 1 <= month <= 12:
        return f"{month:02d}/{year:04d}"
    return None


def date_error(value: object) -> str | None:
    """None nếu ô trống hoặc đúng DD/MM/YYYY, MM/YYYY, YYYY hợp lệ; ngược lại trả mô tả lỗi."""
    if is_blank(value):
        return None
    if isinstance(value, (datetime, date)):
        return "ô kiểu ngày Excel, cần định dạng chữ DD/MM/YYYY"
    text = str(value).strip()
    m = DATE_RE.match(text)
    if not m:
        return f"'{text}' sai định dạng (DD/MM/YYYY, MM/YYYY hoặc YYYY)"
    day_s, month_s, year_s = m.groups()
    year = int(year_s)
    if year < 1800 or year > 2100:
        return f"năm '{year_s}' không hợp lệ"
    if month_s is not None:
        month = int(month_s)
        if not (1 <= month <= 12):
            return f"tháng '{month_s}' không có thật"
        if day_s is not None:
            day = int(day_s)
            try:
                date(year, month, day)
            except ValueError:
                return f"ngày '{text}' không có thật"
    return None


def parse_comparable_date(value: object, *, as_end: bool = False) -> date | None:
    """Chuyển ngày hợp lệ thành date để so sánh thời gian bắt đầu <= kết thúc."""
    if is_blank(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    m = DATE_RE.match(text)
    if not m:
        return None
    day_s, month_s, year_s = m.groups()
    year = int(year_s)
    if month_s is None:
        return date(year, 12, 31) if as_end else date(year, 1, 1)
    month = int(month_s)
    if not (1 <= month <= 12):
        return None
    if day_s is None:
        if as_end:
            next_month = date(year + 1, 1, 1) if month == 12 else date(year, month + 1, 1)
            return date.fromordinal(next_month.toordinal() - 1)
        return date(year, month, 1)
    try:
        return date(year, month, int(day_s))
    except ValueError:
        return None


def to_display(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)
