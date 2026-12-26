"""Đọc / ghi cấu hình (settings.json) cạnh file chạy."""

from __future__ import annotations

import json
import os

from app_paths import app_dir

# Mặc định tích sẵn các cột bắt buộc chính của mẫu Excel cấp Hồ sơ:
# A: Mã hồ sơ, B: Tiêu đề, C: Thời hạn lưu trữ, D: Chế độ sử dụng, E: Ngôn ngữ,
# F: Thời gian bắt đầu, G: Thời gian kết thúc, I: Tổng số tài liệu,
# K: Số lượng trang, L: Tình trạng vật lý, N: Mức độ tin cậy, P: Chế độ dự phòng, S: File PDF
DEFAULT_COLUMNS: list[str] = [
    "A", "B", "C", "D", "E", "F", "G", "I", "K", "L", "N", "P", "S"
]
DEFAULTS_VERSION = 1


def settings_path() -> str:
    override = os.environ.get("HOSOTOOL_SETTINGS")
    if override:
        return override
    return os.path.join(app_dir(), "settings.json")


def load_settings() -> dict:
    path = settings_path()
    try:
        with open(path, "r", encoding="utf-8") as f:
            saved = json.load(f)
        if isinstance(saved, dict) and saved.get("defaults_version") == DEFAULTS_VERSION:
            cols = saved.get("check_columns")
            if isinstance(cols, list):
                return saved
    except (OSError, ValueError):
        pass
    return {
        "defaults_version": DEFAULTS_VERSION,
        "check_columns": list(DEFAULT_COLUMNS),
    }


def save_settings(settings: dict) -> None:
    data = dict(settings)
    data["defaults_version"] = DEFAULTS_VERSION
    path = settings_path()
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except OSError:
        pass
