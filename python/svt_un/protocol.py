"""JSON-Lines streaming protocol, 10 standardized message codes, and Vietnamese text normalization."""

from __future__ import annotations

import datetime as _dt
import json
import os
import re
import sys
import unicodedata
from typing import Any


class CancelledError(Exception):
    """Raised when the user requests safe cancellation via cancel-flag file."""


MESSAGE_SPECS: list[dict[str, str]] = [
    {
        "code": "ERR-SCHEMA-01",
        "severity": "ERROR",
        "trigger": "UN đích thiếu Subtype/Domain/Tiers",
        "behavior": "Khóa COMMIT, chỉ cho DRY-RUN",
        "fix": "Đồng bộ Subtype/Domain/Tiers qua Asset Package hoặc un_schema_tool trước khi nạp.",
    },
    {
        "code": "ERR-KEY-04",
        "severity": "ERROR",
        "trigger": "Trống hoặc trùng PMIS_ID / ASSETID",
        "behavior": "Cách ly sang Rejected_Rows.xlsx",
        "fix": "Bổ sung hoặc khử trùng khóa gốc trong file PMIS trước khi nạp lại.",
    },
    {
        "code": "ERR-GEO-01",
        "severity": "ERROR",
        "trigger": "Tọa độ ngoài biên ServiceTerritory",
        "behavior": "Chặn nạp, hiện nút Zoom kiểm tra",
        "fix": "Kiểm tra lại tỉnh/vùng dữ liệu hoặc mở rộng ServiceTerritory đúng phạm vi.",
    },
    {
        "code": "ERR-DOM-02",
        "severity": "ERROR",
        "trigger": "Giá trị không khớp Domain Mapping",
        "behavior": "Từ chối dòng, ghi rõ giá trị sai",
        "fix": "Bổ sung quy tắc chuyển đổi trong sheet _Domain_Mapping của Contract.xlsx.",
    },
    {
        "code": "ERR-TOPO-01",
        "severity": "ERROR",
        "trigger": "ValidateNetworkTopology báo Dirty/Rule",
        "behavior": "Liệt kê trong Verifier kèm nút Zoom",
        "fix": "Zoom tới từng Dirty Area, hiệu chỉnh hình học/Terminal rồi Validate lại.",
    },
    {
        "code": "WARN-GEO-03",
        "severity": "WARN",
        "trigger": "Cặp số đảo Lat/Lon theo miền Việt Nam",
        "behavior": "Tự hoán đổi + ghi nhật ký",
        "fix": "Kiểm chứng lại trên bản đồ sau khi hoán đổi.",
    },
    {
        "code": "WARN-JOIN-01",
        "severity": "WARN",
        "trigger": "Thiết bị thiếu X/Y gốc",
        "behavior": "Tự Join tọa độ từ bảng Cột qua MA_VITRI",
        "fix": "Kiểm tra tỷ lệ Join thành công và rà soát các thiết bị mồ côi.",
    },
    {
        "code": "WARN-SNAP-02",
        "severity": "WARN",
        "trigger": "Lệch 0.01m–0.50m so với đầu dây",
        "behavior": "Tự bắt dính trong ngưỡng + ghi log",
        "fix": "Xác nhận vị trí đầu dây sau khi snap không làm biến dạng hình học.",
    },
    {
        "code": "WARN-DOM-03",
        "severity": "WARN",
        "trigger": "Cột tùy chọn bị NULL",
        "behavior": "Giữ NULL, không dừng phiên nạp",
        "fix": "Bổ sung thông tin nếu có yêu cầu kiểm kê đầy đủ.",
    },
    {
        "code": "PASS-LOAD-01",
        "severity": "PASS",
        "trigger": "Phương trình đối soát khớp 100%",
        "behavior": "Xuất báo cáo HTML/Excel nghiệm thu",
        "fix": "Không cần xử lý thêm.",
    },
]

_WS_RE = re.compile(r"\s+")
_PUNCT_RE = re.compile(r"[^\w\s]+", re.UNICODE)


def _now_ts() -> str:
    return _dt.datetime.now().strftime("%H:%M:%S")


def _emit(obj: dict[str, Any]) -> None:
    line = json.dumps(obj, ensure_ascii=False, default=str)
    sys.stdout.write(line + "\n")
    sys.stdout.flush()


def emit_progress(pct: float, stage: str, detail: str = "") -> None:
    _emit(
        {
            "type": "progress",
            "ts": _now_ts(),
            "pct": max(0.0, min(100.0, float(pct))),
            "stage": stage,
            "detail": detail,
        }
    )


def emit_log(
    level: str,
    code: str,
    stage: str,
    message: str,
    zoom: list[float] | tuple[float, ...] | None = None,
) -> None:
    payload: dict[str, Any] = {
        "type": "log",
        "ts": _now_ts(),
        "level": level.upper(),
        "code": code,
        "stage": stage,
        "message": message,
    }
    if zoom and len(zoom) in (2, 4):
        payload["zoom"] = [round(float(x), 7) for x in zoom]
    _emit(payload)


def emit_result(data: dict[str, Any]) -> None:
    _emit({"type": "result", "ts": _now_ts(), "data": data})


def emit_error(code: str, message: str, detail: str = "") -> None:
    _emit(
        {
            "type": "error",
            "ts": _now_ts(),
            "code": code,
            "message": message,
            "detail": detail,
        }
    )


def check_cancelled(cancel_file: str | None) -> None:
    if cancel_file and os.path.exists(cancel_file):
        raise CancelledError("Người dùng đã yêu cầu hủy an toàn.")


def strip_accents(text: str) -> str:
    if text is None:
        return ""
    s = unicodedata.normalize("NFD", str(text))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D")
    return unicodedata.normalize("NFC", s)


def norm_key(text: Any) -> str:
    if text is None:
        return ""
    s = strip_accents(str(text)).lower()
    s = _PUNCT_RE.sub(" ", s)
    return _WS_RE.sub(" ", s).strip()


def clean_scalar_str(val: Any) -> str:
    """Format IDs/codes cleanly: turn whole floats like 215.0 into '215'."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, float):
        if val != val:  # NaN
            return ""
        if val.is_integer():
            return str(int(val))
        return f"{val:.10g}"
    if isinstance(val, (_dt.datetime, _dt.date)):
        return val.strftime("%Y-%m-%d")
    return unicodedata.normalize("NFC", str(val)).strip()


def haversine_m(lon1: float, lat1: float, lon2: float, lat2: float) -> float:
    import math

    r = 6371000.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2.0) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2.0) ** 2
    return 2.0 * r * math.atan2(math.sqrt(a), math.sqrt(max(0.0, 1.0 - a)))
