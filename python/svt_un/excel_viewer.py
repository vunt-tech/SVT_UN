"""PMIS/Raw Excel (.xls & .xlsx) streaming reader with reset_dimensions, EVN-ICT footer/watermark accounting,
unformatted serial date fixing, NFC cleanup, auto-header detection, and Level-1 Zero-Leak row ledger."""

from __future__ import annotations

import datetime as _dt
import re
import unicodedata
import warnings
from pathlib import Path
from typing import Any, Iterator

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import xlrd

from .protocol import check_cancelled, clean_scalar_str, emit_log, emit_progress, norm_key

warnings.filterwarnings("ignore", message="Workbook contains no default style.*")

# 17 Common Core columns shared by CPC 22kV PMIS profile sheets
PMIS_COMMON_CORE_KEYS = {
    "stt",
    "ten thiet bi",
    "serial number",
    "ngay van hanh",
    "ma cmis",
    "ma fmis",
    "trang thai",
    "ma diem do",
    "hang san xuat",
    "nha cung cap",
    "nuoc san xuat",
    "so huu",
    "ngay lap dat",
    "ngay san xuat",
    "ngay chinh sua",
    "vi tri lap dat",
    "ma doi tuong",
}

# 25 Common Core columns shared by EVN-ICT PMIS Raw exports (SPC 22kV & NPT 500kV)
EVN_ICT_25_CORE_KEYS = {
    "ma thiet bi",
    "duong day tba",
    "ma thiet bi cha",
    "thiet bi cong trinh cha",
    "thiet bi cong trinh",
    "stt",
    "so che tao serial",
    "ngay van hanh",
    "ma cmis",
    "so tscd",
    "tinh trang van hanh",
    "ma lien ket khac",
    "hang san xuat",
    "nha cung cap",
    "nuoc san xuat",
    "so huu",
    "ngay lap dat",
    "nam san xuat",
    "ngay sua doi",
    "ghi chu",
    "don vi",
    "ma tim kiem cha",
    "ma tim kiem thiet bi",
    "nhom thuc hien cbm",
    "ma hieu",
}

HEADER_HINT_KEYS = (
    PMIS_COMMON_CORE_KEYS
    | EVN_ICT_25_CORE_KEYS
    | {
        "ma vi tri",
        "ma duong day",
        "ma duon day",
        "ma cot dien",
        "ma dviqly",
        "toa do x",
        "toa do y",
        "kinh do doi tuong",
        "vi do doi tuong",
        "ten doi tuong",
        "diem dau",
        "diem cuoi",
        "ten duong day",
        "cong suat",
        "loai tram",
        "hieu dien the",
        "x",
        "y",
        "field",
    }
)

SUMMARY_TOTAL_KEYS = {"tong cong", "tong", "cong", "total", "grand total"}
DATE_COL_EXACT_KEYS = {
    "ngay van hanh",
    "ngay lap dat",
    "ngay san xuat",
    "ngay chinh sua",
    "ngay sua doi",
    "ngay tach luoi",
    "ngay nhap",
    "installdate",
}

COMBINED_NUM_RE = re.compile(r"(-?\d+(?:[.,]\d+)?)\s*[,;\s]\s*(-?\d+(?:[.,]\d+)?)")
BASE64_SIG_RE = re.compile(r"^[A-Za-z0-9+/=]{24,}$")
ISO_DT_TRAILING_RE = re.compile(r"^(\d{4}-\d{2}-\d{2})[ T]00:00:00(?:\.0+)?$")
ISO_DT_FULL_RE = re.compile(r"^(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2}:\d{2})(?:\.\d+)?$")
_EXCEL_EPOCH = _dt.datetime(1899, 12, 30)


def _parse_float(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return None if val != val else float(val)
    s = str(val).strip()
    if not s:
        return None
    try:
        return float(s.replace(",", "."))
    except ValueError:
        return None


def _normalize_cell_text(val: Any) -> str:
    """Normalize NFC, collapse single-space pseudo-nulls, and trim ISO midnight timestamps."""
    s = clean_scalar_str(val)
    if not s:
        return ""
    m0 = ISO_DT_TRAILING_RE.match(s)
    if m0:
        return m0.group(1)
    m1 = ISO_DT_FULL_RE.match(s)
    if m1:
        return f"{m1.group(1)} {m1.group(2)}"
    return s


def _maybe_convert_serial_date(val_str: str, is_date_col: bool) -> str:
    if not is_date_col or not val_str:
        return val_str
    # Check YYYY-MM-DD / DD/MM/YYYY already formatted
    if "/" in val_str or "-" in val_str:
        return val_str
    fv = _parse_float(val_str)
    if fv is not None and 15000.0 <= fv <= 65000.0:
        try:
            dt = _EXCEL_EPOCH + _dt.timedelta(days=fv)
            return dt.strftime("%Y-%m-%d")
        except Exception:
            return val_str
    return val_str


def _is_date_header(header_name: str) -> bool:
    nk = norm_key(header_name)
    return nk in DATE_COL_EXACT_KEYS or nk.startswith("ngay ")


def parse_vn_coord_pair(
    x_raw: Any = None,
    y_raw: Any = None,
    combined_raw: Any = None,
) -> tuple[float, float, bool] | None:
    """Parse (lon, lat, swapped) supporting Vietnam lat/lon auto-swap (WARN-GEO-03)."""
    a = b = None
    if x_raw is not None and y_raw is not None:
        a = _parse_float(x_raw)
        b = _parse_float(y_raw)
    if (a is None or b is None) and combined_raw is not None:
        m = COMBINED_NUM_RE.search(str(combined_raw).strip())
        if m:
            a = _parse_float(m.group(1))
            b = _parse_float(m.group(2))
    if a is None or b is None or (a == 0.0 and b == 0.0):
        return None
    if 102.0 <= a <= 110.5 and 8.0 <= b <= 24.0:
        return (a, b, False)
    if 8.0 <= a <= 24.0 and 102.0 <= b <= 110.5:
        return (b, a, True)
    if -180.0 <= a <= 180.0 and -90.0 <= b <= 90.0:
        return (a, b, False)
    return None


GENERATED_WORKBOOK_PREFIXES = (
    "rejected_rows",
    "pmis_to_un_contract",
    "svt_un_report",
    "svt_schema_audit",
    "svt_sql_export",
    "svt_pmis_clean",
)


def _is_generated_workbook(path: Path) -> bool:
    stem = path.stem.lower()
    return stem.startswith(GENERATED_WORKBOOK_PREFIXES) or stem.endswith("_contract")


def discover_excel_files(
    inputs: list[str | Path],
    exclude_generated: bool = False,
) -> list[Path]:
    found: list[Path] = []
    seen: set[Path] = set()
    for raw in inputs:
        p = Path(raw)
        if not p.exists():
            continue
        if p.is_file() and p.suffix.lower() in (".xls", ".xlsx") and not p.name.startswith("~$"):
            rp = p.resolve()
            if rp not in seen:
                seen.add(rp)
                found.append(p)
        elif p.is_dir():
            for ext in ("*.xlsx", "*.xls"):
                for f in sorted(p.rglob(ext)):
                    if f.name.startswith("~$"):
                        continue
                    if exclude_generated and _is_generated_workbook(f):
                        continue
                    rp = f.resolve()
                    if rp not in seen:
                        seen.add(rp)
                        found.append(f)
    return found


def _xlrd_cell_value(wb: xlrd.Book, cell: xlrd.sheet.Cell) -> Any:
    ct = cell.ctype
    if ct in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if ct == xlrd.XL_CELL_DATE:
        try:
            dt = xlrd.xldate_as_datetime(cell.value, wb.datemode)
            return dt.strftime("%Y-%m-%d")
        except Exception:
            return _normalize_cell_text(cell.value)
    if ct == xlrd.XL_CELL_NUMBER:
        if isinstance(cell.value, float) and cell.value.is_integer():
            return int(cell.value)
        return cell.value
    if ct == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if ct == xlrd.XL_CELL_ERROR:
        return ""
    return _normalize_cell_text(cell.value)


def _trim_trailing_blank_cols(headers: list[str], sample_rows: list[tuple[Any, ...] | list[Any]]) -> tuple[list[str], int]:
    max_col = len(headers)
    while max_col > 0:
        if headers[max_col - 1].strip():
            break
        has_data = any(
            (max_col - 1) < len(r) and _normalize_cell_text(r[max_col - 1]) != ""
            for r in sample_rows[:50]
        )
        if has_data:
            break
        max_col -= 1
    return headers[:max_col], max_col


def detect_header_row(rows_2d: list[list[Any] | tuple[Any, ...]], max_scan: int = 15) -> int:
    """Return 1-based index of the most likely header row (skips admin title rows 1..5 in CPC .xls)."""
    if not rows_2d:
        return 1
    best_row = 1
    best_score = -1.0
    scan_n = min(len(rows_2d), max_scan)
    for ridx in range(scan_n):
        row = rows_2d[ridx]
        str_cells = [_normalize_cell_text(v) for v in row]
        non_empty = [s for s in str_cells if s != ""]
        if len(non_empty) < 2:
            continue
        numeric_cnt = sum(1 for s in non_empty if _parse_float(s) is not None)
        if numeric_cnt > len(non_empty) * 0.5:
            continue
        keys = [norm_key(s) for s in non_empty]
        hint_hits = sum(1 for k in keys if k in HEADER_HINT_KEYS)
        unique_ratio = len(set(keys)) / max(1, len(keys))
        score = hint_hits * 8.0 + len(non_empty) * 1.2 + unique_ratio * 3.0
        if len(non_empty) <= 3:
            score -= 6.0
        if score > best_score:
            best_score = score
            best_row = ridx + 1
    return best_row


def _dedupe_headers(raw_headers: list[str]) -> list[str]:
    out: list[str] = []
    seen: dict[str, int] = {}
    for idx, h in enumerate(raw_headers, 1):
        name = unicodedata.normalize("NFC", h).strip() if h and h.strip() else f"Col_{idx}"
        if name in seen:
            seen[name] += 1
            out.append(f"{name}_{seen[name]}")
        else:
            seen[name] = 1
            out.append(name)
    return out


def find_coord_columns(headers: list[str]) -> tuple[int | None, int | None, int | None]:
    """Return (x_col_idx, y_col_idx, combined_col_idx)."""
    x_idx = y_idx = comb_idx = None
    for i, h in enumerate(headers):
        nk = norm_key(h)
        if nk in ("toa do x", "x", "lon", "long", "longitude", "kinh do", "kinh do doi tuong"):
            x_idx = i
        elif nk in ("toa do y", "y", "lat", "latitude", "vi do", "vi do doi tuong"):
            y_idx = i
        elif nk in ("toa do", "coord", "coordinates", "vi tri toa do") and comb_idx is None:
            comb_idx = i
    return x_idx, y_idx, comb_idx


def classify_sheet_strategy(sheet_name: str, headers: list[str]) -> tuple[str, int]:
    """Return (coord_strategy_label, common_core_matched_count)."""
    norm_hdrs = {norm_key(h) for h in headers}
    common_cpc = len(norm_hdrs & PMIS_COMMON_CORE_KEYS)
    common_ict = len(norm_hdrs & EVN_ICT_25_CORE_KEYS)
    common_cnt = max(common_cpc, common_ict)

    x_idx, y_idx, comb_idx = find_coord_columns(headers)
    ns = norm_key(sheet_name)

    if ns == "matrix":
        return "Danh mục / Ma trận", common_cnt
    if x_idx is not None and y_idx is not None:
        return "Có X/Y trực tiếp", common_cnt
    if comb_idx is not None:
        return "Chuỗi gộp Lat/Lon", common_cnt
    if ns in ("dz", "duong day") or ("duong day" in ns and "dm " not in ns and "xuat tuyen" not in ns) or ("cap ngam" in ns and "dau cap" not in ns) or ("diem dau" in norm_hdrs and "diem cuoi" in norm_hdrs):
        return "Dựng Polyline Z từ Cột", common_cnt
    if any(k in ns for k in ("tru dien", "cot dien")) and "ma thiet bi cha" in norm_hdrs:
        return "Gộp thuộc tính vào Vị trí", common_cnt
    if any(k in ns for k in ("su 22", "xa 22", "day chang", "tiep dia", "day dan", "tu dieu khien", "bien dien ap", "ma do dem", "aptomat", "cap ha the", "dau cap ngam")):
        return "Phụ kiện / Non-Spatial", common_cnt
    if any(k in norm_hdrs for k in ("vi tri lap dat", "ma vi tri", "ma thiet bi cha")):
        return "Auto-Join qua Mã cha", common_cnt
    return "Danh mục / Không hình học", common_cnt


def classify_footer_row(clean_vals: list[str], prev_was_watermark: bool = False) -> str | None:
    """Return footer type ('WATERMARK', 'BASE64_SIG', 'TOTAL') or None if real data row."""
    non_empty = [v for v in clean_vals if v != ""]
    if not non_empty:
        return None
    if len(non_empty) == 1:
        c0 = non_empty[0]
        nk0 = norm_key(c0)
        if "ban quyen thuoc evn" in nk0:
            return "WATERMARK"
        if BASE64_SIG_RE.match(c0) and (prev_was_watermark or c0.startswith("Vu")):
            return "BASE64_SIG"
    first_nonempty_key = norm_key(non_empty[0])
    if first_nonempty_key in SUMMARY_TOTAL_KEYS and len(non_empty) <= max(4, len(clean_vals) // 2):
        return "TOTAL"
    return None


def _iter_raw_sheet_rows(file_path: Path) -> Iterator[tuple[str, Iterator[tuple[Any, ...]]]]:
    """Yield (sheet_name, row_iterator) cleanly with ws.reset_dimensions() for .xlsx."""
    ext = file_path.suffix.lower()
    if ext == ".xls":
        wb = xlrd.open_workbook(str(file_path), formatting_info=False)
        for name in wb.sheet_names():
            sh = wb.sheet_by_name(name)

            def _gen_xls(sheet=sh, book=wb):
                for r in range(sheet.nrows):
                    yield tuple(_xlrd_cell_value(book, sheet.cell(r, c)) for c in range(sheet.ncols))

            yield name, _gen_xls()
    elif ext == ".xlsx":
        wb = openpyxl.load_workbook(str(file_path), read_only=True, data_only=True)
        try:
            for name in wb.sheetnames:
                ws = wb[name]
                # CRITICAL FIX: NPT\PMIS hieu chinh files have stale <dimension ref="A1"/>!
                ws.reset_dimensions()
                yield name, ws.iter_rows(values_only=True)
        finally:
            wb.close()
    else:
        raise ValueError(f"Định dạng file không hỗ trợ: {file_path.suffix}")


def read_sheet_stream_with_ledger(
    file_path: str | Path,
    on_sheet_callback: Any = None,
) -> list[dict[str, Any]]:
    """Stream every sheet in .xls/.xlsx WITHOUT double-buffering 200k-row sheets.

    Calls on_sheet_callback(sheet_meta, row_iter) if provided, where row_iter yields
    (excel_row_1based, list_of_cleaned_str_values). Always returns sheet ledgers guaranteeing:
      physical_total_rows == preheader_rows + header_rows + blank_rows + footer_rows + data_rows.
    """
    p = Path(file_path)
    ledgers: list[dict[str, Any]] = []

    for sname, raw_iter in _iter_raw_sheet_rows(p):
        # Buffer only first 25 rows to detect header row accurately
        head_buf: list[tuple[Any, ...]] = []
        for _ in range(25):
            try:
                head_buf.append(next(raw_iter))
            except StopIteration:
                break

        if not head_buf:
            ledger = {
                "file_name": p.name,
                "file_path": str(p),
                "sheet_name": sname,
                "header_row": 0,
                "headers": [],
                "coord_strategy": "Trống",
                "common_core_matched": 0,
                "physical_rows": 0,
                "preheader_rows": 0,
                "header_rows": 0,
                "blank_rows": 0,
                "footer_rows": 0,
                "data_rows": 0,
                "footer_samples": [],
                "ledger_ok": True,
            }
            ledgers.append(ledger)
            continue

        hdr_row = detect_header_row(head_buf, max_scan=15)
        raw_hdr = [_normalize_cell_text(c).replace("\n", " ").strip() for c in head_buf[hdr_row - 1]]
        sample_after_hdr = head_buf[hdr_row:]
        trimmed_hdrs, width = _trim_trailing_blank_cols(raw_hdr, sample_after_hdr)
        headers = _dedupe_headers(trimmed_hdrs)
        date_flags = [_is_date_header(h) for h in headers]
        strategy, common_cnt = classify_sheet_strategy(sname, headers)

        ledger: dict[str, Any] = {
            "file_name": p.name,
            "file_path": str(p),
            "sheet_name": sname,
            "header_row": hdr_row,
            "skipped_rows": hdr_row - 1,
            "headers": headers,
            "coord_strategy": strategy,
            "common_core_matched": common_cnt,
            "physical_rows": 0,
            "preheader_rows": hdr_row - 1,
            "header_rows": 1,
            "blank_rows": 0,
            "footer_rows": 0,
            "data_rows": 0,
            "footer_samples": [],
            "ledger_ok": False,
        }

        def _row_stream() -> Iterator[tuple[int, list[str]]]:
            excel_row_num = hdr_row
            prev_wm = False
            physical = hdr_row  # preheader + header already consumed

            def _process_raw(raw_row: tuple[Any, ...]):
                nonlocal excel_row_num, prev_wm, physical
                physical += 1
                excel_row_num += 1
                vals = [
                    _maybe_convert_serial_date(_normalize_cell_text(raw_row[i]), date_flags[i])
                    if i < len(raw_row)
                    else ""
                    for i in range(width)
                ]
                if not any(v != "" for v in vals):
                    ledger["blank_rows"] += 1
                    return None
                ftype = classify_footer_row(vals, prev_was_watermark=prev_wm)
                if ftype is not None:
                    ledger["footer_rows"] += 1
                    prev_wm = (ftype == "WATERMARK")
                    if len(ledger["footer_samples"]) < 4:
                        sample_txt = next((v for v in vals if v), "")[:48]
                        ledger["footer_samples"].append(f"R{excel_row_num}:{ftype}:{sample_txt}")
                    return None
                prev_wm = False
                ledger["data_rows"] += 1
                return (excel_row_num, vals)

            for buffered in sample_after_hdr:
                out = _process_raw(buffered)
                if out is not None:
                    yield out
            for streamed in raw_iter:
                out = _process_raw(streamed)
                if out is not None:
                    yield out

            ledger["physical_rows"] = physical
            expected_sum = (
                ledger["preheader_rows"]
                + ledger["header_rows"]
                + ledger["blank_rows"]
                + ledger["footer_rows"]
                + ledger["data_rows"]
            )
            ledger["ledger_ok"] = (physical == expected_sum)

        if on_sheet_callback is not None:
            on_sheet_callback(ledger, _row_stream())
        else:
            for _ in _row_stream():
                pass
        ledgers.append(ledger)
    return ledgers


def read_workbook_sheets(file_path: str | Path, max_rows_per_sheet: int = 0) -> dict[str, list[list[Any]]]:
    """Backward-compatible full 2D sheet reader (now protected with ws.reset_dimensions()!)."""
    p = Path(file_path)
    sheets: dict[str, list[list[Any]]] = {}
    for name, raw_iter in _iter_raw_sheet_rows(p):
        rows_2d: list[list[Any]] = []
        for idx, row in enumerate(raw_iter):
            if max_rows_per_sheet > 0 and idx >= max_rows_per_sheet:
                break
            cleaned: list[Any] = []
            for v in row:
                if isinstance(v, (_dt.datetime, _dt.date)):
                    cleaned.append(v.strftime("%Y-%m-%d"))
                elif isinstance(v, float) and v.is_integer():
                    cleaned.append(int(v))
                else:
                    cleaned.append(v)
            rows_2d.append(cleaned)
        sheets[name] = rows_2d
    return sheets


def parse_sheet_table(rows_2d: list[list[Any]], sheet_name: str) -> dict[str, Any]:
    """Parse 2D rows with header detection, NFC/date normalization, EVN-ICT footer stripping & Level-1 ledger."""
    if not rows_2d:
        return {
            "header_row": 0,
            "skipped_rows": 0,
            "headers": [],
            "rows": [],
            "row_numbers": [],
            "coord_strategy": "Trống",
            "common_core_matched": 0,
            "ledger": {
                "physical_rows": 0, "preheader_rows": 0, "header_rows": 0,
                "blank_rows": 0, "footer_rows": 0, "data_rows": 0, "ledger_ok": True,
            },
        }
    hdr_row = detect_header_row(rows_2d)
    raw_hdr_list = [_normalize_cell_text(c).replace("\n", " ").strip() for c in rows_2d[hdr_row - 1]]
    data_slice = rows_2d[hdr_row:]
    trimmed_hdrs, width = _trim_trailing_blank_cols(raw_hdr_list, data_slice)
    headers = _dedupe_headers(trimmed_hdrs)
    date_flags = [_is_date_header(h) for h in headers]
    strategy, common_cnt = classify_sheet_strategy(sheet_name, headers)

    clean_rows: list[list[str]] = []
    row_numbers: list[int] = []
    blank_cnt = footer_cnt = 0
    prev_wm = False
    for offset, r in enumerate(data_slice, 1):
        vals = [
            _maybe_convert_serial_date(_normalize_cell_text(r[i]), date_flags[i]) if i < len(r) else ""
            for i in range(width)
        ]
        if not any(v != "" for v in vals):
            blank_cnt += 1
            continue
        ftype = classify_footer_row(vals, prev_was_watermark=prev_wm)
        if ftype is not None:
            footer_cnt += 1
            prev_wm = (ftype == "WATERMARK")
            continue
        prev_wm = False
        clean_rows.append(vals)
        row_numbers.append(hdr_row + offset)

    physical = len(rows_2d)
    ledger = {
        "physical_rows": physical,
        "preheader_rows": hdr_row - 1,
        "header_rows": 1,
        "blank_rows": blank_cnt,
        "footer_rows": footer_cnt,
        "data_rows": len(clean_rows),
        "ledger_ok": physical == (hdr_row - 1 + 1 + blank_cnt + footer_cnt + len(clean_rows)),
    }
    return {
        "header_row": hdr_row,
        "skipped_rows": hdr_row - 1,
        "headers": headers,
        "rows": clean_rows,
        "row_numbers": row_numbers,
        "coord_strategy": strategy,
        "common_core_matched": common_cnt,
        "ledger": ledger,
    }


def inspect_excel(
    inputs: list[str | Path],
    max_preview_rows: int = 5000,
    cancel_file: str | None = None,
) -> dict[str, Any]:
    emit_progress(5, "Excel Viewer", "Đang quét file Excel (.xls / .xlsx)...")
    files = discover_excel_files(inputs)
    if not files:
        emit_log("WARN", "WARN-DOM-03", "Excel", "Không tìm thấy file .xls / .xlsx nào.")
        return {"source_type": "EXCEL", "files": [], "sheets": [], "tables": [], "summary": {"file_count": 0, "sheet_count": 0, "row_count": 0}}

    sheets_out: list[dict[str, Any]] = []
    file_metas: list[dict[str, Any]] = []
    total_rows = 0
    total_physical = 0
    total_footer = 0

    for fidx, f in enumerate(files, 1):
        check_cancelled(cancel_file)
        emit_progress(10 + 75 * fidx / len(files), "Excel Viewer", f"Đang đọc {f.name} ({fidx}/{len(files)})")
        f_rows = 0
        f_sheets = 0

        def _handle_sheet(ledger: dict[str, Any], row_iter: Iterator[tuple[int, list[str]]]):
            nonlocal f_rows, f_sheets, total_rows, total_physical, total_footer
            f_sheets += 1
            headers: list[str] = ledger["headers"]
            x_idx, y_idx, comb_idx = find_coord_columns(headers)
            id_idx = next(
                (
                    i
                    for i, h in enumerate(headers)
                    if norm_key(h) in ("ma thiet bi", "ma doi tuong", "pmis id", "ma vi tri", "ma duong day", "ma cot dien", "id")
                ),
                0 if headers else None,
            )
            preview: list[dict[str, Any]] = []
            swapped_cnt = coord_ok_cnt = ri = 0
            for excel_row_no, rvals in row_iter:
                ri += 1
                bounds = None
                gstatus = "TABLE"
                coord = parse_vn_coord_pair(
                    rvals[x_idx] if x_idx is not None else None,
                    rvals[y_idx] if y_idx is not None else None,
                    rvals[comb_idx] if comb_idx is not None else None,
                )
                if coord:
                    lon, lat, swapped = coord
                    coord_ok_cnt += 1
                    bounds = [round(lon, 6), round(lat, 6), round(lon, 6), round(lat, 6)]
                    if swapped:
                        swapped_cnt += 1
                        gstatus = "SWAPPED_LATLON"
                    else:
                        gstatus = "OK"
                if ri <= max_preview_rows:
                    preview.append(
                        {
                            "_row_no": ri,
                            "_source_file": f.name,
                            "_line_no": excel_row_no,
                            "_geom_status": gstatus,
                            "_bounds": bounds,
                            "_id": rvals[id_idx] if id_idx is not None and id_idx < len(rvals) else "",
                            "values": dict(zip(headers, rvals)),
                        }
                    )

            row_count = ledger["data_rows"]
            f_rows += row_count
            total_rows += row_count
            total_physical += ledger["physical_rows"]
            total_footer += ledger["footer_rows"]
            sheets_out.append(
                {
                    "key": f"{f.name} :: {ledger['sheet_name']}",
                    "file_name": f.name,
                    "file_path": str(f),
                    "sheet_name": ledger["sheet_name"],
                    "header_row": ledger["header_row"],
                    "skipped_rows": ledger.get("skipped_rows", 0),
                    "footer_rows": ledger["footer_rows"],
                    "blank_rows": ledger["blank_rows"],
                    "physical_rows": ledger["physical_rows"],
                    "ledger_ok": ledger["ledger_ok"],
                    "row_count": row_count,
                    "col_count": len(headers),
                    "preview_count": len(preview),
                    "truncated": row_count > len(preview),
                    "coord_strategy": ledger["coord_strategy"],
                    "common_core_matched": ledger["common_core_matched"],
                    "coord_ok_count": coord_ok_cnt,
                    "swapped_latlon_count": swapped_cnt,
                    "columns": headers,
                    "rows": preview,
                }
            )
            if swapped_cnt > 0:
                emit_log("WARN", "WARN-GEO-03", "Excel", f"{f.name} [{ledger['sheet_name']}]: phát hiện {swapped_cnt} dòng đảo Lat/Lon.")

        read_sheet_stream_with_ledger(f, on_sheet_callback=_handle_sheet)
        file_metas.append({"file_name": f.name, "file_path": str(f), "sheet_count": f_sheets, "row_count": f_rows})

    emit_progress(100, "Excel Viewer", "Hoàn tất đọc Excel.")
    emit_log(
        "PASS",
        "PASS-CRS-01",
        "Excel",
        f"Đã đọc {len(files)} file Excel → {len(sheets_out)} sheet, {total_rows:,} dòng dữ liệu ({total_physical:,} dòng vật lý, loại sạch {total_footer} dòng watermark/tổng cộng).",
    )
    return {
        "source_type": "EXCEL",
        "files": file_metas,
        "tables": sheets_out,
        "sheets": sheets_out,
        "summary": {
            "file_count": len(files),
            "sheet_count": len(sheets_out),
            "row_count": total_rows,
            "physical_rows": total_physical,
            "footer_rows": total_footer,
        },
    }


def export_clean_excel(
    input_path: str | Path | list[str | Path],
    output_xlsx: str | Path,
    sheet_names: list[str] | None = None,
) -> dict[str, Any]:
    """Export normalized .xlsx with header row moved to Row 1, clean dates/NFC strings, and EVN-ICT footers stripped.

    Accepts a single .xls/.xlsx file, a folder, or a list of file/folder paths.
    """
    inputs_list = list(input_path) if isinstance(input_path, (list, tuple)) else [input_path]
    files = discover_excel_files(inputs_list, exclude_generated=False)
    if not files:
        raise FileNotFoundError(f"Không tìm thấy file .xls/.xlsx hợp lệ tại: {input_path}")

    label = f"{len(files)} file" if len(inputs_list) > 1 else f"{len(files)} file ({Path(inputs_list[0]).name})"
    emit_progress(10, "Excel Clean", f"Đang chuẩn hóa {label}...")
    wb = openpyxl.Workbook()
    first = True
    fill = PatternFill("solid", fgColor="166534")
    font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    exported = 0
    total_rows = 0
    used_titles: set[str] = set()

    def _unique_title(raw_title: str) -> str:
        base = re.sub(r"[\[\]:*?/\\]+", "_", raw_title).strip() or f"Sheet_{exported + 1}"
        cand = base[:31]
        idx = 2
        while cand.lower() in used_titles:
            suf = f"_{idx}"
            cand = f"{base[:31 - len(suf)]}{suf}"
            idx += 1
        used_titles.add(cand.lower())
        return cand

    for idx_f, src_file in enumerate(files):
        def _write_sheet(ledger: dict[str, Any], row_iter: Iterator[tuple[int, list[str]]], _multi: bool = len(files) > 1, _fname: str = src_file.stem):
            nonlocal first, exported, total_rows
            sname = ledger["sheet_name"]
            if sheet_names and sname not in sheet_names:
                for _ in row_iter:
                    pass
                return
            headers = ledger["headers"]
            if not headers:
                for _ in row_iter:
                    pass
                return
            ws = wb.active if first else wb.create_sheet()
            first = False
            title_src = f"{_fname[:12]}_{sname}" if _multi else sname
            ws.title = _unique_title(title_src)
            ws.append(headers)
            for ci in range(1, len(headers) + 1):
                c = ws.cell(row=1, column=ci)
                c.fill = fill
                c.font = font
            ws.freeze_panes = "B2"
            cnt = 0
            for _, rvals in row_iter:
                ws.append(rvals)
                cnt += 1
            for ci in range(1, min(len(headers) + 1, 40)):
                ws.column_dimensions[get_column_letter(ci)].width = min(36, max(12, len(headers[ci - 1]) + 4))
            exported += 1
            total_rows += cnt

        read_sheet_stream_with_ledger(src_file, on_sheet_callback=_write_sheet)
        emit_progress(15 + int(80 * (idx_f + 1) / len(files)), "Excel Clean", f"Đã xử lý {idx_f + 1}/{len(files)}: {src_file.name}")

    out_path = Path(output_xlsx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    emit_progress(100, "Excel Clean", "Xuất .xlsx sạch hoàn tất.")
    emit_log("PASS", "PASS-LOAD-01", "Excel", f"Đã xuất {len(files)} file → {exported} sheet ({total_rows:,} dòng sạch): {out_path}")
    return {"output_xlsx": str(out_path), "file_count": len(files), "sheet_count": exported, "total_rows": total_rows}
