"""Self-contained SQL INSERT parser, ProWindow JSON inspector, and 3-layer verified Excel exporter."""

from __future__ import annotations

import datetime as _dt
import fnmatch
import hashlib
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .protocol import CancelledError, check_cancelled, emit_log, emit_progress, haversine_m

INSERT_RE = re.compile(
    r"^\s*INSERT\s+INTO\s+(?:(?:\[([^\]]+)\]|([A-Za-z_][A-Za-z0-9_]*))\s*\.\s*)?(?:\[([^\]]+)\]|([A-Za-z_][A-Za-z0-9_]*))\s*\(([^)]+)\)\s*VALUES\s*\((.*)\)\s*;?\s*$",
    re.IGNORECASE,
)
DELETE_TARGET_RE = re.compile(
    r"^\s*DELETE\b.*?FROM\s+(?:(?:\[([^\]]+)\]|([A-Za-z_][A-Za-z0-9_]*))\s*\.\s*)?(?:\[([^\]]+)\]|([A-Za-z_][A-Za-z0-9_]*))",
    re.IGNORECASE,
)
COUNTS_RE = re.compile(r"^\s*--\s*counts:\s*(.+)$", re.IGNORECASE)
COUNT_ITEM_RE = re.compile(r"\[([^\]]+)\]\.\[([^\]]+)\]\s*=\s*(\d+)")
GEOM_RE = re.compile(
    r"^(?:geometry::STGeomFromText|geography::STGeomFromText|ST_GeomFromText)\s*\(\s*'([^']*)'\s*(?:,\s*(\d+))?\s*\)$",
    re.IGNORECASE,
)
WKT_TYPE_RE = re.compile(r"^\s*([A-Z]+)\s*(?:Z|M|ZM)?\s*\((.*)\)\s*$", re.IGNORECASE | re.DOTALL)
NUM_PAIR_RE = re.compile(r"(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)")
DATETIME_FORMATS = ("%Y-%m-%d %H:%M:%S.%f", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d")

FILL_HEADER = PatternFill("solid", fgColor="1E40AF")
FILL_DIAG = PatternFill("solid", fgColor="0369A1")
FILL_OK = PatternFill("solid", fgColor="DCFCE7")
FILL_WARN = PatternFill("solid", fgColor="FEF3C7")
FILL_ERR = PatternFill("solid", fgColor="FEE2E2")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="1E3A8A")
FONT_NORM = Font(name="Calibri", size=10)
FONT_BOLD = Font(name="Calibri", size=10, bold=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)


@dataclass
class ParsedRow:
    file_name: str
    line_no: int
    schema: str
    table: str
    columns: list[str]
    values: dict[str, Any]
    value_types: dict[str, str]

    @property
    def table_key(self) -> str:
        return f"[{self.schema}].[{self.table}]"


@dataclass
class ParsedSqlFile:
    file_path: str
    file_name: str
    encoding: str
    rows: list[ParsedRow] = field(default_factory=list)
    counts_footer: dict[str, int] | None = None
    delete_targets: list[str] = field(default_factory=list)
    parse_errors: list[dict[str, Any]] = field(default_factory=list)

    @property
    def table_row_counts(self) -> dict[str, int]:
        c = Counter(r.table_key for r in self.rows)
        return dict(c)


def discover_sql_files(
    input_paths: list[str | Path],
    exclude_patterns: list[str] | None = None,
    max_files: int = 0,
) -> tuple[list[Path], list[tuple[Path, str]]]:
    patterns = exclude_patterns or []
    all_found: list[Path] = []
    seen: set[Path] = set()
    for raw in input_paths:
        p = Path(raw)
        if not p.exists():
            continue
        if p.is_file() and p.suffix.lower() == ".sql":
            rp = p.resolve()
            if rp not in seen:
                seen.add(rp)
                all_found.append(p)
        elif p.is_dir():
            for sql_f in sorted(p.rglob("*.sql")):
                rp = sql_f.resolve()
                if rp not in seen:
                    seen.add(rp)
                    all_found.append(sql_f)

    included: list[Path] = []
    excluded: list[tuple[Path, str]] = []
    for f in all_found:
        matched = next((pat for pat in patterns if fnmatch.fnmatch(f.name.lower(), pat.lower())), None)
        if matched:
            excluded.append((f, f"Khớp mẫu loại trừ '{matched}'"))
        else:
            included.append(f)
    if max_files > 0:
        included = included[:max_files]
    return included, excluded


def split_sql_values(val_str: str) -> list[str]:
    tokens: list[str] = []
    cur: list[str] = []
    in_str = False
    depth = 0
    i = 0
    n = len(val_str)
    while i < n:
        ch = val_str[i]
        if in_str:
            cur.append(ch)
            if ch == "'":
                if i + 1 < n and val_str[i + 1] == "'":
                    cur.append("'")
                    i += 2
                    continue
                in_str = False
        else:
            if ch == "'":
                in_str = True
                cur.append(ch)
            elif ch == "(":
                depth += 1
                cur.append(ch)
            elif ch == ")":
                depth -= 1
                if depth < 0:
                    raise ValueError("Dấu ngoặc ')' dư thừa trong VALUES(...)")
                cur.append(ch)
            elif ch == "," and depth == 0:
                tokens.append("".join(cur).strip())
                cur = []
            else:
                cur.append(ch)
        i += 1
    if cur or tokens:
        tokens.append("".join(cur).strip())
    if in_str or depth != 0:
        raise ValueError(f"Chuỗi hoặc ngoặc chưa đóng kín (in_str={in_str}, depth={depth})")
    return tokens


def _parse_datetime_str(text: str) -> _dt.datetime | None:
    for fmt in DATETIME_FORMATS:
        try:
            return _dt.datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def parse_sql_literal(tok: str, normalize_nfc: bool = True) -> tuple[str, Any]:
    if tok.upper() == "NULL":
        return ("NULL", None)
    if tok.startswith("N'") and tok.endswith("'"):
        s = tok[2:-1].replace("''", "'")
        return ("NVARCHAR", unicodedata.normalize("NFC", s) if normalize_nfc else s)
    if tok.startswith("'") and tok.endswith("'"):
        s = tok[1:-1].replace("''", "'")
        if normalize_nfc:
            s = unicodedata.normalize("NFC", s)
        dt = _parse_datetime_str(s)
        if dt is not None:
            return ("DATETIME_STR", dt)
        return ("VARCHAR", s)
    gm = GEOM_RE.match(tok)
    if gm:
        srid = int(gm.group(2)) if gm.group(2) else 4326
        return ("GEOMETRY", (gm.group(1).strip(), srid))
    try:
        if "." in tok or "e" in tok.lower():
            return ("FLOAT", float(tok))
        return ("INT", int(tok))
    except ValueError:
        return ("EXPR", tok)


def parse_sql_file(sql_path: str | Path, normalize_nfc: bool = True) -> ParsedSqlFile:
    path = Path(sql_path)
    raw = path.read_bytes()
    enc = "utf-8-sig" if raw.startswith(b"\xef\xbb\xbf") else "utf-8"
    res = ParsedSqlFile(file_path=str(path), file_name=path.name, encoding=enc)
    try:
        text = raw.decode(enc)
    except UnicodeDecodeError as exc:
        res.parse_errors.append(
            {
                "severity": "ERROR",
                "code": "ENCODING_ERROR",
                "file": path.name,
                "line_no": 0,
                "message": f"Không đọc được UTF-8: {exc}",
            }
        )
        return res

    for lineno, line in enumerate(text.splitlines(), 1):
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("--") or stripped.startswith("/*"):
            mc = COUNTS_RE.match(stripped)
            if mc:
                res.counts_footer = {f"[{sc}].[{tb}]": int(cnt) for sc, tb, cnt in COUNT_ITEM_RE.findall(mc.group(1))}
            continue
        upper = stripped.upper()
        if upper.startswith(("USE ", "GO", "SET ", "BEGIN TRAN", "COMMIT")):
            continue
        dm = DELETE_TARGET_RE.match(stripped)
        if dm:
            dsc = dm.group(1) or dm.group(2) or "dbo"
            dtb = dm.group(3) or dm.group(4) or ""
            res.delete_targets.append(f"[{dsc}].[{dtb}]")
            continue
        im = INSERT_RE.match(stripped)
        if not im:
            res.parse_errors.append(
                {
                    "severity": "ERROR",
                    "code": "UNEXPECTED_SQL_STATEMENT",
                    "file": path.name,
                    "line_no": lineno,
                    "message": f"Câu lệnh không nhận dạng được: {stripped[:120]}",
                }
            )
            continue
        schema = im.group(1) or im.group(2) or "dbo"
        table = im.group(3) or im.group(4) or ""
        cols = [c.strip().strip("[]") for c in im.group(5).split(",")]
        try:
            tokens = split_sql_values(im.group(6))
        except ValueError as exc:
            res.parse_errors.append(
                {
                    "severity": "ERROR",
                    "code": "VALUES_TOKENIZE_ERROR",
                    "file": path.name,
                    "line_no": lineno,
                    "message": str(exc),
                }
            )
            continue
        if len(cols) != len(tokens):
            res.parse_errors.append(
                {
                    "severity": "ERROR",
                    "code": "COLUMN_VALUE_COUNT_MISMATCH",
                    "file": path.name,
                    "line_no": lineno,
                    "message": f"Số cột ({len(cols)}) != số giá trị ({len(tokens)})",
                }
            )
            continue
        vals: dict[str, Any] = {}
        vtypes: dict[str, str] = {}
        for col, tok in zip(cols, tokens):
            vt, vv = parse_sql_literal(tok, normalize_nfc=normalize_nfc)
            vals[col] = vv
            vtypes[col] = vt
        res.rows.append(ParsedRow(path.name, lineno, schema, table, cols, vals, vtypes))
    return res


def verify_counts_footer(pf: ParsedSqlFile) -> tuple[str, list[dict[str, Any]]]:
    if pf.counts_footer is None:
        return "NO_FOOTER", []
    actual = pf.table_row_counts
    if actual == pf.counts_footer:
        return "MATCH", []
    return (
        "MISMATCH",
        [
            {
                "severity": "WARNING",
                "code": "COUNTS_FOOTER_MISMATCH",
                "file": pf.file_name,
                "message": f"Lệch '-- counts:' ({pf.counts_footer}) vs INSERT thực đọc ({actual})",
            }
        ],
    )


def detect_cross_file_duplicate_ids(parsed_files: list[ParsedSqlFile]) -> dict[str, int]:
    registry: dict[tuple[str, str], int] = Counter()
    for pf in parsed_files:
        for r in pf.rows:
            rid = r.values.get("ID")
            if rid is not None and str(rid).strip():
                registry[(r.table_key, str(rid))] += 1
    dup_by_table: dict[str, int] = Counter()
    for (tkey, _), cnt in registry.items():
        if cnt > 1:
            dup_by_table[tkey] += 1
    return dict(dup_by_table)


def _infer_object_kind(table_name: str, has_geom: bool) -> str:
    tl = table_name.lower()
    if tl.startswith("f") or has_geom:
        return "Feature Class"
    if tl.startswith("p"):
        return "Table"
    return "Table"


def _format_cell(val: Any) -> Any:
    if val is None:
        return None
    if isinstance(val, _dt.datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, tuple) and len(val) == 2:
        return str(val[0])
    return val


def _format_str(val: Any) -> str:
    c = _format_cell(val)
    return "" if c is None else str(c)


def extract_row_bounds(values: dict[str, Any], table_name: str = "") -> tuple[list[float] | None, str, float | None]:
    """Return ([min_lon, min_lat, max_lon, max_lat], geom_status, line_length_m)."""
    shape_val = values.get("Shape")
    wkt = shape_val[0] if isinstance(shape_val, tuple) and shape_val else (shape_val if isinstance(shape_val, str) else "")
    if wkt:
        wm = WKT_TYPE_RE.match(wkt.strip())
        if not wm:
            return None, "INVALID_WKT", None
        gtype = wm.group(1).upper()
        pairs = [(float(x), float(y)) for x, y in NUM_PAIR_RE.findall(wm.group(2))]
        if not pairs:
            return None, "EMPTY_GEOM", None
        xs = [p[0] for p in pairs]
        ys = [p[1] for p in pairs]
        bounds = [round(min(xs), 6), round(min(ys), 6), round(max(xs), 6), round(max(ys), 6)]
        if gtype == "LINESTRING" and len(pairs) >= 2:
            g_len = round(sum(haversine_m(pairs[i][0], pairs[i][1], pairs[i + 1][0], pairs[i + 1][1]) for i in range(len(pairs) - 1)), 1)
            attr_len = values.get("ChieuDai")
            if isinstance(attr_len, (int, float)) and attr_len > 0 and g_len > attr_len * 3.0 and g_len > 500:
                return bounds, "JUMP_LINE", g_len
            return bounds, "OK", g_len
        return bounds, "OK", None

    # Fallback Long/Lat numeric columns
    lon = values.get("Long") if "Long" in values else values.get("Lon")
    lat = values.get("Lat")
    if isinstance(lon, (int, float)) and isinstance(lat, (int, float)):
        if -180 <= lon <= 180 and -90 <= lat <= 90:
            return [round(float(lon), 6), round(float(lat), 6), round(float(lon), 6), round(float(lat), 6)], "OK_LONLAT", None
    return None, ("SHAPE_NULL" if "Shape" in values else "TABLE"), None


def _safe_sheet_name(raw: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\[\].:*?/\\]+", "_", raw).strip("_")
    cleaned = re.sub(r"_+", "_", cleaned)
    cleaned = (
        cleaned.replace("high_voltage_", "CT_")
        .replace("medium_voltage_", "TT_")
        .replace("low_voltage_", "HT_")
    )
    base = cleaned[:31] or "Sheet"
    cand = base
    idx = 2
    while cand in used:
        suf = f"_{idx}"
        cand = base[: 31 - len(suf)] + suf
        idx += 1
    used.add(cand)
    return cand


def _group_parsed_tables(parsed_files: list[ParsedSqlFile]) -> dict[str, list[ParsedRow]]:
    groups: dict[str, list[ParsedRow]] = defaultdict(list)
    for pf in parsed_files:
        for r in pf.rows:
            groups[r.table_key].append(r)
    return dict(groups)


def inspect_sql(
    inputs: list[str | Path],
    max_preview_rows: int = 5000,
    exclude_patterns: list[str] | None = None,
    cancel_file: str | None = None,
) -> dict[str, Any]:
    emit_progress(5, "SQL Viewer", "Đang tìm file .sql...")
    files, excluded = discover_sql_files(inputs, exclude_patterns=exclude_patterns)
    if not files:
        emit_log("WARN", "WARN-DOM-03", "SQL", "Không tìm thấy file .sql nào trong đường dẫn đã chọn.")
        return {"files": [], "tables": [], "issues": [], "summary": {"file_count": 0, "table_count": 0, "row_count": 0, "excluded_count": len(excluded)}}

    parsed_files: list[ParsedSqlFile] = []
    issues: list[dict[str, Any]] = []
    file_metas: list[dict[str, Any]] = []
    for idx, f in enumerate(files, 1):
        check_cancelled(cancel_file)
        emit_progress(10 + 60 * idx / len(files), "SQL Viewer", f"Đang đọc {f.name} ({idx}/{len(files)})")
        pf = parse_sql_file(f)
        footer_status, f_issues = verify_counts_footer(pf)
        parsed_files.append(pf)
        issues.extend(pf.parse_errors)
        issues.extend(f_issues)
        file_metas.append(
            {
                "file_name": pf.file_name,
                "file_path": pf.file_path,
                "encoding": pf.encoding,
                "row_count": len(pf.rows),
                "footer_status": footer_status,
                "parse_error_count": len(pf.parse_errors),
            }
        )

    dups = detect_cross_file_duplicate_ids(parsed_files)
    groups = _group_parsed_tables(parsed_files)
    tables_out: list[dict[str, Any]] = []
    total_rows = 0

    for tkey in sorted(groups.keys()):
        rows = groups[tkey]
        total_rows += len(rows)
        cols: list[str] = []
        seen_c: set[str] = set()
        for r in rows:
            for c in r.columns:
                if c not in seen_c:
                    seen_c.add(c)
                    cols.append(c)
        has_geom = any(c in ("Shape", "SHAPE", "Long", "Lon") for c in cols)
        schema = rows[0].schema
        tname = rows[0].table
        kind = _infer_object_kind(tname, has_geom)
        preview_rows: list[dict[str, Any]] = []
        jump_count = 0
        null_geom = 0
        bounds_count = 0

        for i, r in enumerate(rows):
            bounds, gstatus, glen = extract_row_bounds(r.values, tname)
            if gstatus == "JUMP_LINE":
                jump_count += 1
            elif gstatus == "SHAPE_NULL":
                null_geom += 1
            if bounds:
                bounds_count += 1
            if i < max_preview_rows:
                item: dict[str, Any] = {
                    "_row_no": i + 1,
                    "_source_file": r.file_name,
                    "_line_no": r.line_no,
                    "_geom_status": gstatus,
                    "_geom_len_m": glen,
                    "_bounds": bounds,
                    "_id": _format_str(r.values.get("ID", r.values.get("PMIS_ID", ""))),
                    "values": {c: _format_str(r.values.get(c)) for c in cols},
                }
                preview_rows.append(item)

        tables_out.append(
            {
                "key": tkey,
                "schema": schema,
                "table": tname,
                "kind": kind,
                "row_count": len(rows),
                "preview_count": len(preview_rows),
                "truncated": len(rows) > len(preview_rows),
                "columns": cols,
                "has_geometry": has_geom,
                "bounds_count": bounds_count,
                "jump_line_count": jump_count,
                "null_geom_count": null_geom,
                "duplicate_id_count": dups.get(tkey, 0),
                "rows": preview_rows,
            }
        )

    emit_progress(100, "SQL Viewer", "Hoàn tất phân tích SQL.")
    emit_log(
        "PASS",
        "PASS-CRS-01",
        "SQL",
        f"Đã đọc {len(files)} file SQL → {len(tables_out)} bảng, {total_rows:,} dòng (100% chỉ-đọc).",
    )
    return {
        "source_type": "SQL",
        "files": file_metas,
        "excluded_files": [{"file_name": p.name, "reason": r} for p, r in excluded],
        "tables": tables_out,
        "issues": issues,
        "summary": {
            "file_count": len(files),
            "table_count": len(tables_out),
            "row_count": total_rows,
            "excluded_count": len(excluded),
            "parse_error_count": sum(1 for i in issues if i.get("severity") == "ERROR"),
            "duplicate_id_tables": len(dups),
        },
    }


def _row_content_digest(cols: list[str], vals: list[str]) -> str:
    h = hashlib.sha1()
    for c, v in zip(cols, vals):
        h.update(c.encode("utf-8", "replace"))
        h.update(b"\x1f")
        h.update(v.encode("utf-8", "replace"))
        h.update(b"\x1e")
    return h.hexdigest()[:12]


def verify_excel_matches_sql(
    table_entries: list[dict[str, Any]],
    output_xlsx: str | Path,
) -> dict[str, Any]:
    """3-Layer verification: (1) Sheet row counts, (2) Column integrity, (3) First/Mid/Last content hashes."""
    wb = openpyxl.load_workbook(output_xlsx, read_only=True, data_only=True)
    try:
        l1_ok, l2_ok, l3_ok = True, True, True
        details: list[dict[str, Any]] = []
        for entry in table_entries:
            sname = entry["sheet_name"]
            expected_cols: list[str] = entry["columns"]
            expected_rows: list[ParsedRow] = entry["rows"]
            if sname not in wb.sheetnames:
                l1_ok = l2_ok = l3_ok = False
                details.append({"table": entry["key"], "status": "MISSING_SHEET"})
                continue
            ws = wb[sname]
            all_rows = list(ws.iter_rows(values_only=True))
            if not all_rows:
                l1_ok = l2_ok = l3_ok = False
                details.append({"table": entry["key"], "status": "EMPTY_SHEET"})
                continue
            hdr = [str(c) if c is not None else "" for c in all_rows[0]]
            data_rows = all_rows[1:]
            # Layer 1: exact row count
            row_ok = len(data_rows) == len(expected_rows)
            if not row_ok:
                l1_ok = False
            # Layer 2: all original columns present (diagnostic cols appended after)
            orig_hdr = hdr[: len(expected_cols)]
            col_ok = orig_hdr == expected_cols
            if not col_ok:
                l2_ok = False
            # Layer 3: sample first, middle, last row content digest
            sample_idxs = sorted({0, len(expected_rows) // 2, len(expected_rows) - 1}) if expected_rows else []
            sample_ok = True
            for si in sample_idxs:
                if si >= len(data_rows):
                    sample_ok = False
                    break
                exp_vals = [_format_str(expected_rows[si].values.get(c)) for c in expected_cols]
                act_vals = [_format_str(v) for v in data_rows[si][: len(expected_cols)]]
                if _row_content_digest(expected_cols, exp_vals) != _row_content_digest(expected_cols, act_vals):
                    sample_ok = False
                    break
            if not sample_ok:
                l3_ok = False
            details.append(
                {
                    "table": entry["key"],
                    "sheet_name": sname,
                    "expected_rows": len(expected_rows),
                    "actual_rows": len(data_rows),
                    "layer1_count": row_ok,
                    "layer2_columns": col_ok,
                    "layer3_content": sample_ok,
                }
            )
    finally:
        wb.close()

    verified = l1_ok and l2_ok and l3_ok
    return {
        "verified": verified,
        "layers": [
            {"layer": "L1 · Khớp số dòng", "pass": l1_ok},
            {"layer": "L2 · Đủ nguyên cột SQL", "pass": l2_ok},
            {"layer": "L3 · Khớp mẫu Đầu/Giữa/Cuối", "pass": l3_ok},
        ],
        "tables": details,
    }


def export_sql_to_excel(
    inputs: list[str | Path],
    output_xlsx: str | Path,
    exclude_patterns: list[str] | None = None,
    cancel_file: str | None = None,
) -> dict[str, Any]:
    emit_progress(5, "SQL Export", "Đang đọc file SQL để xuất Excel...")
    files, _ = discover_sql_files(inputs, exclude_patterns=exclude_patterns)
    if not files:
        raise ValueError("Không tìm thấy file .sql nào để xuất Excel.")

    parsed_files: list[ParsedSqlFile] = []
    for idx, f in enumerate(files, 1):
        check_cancelled(cancel_file)
        emit_progress(10 + 35 * idx / len(files), "SQL Export", f"Đọc {f.name}")
        parsed_files.append(parse_sql_file(f))

    groups = _group_parsed_tables(parsed_files)
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "TONG_QUAN"
    ws_sum.append(["SVT_UN — Báo cáo xuất SQL sang Excel (Giữ nguyên 100% cột gốc)"])
    ws_sum["A1"].font = FONT_TITLE
    ws_sum.append(["File nguồn", ", ".join(f.name for f in files)])
    ws_sum.append(["Thời gian xuất", _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws_sum.append([])
    sum_hdr = ["Bảng SQL", "Loại", "Sheet Excel", "Số dòng", "Số cột gốc", "JUMP_LINE", "SHAPE_NULL"]
    ws_sum.append(sum_hdr)
    for ci in range(1, len(sum_hdr) + 1):
        cell = ws_sum.cell(row=5, column=ci)
        cell.fill = FILL_HEADER
        cell.font = FONT_HDR
        cell.border = THIN_BORDER

    used_names: set[str] = {"TONG_QUAN"}
    table_entries: list[dict[str, Any]] = []
    diag_cols = ["_GEOM_STATUS", "_GEOM_LEN_M", "_SOURCE_FILE", "_LINE_NO"]

    total_tables = max(1, len(groups))
    for tidx, tkey in enumerate(sorted(groups.keys()), 1):
        check_cancelled(cancel_file)
        rows = groups[tkey]
        cols: list[str] = []
        seen_c: set[str] = set()
        for r in rows:
            for c in r.columns:
                if c not in seen_c:
                    seen_c.add(c)
                    cols.append(c)
        tname = rows[0].table
        has_geom = any(c in ("Shape", "SHAPE", "Long", "Lon") for c in cols)
        kind = _infer_object_kind(tname, has_geom)
        sname = _safe_sheet_name(f"{rows[0].schema}_{tname}", used_names)
        ws = wb.create_sheet(title=sname)
        full_hdr = cols + diag_cols
        ws.append(full_hdr)
        for ci in range(1, len(full_hdr) + 1):
            c_obj = ws.cell(row=1, column=ci)
            c_obj.fill = FILL_HEADER if ci <= len(cols) else FILL_DIAG
            c_obj.font = FONT_HDR
            c_obj.alignment = Alignment(horizontal="center", vertical="center")
            c_obj.border = THIN_BORDER
        ws.freeze_panes = "B2"

        jump_n = 0
        null_n = 0
        for r in rows:
            _, gs, gl = extract_row_bounds(r.values, tname)
            if gs == "JUMP_LINE":
                jump_n += 1
            elif gs == "SHAPE_NULL":
                null_n += 1
            row_vals = [_format_cell(r.values.get(c)) for c in cols] + [gs, gl, r.file_name, r.line_no]
            ws.append(row_vals)

        for ci in range(1, min(len(full_hdr) + 1, 40)):
            ws.column_dimensions[get_column_letter(ci)].width = min(38, max(12, len(full_hdr[ci - 1]) + 4))

        ws_sum.append([tkey, kind, sname, len(rows), len(cols), jump_n, null_n])
        table_entries.append({"key": tkey, "sheet_name": sname, "columns": cols, "rows": rows})
        emit_progress(45 + 35 * tidx / total_tables, "SQL Export", f"Ghi sheet {sname} ({len(rows):,} dòng)")

    for ci in range(1, len(sum_hdr) + 1):
        ws_sum.column_dimensions[get_column_letter(ci)].width = 24

    out_path = Path(output_xlsx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    emit_progress(88, "SQL Verify", "Kiểm chứng 3 lớp SQL ↔ Excel...")
    verification = verify_excel_matches_sql(table_entries, out_path)
    emit_progress(100, "SQL Export", "Hoàn tất xuất & kiểm chứng 3 lớp.")
    if verification["verified"]:
        emit_log("PASS", "PASS-LOAD-01", "SQL", f"Xuất Excel thành công & PASS 3 lớp: {out_path}")
    else:
        emit_log("ERROR", "ERR-SCHEMA-01", "SQL", f"Kiểm chứng 3 lớp KHÔNG khớp: {out_path}")

    return {
        "output_xlsx": str(out_path),
        "sheet_count": len(table_entries),
        "total_rows": sum(len(e["rows"]) for e in table_entries),
        "verification": verification,
    }
