"""Streaming Zero-Leak PMIS Excel profiler v1.1.0:
- Uses ws.reset_dimensions() + EVN-ICT footer/watermark/total stripping
- Enforces Level-1 physical row ledger on EVERY sheet of EVERY file
- Performs Multi-Hop Parent Coordinate resolution (1..6 hops, Mã thiết bị cha + Mã tìm kiếm cha + CPC backslash paths)
- Detects scrap warehouse paths ('Kho thu hồi' / 'nhập sai (xoá)') & non-operating statuses
- Exports 5-sheet actionable EVN Quarantine Workbook (Rejected_Rows.xlsx)
"""

from __future__ import annotations

import datetime as _dt
from collections import Counter
from pathlib import Path
from typing import Any, Iterator

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .excel_viewer import (
    discover_excel_files,
    find_coord_columns,
    parse_vn_coord_pair,
    read_sheet_stream_with_ledger,
)
from .geometry_builder import MultiHopSpatialIndex, is_warehouse_scrap_path
from .protocol import check_cancelled, emit_log, emit_progress, haversine_m, norm_key

PRIMARY_KEY_CANDIDATES = (
    "ma thiet bi",
    "ma doi tuong",
    "pmis id",
    "mapmis",
    "ma vi tri",
    "ma duong day",
    "ma duon day",
    "ma dz",
    "ma cot dien",
    "ma tram",
    "assetid",
    "id",
)
PARENT_REF_CANDIDATES = ("ma thiet bi cha", "vi tri lap dat", "ma vi tri", "ma cot dien")
SEARCH_ID_CANDIDATES = ("ma tim kiem thiet bi",)
PARENT_SEARCH_CANDIDATES = ("ma tim kiem cha",)
STATUS_CANDIDATES = ("tinh trang van hanh", "trang thai")
NAME_CANDIDATES = ("thiet bi cong trinh", "ten thiet bi", "ten vi tri", "ten cot dien", "ten duong day", "ten doi tuong")

DEFAULT_VN_BOUNDS = {"min_lon": 102.0, "min_lat": 8.0, "max_lon": 110.5, "max_lat": 24.0, "label": "Việt Nam (mặc định)"}


def _distance_to_box_m(lon: float, lat: float, b: dict[str, Any]) -> float:
    clon = min(max(lon, float(b["min_lon"])), float(b["max_lon"]))
    clat = min(max(lat, float(b["min_lat"])), float(b["max_lat"]))
    if clon == lon and clat == lat:
        return 0.0
    return haversine_m(lon, lat, clon, clat)


def _find_col(headers: list[str], candidates: tuple[str, ...]) -> int | None:
    normed = [norm_key(h) for h in headers]
    for cand in candidates:
        for i, nk in enumerate(normed):
            if nk == cand:
                return i
    return None


def _is_pole_sheet(sheet_name: str, headers: list[str]) -> bool:
    ns = norm_key(sheet_name)
    x_idx, y_idx, comb_idx = find_coord_columns(headers)
    has_xy = (x_idx is not None and y_idx is not None) or comb_idx is not None
    return has_xy and any(k in ns for k in ("cot", "vi tri", "pole", "structure"))


def write_rejected_rows_xlsx(
    rejected_rows: list[dict[str, Any]],
    output_xlsx: str | Path,
    ledger_rows: list[dict[str, Any]] | None = None,
) -> str:
    """Write 5-sheet actionable EVN Quarantine Workbook (Rejected_Rows.xlsx)."""
    wb = openpyxl.Workbook()
    fill_blue = PatternFill("solid", fgColor="1E3A8A")
    fill_red = PatternFill("solid", fgColor="991B1B")
    fill_amber = PatternFill("solid", fgColor="92400E")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    def _style_hdr(ws, fill, widths):
        for ci in range(1, len(widths) + 1):
            c = ws.cell(1, ci)
            c.fill = fill
            c.font = font_hdr
            ws.column_dimensions[get_column_letter(ci)].width = widths[ci - 1]
        ws.freeze_panes = "A2"

    # Sheet 0: 00_TONG_HOP_DOI_SOAT
    ws0 = wb.active
    ws0.title = "00_TONG_HOP_DOI_SOAT"
    ws0.append([
        "File", "Sheet", "Header_Row", "Physical_Rows", "PreHeader_Rows",
        "Blank_Rows", "Footer_Watermark_Total", "Data_Rows", "Valid_Or_JoinOK",
        "Warehouse_NonOp", "Rejected_Errors", "Ledger_100Pct_OK",
    ])
    for lr in (ledger_rows or []):
        ws0.append([
            lr.get("file_name", ""),
            lr.get("sheet_name", ""),
            lr.get("header_row", 0),
            lr.get("physical_rows", 0),
            lr.get("preheader_rows", 0),
            lr.get("blank_rows", 0),
            lr.get("footer_rows", 0),
            lr.get("data_rows", 0),
            lr.get("valid_count", 0),
            lr.get("non_op_or_scrap", 0),
            lr.get("rejected_count", 0),
            "PASS" if lr.get("ledger_ok", False) else "FAIL",
        ])
    _style_hdr(ws0, fill_blue, [28, 24, 11, 13, 13, 11, 20, 11, 14, 15, 14, 15])

    detail_hdr = ["Code", "Severity", "File", "Sheet", "Excel_Row", "PMIS_ID", "Reason", "Lon", "Lat", "Raw_Preview"]
    detail_widths = [16, 10, 28, 22, 10, 24, 50, 12, 12, 42]

    s_noll = wb.create_sheet("01_THIEU_TOA_DO_ListNonLatLong")
    s_noll.append(detail_hdr)
    s_key = wb.create_sheet("02_THIEU_TRUNG_MA_PMIS")
    s_key.append(detail_hdr)
    s_oob = wb.create_sheet("03_NGOAI_VUNG_ServiceTerritory")
    s_oob.append(detail_hdr)
    s_dom = wb.create_sheet("04_LOI_DOMAIN_KHO_THU_HOI")
    s_dom.append(detail_hdr)

    for r in rejected_rows:
        code = str(r.get("code", "")).upper()
        reason = str(r.get("reason", ""))
        rl = reason.lower()
        row_vals = [
            r.get("code", ""), r.get("severity", "ERROR"), r.get("file_name", ""), r.get("sheet_name", ""),
            r.get("excel_row", ""), r.get("pmis_id", ""), reason, r.get("lon", ""), r.get("lat", ""), r.get("raw_preview", ""),
        ]
        if code == "ERR-KEY-04":
            s_key.append(row_vals)
        elif code == "ERR-DOM-02" or "kho" in rl or "thu hồi" in rl or "nhập sai" in rl:
            s_dom.append(row_vals)
        elif "thiếu x/y" in rl or "thiếu tọa độ gốc" in rl or "đứt khóa cha" in rl or "không join được" in rl or "không đủ" in rl or "thiếu tọa độ" in rl or "nonlatlong" in rl:
            s_noll.append(row_vals)
        elif code == "ERR-GEO-01":
            s_oob.append(row_vals)
        else:
            s_dom.append(row_vals)

    _style_hdr(s_noll, fill_amber, detail_widths)
    _style_hdr(s_key, fill_red, detail_widths)
    _style_hdr(s_oob, fill_red, detail_widths)
    _style_hdr(s_dom, fill_amber, detail_widths)

    out = Path(output_xlsx)
    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out)
    except PermissionError:
        alt = out.with_name(f"{out.stem}_{_dt.datetime.now().strftime('%H%M%S')}{out.suffix}")
        wb.save(alt)
        emit_log("WARN", "WARN-DOM-03", "Profiler", f"File {out.name} đang mở trong Excel — đã lưu dự phòng sang {alt.name}.")
        out = alt
    return str(out)


def profile_pmis(
    inputs: list[str | Path],
    service_territory_bounds: dict[str, Any] | None = None,
    rejected_xlsx_path: str | Path | None = None,
    cancel_file: str | None = None,
) -> dict[str, Any]:
    """Streaming 100% read-only profiling of PMIS Excel files/folders with exact Zero-Leak ledgers."""
    emit_progress(5, "PMIS Profiler", "Đang quét file Excel PMIS (streaming)...")
    files = discover_excel_files(inputs, exclude_generated=True)
    if not files:
        emit_log("WARN", "WARN-DOM-03", "Profiler", "Không tìm thấy file Excel PMIS (.xls / .xlsx).")
        return {
            "files": [],
            "sheets": [],
            "issues": [],
            "rejected_count": 0,
            "physical_ledger": [],
            "root_cause_summary": [],
            "broken_parent_count": 0,
            "summary": {
                "file_count": 0, "sheet_count": 0, "physical_rows": 0, "total_rows": 0,
                "footer_rows": 0, "blank_rows": 0, "direct_xy_rows": 0, "auto_join_rows": 0,
                "line_rows": 0, "error_count": 0, "warn_count": 0,
                "root_missing_xy_poles": 0, "cascaded_missing_xy_count": 0, "broken_parent_count": 0,
                "all_ledgers_ok": True,
            },
        }

    bounds = service_territory_bounds if service_territory_bounds and "min_lon" in service_territory_bounds else DEFAULT_VN_BOUNDS
    bounds_label = bounds.get("label", "ServiceTerritory") if bounds is DEFAULT_VN_BOUNDS else "ServiceTerritory"

    spatial_idx = MultiHopSpatialIndex()
    issues: list[dict[str, Any]] = []
    rejected_rows: list[dict[str, Any]] = []
    sheet_summaries: list[dict[str, Any]] = []
    pending_join_refs: list[dict[str, Any]] = []  # lightweight tuples for multi-hop Pass 2
    file_rows_counter: Counter[str] = Counter()

    total_physical = total_rows = total_footer = total_blank = 0
    direct_xy_rows = auto_join_rows = line_rows = 0
    error_count = warn_count = 0
    swapped_total = out_of_bounds_total = missing_key_total = dup_key_total = scrap_total = non_op_total = 0

    for fidx, f in enumerate(files, 1):
        check_cancelled(cancel_file)
        emit_progress(10 + 60 * fidx / len(files), "PMIS Profiler", f"Đọc {f.name} ({fidx}/{len(files)})")

        def _process_sheet(ledger: dict[str, Any], row_iter: Iterator[tuple[int, list[str]]]):
            nonlocal total_physical, total_rows, total_footer, total_blank
            nonlocal direct_xy_rows, auto_join_rows, line_rows, error_count, warn_count
            nonlocal swapped_total, out_of_bounds_total, missing_key_total, dup_key_total, scrap_total, non_op_total

            fname = ledger["file_name"]
            sname = ledger["sheet_name"]
            headers: list[str] = ledger["headers"]
            strat = ledger["coord_strategy"]
            if not headers:
                for _ in row_iter:
                    pass
                return

            x_idx, y_idx, comb_idx = find_coord_columns(headers)
            pk_idx = _find_col(headers, PRIMARY_KEY_CANDIDATES)
            parent_idx = _find_col(headers, PARENT_REF_CANDIDATES)
            search_idx = _find_col(headers, SEARCH_ID_CANDIDATES)
            psearch_idx = _find_col(headers, PARENT_SEARCH_CANDIDATES)
            status_idx = _find_col(headers, STATUS_CANDIDATES)
            name_idx = _find_col(headers, NAME_CANDIDATES)
            is_pole = _is_pole_sheet(sname, headers)
            is_ref_sheet = "Danh mục" in strat or norm_key(sname).startswith("dm ") or norm_key(sname) == "matrix"
            is_join_sheet = any(k in strat for k in ("Auto-Join", "Gộp thuộc tính"))
            is_check_pk = pk_idx is not None and not is_ref_sheet

            seen_keys: Counter[str] = Counter()
            sh_missing_pk = sh_dup_pk = sh_swapped = sh_oob = sh_missing_xy = sh_scrap = sh_non_op = 0
            sh_rej = 0

            for excel_row, rvals in row_iter:
                pk_val = rvals[pk_idx] if pk_idx is not None and pk_idx < len(rvals) else ""
                par_val = rvals[parent_idx] if parent_idx is not None and parent_idx < len(rvals) else ""
                sid_val = rvals[search_idx] if search_idx is not None and search_idx < len(rvals) else ""
                psid_val = rvals[psearch_idx] if psearch_idx is not None and psearch_idx < len(rvals) else ""
                st_val = rvals[status_idx] if status_idx is not None and status_idx < len(rvals) else ""
                nm_val = rvals[name_idx] if name_idx is not None and name_idx < len(rvals) else ""
                raw_preview = " | ".join(v for v in rvals[:5] if v)[:120]
                row_is_scrap = is_warehouse_scrap_path(par_val) or is_warehouse_scrap_path(nm_val)
                row_prior_rej = row_is_scrap

                # Scrap warehouse check (e.g., CPC 'Kho thiết bị nhập sai (xoá)\Kho\Kho thu hồi')
                if row_is_scrap:
                    sh_scrap += 1
                    scrap_total += 1
                    sh_rej += 1
                    if len(rejected_rows) < 50000:
                        rejected_rows.append({
                            "code": "WARN-DOM-03", "severity": "WARN", "file_name": fname, "sheet_name": sname,
                            "excel_row": excel_row, "pmis_id": pk_val, "reason": "Kho thu hồi / thiết bị nhập sai (xoá) — không nạp lưới đang vận hành.",
                            "raw_preview": raw_preview,
                        })

                if st_val and any(k in norm_key(st_val) for k in ("khong van hanh", "chua van hanh", "chua su dung")):
                    sh_non_op += 1
                    non_op_total += 1

                # Primary key check
                if is_check_pk:
                    if not pk_val:
                        row_prior_rej = True
                        sh_missing_pk += 1
                        missing_key_total += 1
                        error_count += 1
                        sh_rej += 1
                        if len(rejected_rows) < 50000:
                            rejected_rows.append({
                                "code": "ERR-KEY-04", "severity": "ERROR", "file_name": fname, "sheet_name": sname,
                                "excel_row": excel_row, "pmis_id": "", "reason": f"Trống cột khóa '{headers[pk_idx]}'",
                                "raw_preview": raw_preview,
                            })
                    else:
                        seen_keys[pk_val] += 1
                        if seen_keys[pk_val] == 2:
                            row_prior_rej = True
                            sh_dup_pk += 1
                            dup_key_total += 1
                            error_count += 1
                            sh_rej += 1
                            if len(rejected_rows) < 50000:
                                rejected_rows.append({
                                    "code": "ERR-KEY-04", "severity": "ERROR", "file_name": fname, "sheet_name": sname,
                                    "excel_row": excel_row, "pmis_id": pk_val, "reason": f"Trùng khóa '{headers[pk_idx]}' = {pk_val}",
                                    "raw_preview": raw_preview,
                                })

                # Direct coordinates & node registration
                lon = lat = None
                if x_idx is not None or comb_idx is not None:
                    coord = parse_vn_coord_pair(
                        rvals[x_idx] if x_idx is not None and x_idx < len(rvals) else None,
                        rvals[y_idx] if y_idx is not None and y_idx < len(rvals) else None,
                        rvals[comb_idx] if comb_idx is not None and comb_idx < len(rvals) else None,
                    )
                    if coord:
                        lon, lat, swapped = coord
                        if swapped:
                            sh_swapped += 1
                            swapped_total += 1
                            warn_count += 1
                        dist_m = _distance_to_box_m(lon, lat, bounds)
                        if dist_m > 0.0:
                            sh_oob += 1
                            out_of_bounds_total += 1
                            error_count += 1
                            sh_rej += 1
                            if len(rejected_rows) < 50000:
                                rejected_rows.append({
                                    "code": "ERR-GEO-01", "severity": "ERROR", "file_name": fname, "sheet_name": sname,
                                    "excel_row": excel_row, "pmis_id": pk_val, "reason": f"Ngoài biên {bounds_label} (~{dist_m/1000:.1f} km)",
                                    "lon": round(lon, 6), "lat": round(lat, 6), "raw_preview": raw_preview,
                                })
                            if sh_oob <= 3:
                                issues.append({
                                    "code": "ERR-GEO-01", "severity": "ERROR",
                                    "title": f"{fname} [{sname}] dòng {excel_row} ngoài biên {bounds_label}",
                                    "detail": f"PMIS_ID={pk_val or '(trống)'} · Lệch ~{dist_m/1000:.1f} km ({lon:.4f}, {lat:.4f}).",
                                    "badge_bg": "#FEE2E2", "badge_fg": "#991B1B", "zoom": [round(lon, 6), round(lat, 6)],
                                })
                    elif is_pole:
                        sh_missing_xy += 1
                        error_count += 1
                        sh_rej += 1
                        if len(rejected_rows) < 50000:
                            rejected_rows.append({
                                "code": "ERR-GEO-01", "severity": "ERROR", "file_name": fname, "sheet_name": sname,
                                "excel_row": excel_row, "pmis_id": pk_val, "reason": "Thiếu X/Y hợp lệ (ListNonLatLong).",
                                "raw_preview": raw_preview,
                            })
                elif is_join_sheet and len(pending_join_refs) < 100000:
                    pending_join_refs.append({
                        "file_name": fname, "sheet_name": sname, "excel_row": excel_row,
                        "pmis_id": pk_val, "parent_id": par_val, "parent_search_id": psid_val,
                        "raw_preview": raw_preview, "is_scrap": row_is_scrap, "skip_rej": row_prior_rej,
                    })

                # Register node for Multi-Hop spatial lookup (always index poles incl. blank X/Y so cascade diagnosis works!)
                if pk_val and not is_ref_sheet and (is_pole or lon is not None or par_val or psid_val) and (is_pole or ledger["data_rows"] <= 20000):
                    spatial_idx.register_node(
                        node_id=pk_val,
                        lon=lon,
                        lat=lat,
                        parent_id=par_val,
                        search_id=sid_val,
                        parent_search_id=psid_val,
                        cpc_path=par_val if "\\" in par_val else "",
                        name=nm_val,
                        is_pole=is_pole,
                        sheet_name=sname,
                    )

            row_cnt = ledger["data_rows"]
            total_physical += ledger["physical_rows"]
            total_rows += row_cnt
            total_footer += ledger["footer_rows"]
            total_blank += ledger["blank_rows"]
            file_rows_counter[fname] += row_cnt

            if "X/Y" in strat or "Lat/Lon" in strat:
                direct_xy_rows += row_cnt
            elif is_join_sheet:
                auto_join_rows += row_cnt
            elif "Polyline" in strat:
                line_rows += row_cnt

            if sh_missing_pk > 0:
                issues.append({"code": "ERR-KEY-04", "severity": "ERROR", "title": f"{fname} [{sname}]: {sh_missing_pk} dòng trống khóa {headers[pk_idx]}",
                               "detail": "Đã tách sang 02_THIEU_TRUNG_MA_PMIS.", "badge_bg": "#FEE2E2", "badge_fg": "#991B1B", "zoom": None})
            if sh_dup_pk > 0:
                issues.append({"code": "ERR-KEY-04", "severity": "ERROR", "title": f"{fname} [{sname}]: {sh_dup_pk} mã khóa trùng",
                               "detail": "Cần khử trùng trước khi chạy UPSERT.", "badge_bg": "#FEE2E2", "badge_fg": "#991B1B", "zoom": None})
            if sh_missing_xy > 0:
                issues.append({"code": "ERR-GEO-01", "severity": "ERROR", "title": f"{fname} [{sname}]: {sh_missing_xy} cột thiếu X/Y (ListNonLatLong)",
                               "detail": "Đã tách sang 01_THIEU_TOA_DO_ListNonLatLong.", "badge_bg": "#FEE2E2", "badge_fg": "#991B1B", "zoom": None})
            if sh_swapped > 0:
                issues.append({"code": "WARN-GEO-03", "severity": "WARN", "title": f"{fname} [{sname}]: {sh_swapped} dòng đảo cặp Lat/Lon",
                               "detail": "Đã nhận diện theo miền VN — tự hoán đổi khi nạp.", "badge_bg": "#FEF3C7", "badge_fg": "#92400E", "zoom": None})
            if sh_scrap > 0:
                issues.append({"code": "WARN-DOM-03", "severity": "WARN", "title": f"{fname} [{sname}]: {sh_scrap} dòng thuộc Kho thu hồi / nhập sai",
                               "detail": "Đã tách sang 04_LOI_DOMAIN_KHO_THU_HOI.", "badge_bg": "#FEF3C7", "badge_fg": "#92400E", "zoom": None})

            sheet_summaries.append({
                "key": f"{fname} :: {sname}",
                "file_name": fname,
                "sheet_name": sname,
                "header_row": ledger["header_row"],
                "skipped_rows": ledger.get("skipped_rows", 0),
                "physical_rows": ledger["physical_rows"],
                "preheader_rows": ledger["preheader_rows"],
                "blank_rows": ledger["blank_rows"],
                "footer_rows": ledger["footer_rows"],
                "data_rows": row_cnt,
                "footer_samples": ledger["footer_samples"],
                "ledger_ok": ledger["ledger_ok"],
                "col_count": len(headers),
                "row_count": row_cnt,
                "headers": headers,
                "coord_strategy": strat,
                "common_core_matched": ledger["common_core_matched"],
                "pk_column": headers[pk_idx] if pk_idx is not None else "",
                "loc_ref_column": headers[parent_idx] if parent_idx is not None else "",
                "missing_pk_count": sh_missing_pk,
                "dup_pk_count": sh_dup_pk,
                "swapped_count": sh_swapped,
                "oob_count": sh_oob,
                "missing_xy_count": sh_missing_xy,
                "scrap_count": sh_scrap,
                "non_op_count": sh_non_op,
                "non_op_or_scrap": sh_non_op + sh_scrap,
                "joined_ok_count": 0,
                "joined_miss_count": 0,
                "rejected_count": sh_rej,
                "valid_count": max(0, row_cnt - sh_rej),
            })

        try:
            read_sheet_stream_with_ledger(f, on_sheet_callback=_process_sheet)
        except Exception as exc:
            emit_log("ERROR", "ERR-SCHEMA-01", "Profiler", f"Không mở được {f.name}: {exc}")

    # Pass 2: Resolve Multi-Hop Parent Coordinates (1..6 hops!) + Root-Cause Cascade Grouping
    emit_progress(82, "PMIS Profiler", "Đang giải cây tọa độ đa tầng (Multi-Hop Parent Join)...")
    by_key = {s["key"]: s for s in sheet_summaries}
    hop_stats: Counter[str] = Counter()
    joined_ok_total = joined_miss_total = 0
    root_missing_xy_cascades: dict[str, dict[str, Any]] = {}
    broken_parent_links: list[dict[str, Any]] = []

    for item in pending_join_refs:
        det = spatial_idx.resolve_coord_detailed(
            node_id=item["pmis_id"],
            parent_id=item["parent_id"],
            parent_search_id=item["parent_search_id"],
            cpc_path=item["parent_id"] if "\\" in item["parent_id"] else "",
        )
        sref = by_key.get(f"{item['file_name']} :: {item['sheet_name']}")
        if det["status"] == "OK":
            hops = int(det["hops"])
            hop_stats[f"hop_{hops}"] += 1
            joined_ok_total += 1
            warn_count += 1
            if sref:
                sref["joined_ok_count"] += 1
        else:
            joined_miss_total += 1
            if sref:
                sref["joined_miss_count"] += 1
            if not item.get("is_scrap"):
                if det["status"] == "MISSING_ROOT_XY":
                    rpid = str(det.get("root_pole_id", ""))
                    rname = str(det.get("root_pole_name", ""))
                    grp = root_missing_xy_cascades.setdefault(
                        rpid,
                        {"root_pole_id": rpid, "root_pole_name": rname, "cascaded_count": 0, "by_sheet": Counter()},
                    )
                    grp["cascaded_count"] += 1
                    grp["by_sheet"][item["sheet_name"]] += 1
                    reason = f"Thiếu tọa độ gốc: Vị trí cha '{rname or rpid}' ({rpid}) thiếu X/Y ({det['hops']} tầng)."
                else:
                    broken_parent_links.append(item)
                    mref = str(det.get("missing_ref") or item["parent_id"] or "")
                    reason = f"Đứt khóa cha: không tìm thấy '{mref}' trong cây PMIS — không join được tọa độ."

                if not item.get("skip_rej"):
                    error_count += 1
                    if sref:
                        sref["rejected_count"] += 1
                        sref["valid_count"] = max(0, sref["data_rows"] - sref["rejected_count"])
                    if len(rejected_rows) < 50000:
                        rejected_rows.append({
                            "code": "ERR-GEO-01", "severity": "ERROR", "file_name": item["file_name"], "sheet_name": item["sheet_name"],
                            "excel_row": item["excel_row"], "pmis_id": item["pmis_id"], "reason": reason,
                            "raw_preview": item.get("raw_preview", ""),
                        })

    root_cause_summary = sorted(
        [
            {
                "root_pole_id": v["root_pole_id"],
                "root_pole_name": v["root_pole_name"],
                "cascaded_count": v["cascaded_count"],
                "by_sheet": dict(v["by_sheet"]),
            }
            for v in root_missing_xy_cascades.values()
        ],
        key=lambda x: -x["cascaded_count"],
    )
    for rc in root_cause_summary[:10]:
        sheets_txt = ", ".join(f"{k} ({n})" for k, n in rc["by_sheet"].items())
        issues.append({
            "code": "ERR-GEO-01", "severity": "ERROR",
            "title": f"Nguyên nhân gốc: Vị trí {rc['root_pole_name'] or rc['root_pole_id']} ({rc['root_pole_id']}) thiếu X/Y → kéo theo {rc['cascaded_count']} thiết bị",
            "detail": f"Chỉ cần bổ sung X/Y cho 1 vị trí gốc này sẽ khôi phục: {sheets_txt}.",
            "badge_bg": "#FEE2E2", "badge_fg": "#991B1B", "zoom": None,
        })
    if broken_parent_links:
        sample_bp = ", ".join(f"{x['sheet_name']}::{x['pmis_id'] or x['excel_row']}" for x in broken_parent_links[:4])
        issues.append({
            "code": "ERR-GEO-01", "severity": "ERROR",
            "title": f"Đứt khóa cha (Orphan): {len(broken_parent_links)} thiết bị không tìm thấy cha trong cây PMIS",
            "detail": f"Ví dụ: {sample_bp}. Đã xuất danh sách vào 01_THIEU_TOA_DO_ListNonLatLong.",
            "badge_bg": "#FEE2E2", "badge_fg": "#991B1B", "zoom": None,
        })

    for s in sheet_summaries:
        if s["joined_ok_count"] > 0 or s["joined_miss_count"] > 0:
            issues.append({
                "code": "WARN-JOIN-01", "severity": "WARN",
                "title": f"{s['file_name']} [{s['sheet_name']}]: Multi-Hop Join {s['joined_ok_count']}/{s['joined_ok_count'] + s['joined_miss_count']}",
                "detail": f"Giải tọa độ đa tầng qua '{s['loc_ref_column'] or 'Mã thiết bị cha'}'.",
                "badge_bg": "#FEF3C7", "badge_fg": "#92400E", "zoom": None,
            })

    all_ledgers_ok = all(s["ledger_ok"] for s in sheet_summaries)
    rej_path_out = None
    if rejected_xlsx_path and (rejected_rows or sheet_summaries):
        rej_path_out = write_rejected_rows_xlsx(rejected_rows, rejected_xlsx_path, ledger_rows=sheet_summaries)

    cascaded_missing_xy_total = sum(rc["cascaded_count"] for rc in root_cause_summary)
    emit_progress(100, "PMIS Profiler", "Hoàn tất kiểm định Zero-Leak.")
    emit_log(
        "PASS" if (error_count == 0 and all_ledgers_ok) else "WARN",
        "PASS-CRS-01" if error_count == 0 else "ERR-GEO-01",
        "Profiler",
        f"Quét {len(files)} file ({len(sheet_summaries)} sheet) · Vật lý={total_physical:,} | Dữ liệu={total_rows:,} | Footer/WM={total_footer} | Multi-Hop={dict(hop_stats)} | Cột gốc thiếu X/Y={len(root_cause_summary)} (kéo theo {cascaded_missing_xy_total}) | Đứt khóa cha={len(broken_parent_links)} | Lỗi={error_count} | Ledger100%={all_ledgers_ok}.",
    )

    return {
        "files": [{"file_name": f.name, "file_path": str(f), "row_count": file_rows_counter[f.name]} for f in files],
        "sheets": sheet_summaries,
        "physical_ledger": sheet_summaries,
        "issues": issues,
        "rejected_xlsx": rej_path_out,
        "rejected_count": len(rejected_rows),
        "bounds_used": bounds,
        "pole_index_size": len(spatial_idx.nodes),
        "hop_stats": dict(hop_stats),
        "root_cause_summary": root_cause_summary,
        "broken_parent_count": len(broken_parent_links),
        "summary": {
            "file_count": len(files),
            "sheet_count": len(sheet_summaries),
            "physical_rows": total_physical,
            "total_rows": total_rows,
            "footer_rows": total_footer,
            "blank_rows": total_blank,
            "direct_xy_rows": direct_xy_rows,
            "auto_join_rows": auto_join_rows,
            "line_rows": line_rows,
            "error_count": error_count,
            "warn_count": warn_count,
            "swapped_count": swapped_total,
            "out_of_bounds_count": out_of_bounds_total,
            "missing_key_count": missing_key_total,
            "dup_key_count": dup_key_total,
            "missing_xy_count": sum(s["missing_xy_count"] for s in sheet_summaries),
            "root_missing_xy_poles": len(root_cause_summary),
            "cascaded_missing_xy_count": cascaded_missing_xy_total,
            "broken_parent_count": len(broken_parent_links),
            "scrap_count": scrap_total,
            "non_op_count": non_op_total,
            "joined_ok_count": joined_ok_total,
            "joined_miss_count": joined_miss_total,
            "all_ledgers_ok": all_ledgers_ok,
        },
    }
