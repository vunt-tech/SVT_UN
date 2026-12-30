"""3-Gate Safe Idempotent UN Loader v1.2.6:
- Streaming Zero-Leak reader (ws.reset_dimensions + EVN-ICT footer stripping + Level-1 physical ledger)
- 1->2 Split (SPLIT_ASSEMBLY_JUNCTION -> ElectricAssembly + internal ElectricJunction _BUS)
- N->1 Merge (MERGE_INTO:StructureJunction -> 'Trụ điện 22kV' merged into 'Vị trí 22kV')
- Non-Spatial Object Table loading (StructureJunctionObject / ElectricJunctionObject / EdgeObject)
- MultiHopSpatialIndex (1..6 hops w/ root-cause diagnosis), PHASESNORMAL bitmask, Tap-Connected Polylines, Snap/Split, Auto-Terminals
- Anti-Stacking Radial Offset + JUNCTION_JUNCTION_CONNECTIVITY Associations CSV
- Network Rules Pre-Check + Auto-Disable Topology before Bulk COMMIT
- Retire Lifecycle handling (LOAD_WITH_STATUS / QUARANTINE_SKIP / DELETE_RETIRED reverse-order)
- Persistent File GDB DRY-RUN Map Preview (SVT_Preview.gdb) + 5-sheet Rejected_Rows.xlsx
"""

from __future__ import annotations

import csv
import datetime as _dt
import hashlib
import json
import os
import re
from collections import defaultdict
from pathlib import Path
from typing import Any, Iterator

from .excel_viewer import discover_excel_files, read_sheet_stream_with_ledger
from .geometry_builder import (
    MultiHopSpatialIndex,
    apply_anti_stacking_offset,
    assign_line_endpoint_terminals,
    auto_join_equipment_coords,
    build_tree_ordered_polylines,
    check_within_bounds,
    controlled_snap_and_split,
    get_projection_helper,
    is_warehouse_scrap_path,
    merge_pole_attributes_into_positions,
    parse_phase_bitmask,
    parse_xy_pair,
)
from .mapping_studio import load_and_verify_contract_xlsx
from .pmis_profiler import write_rejected_rows_xlsx
from .protocol import check_cancelled, emit_log, emit_progress, norm_key
from .schema_audit import audit_un_schema

LOAD_ORDER = (
    "StructureJunction",
    "ElectricAssembly",
    "ElectricLine",
    "ElectricDevice",
    "ElectricJunction",
    "StructureJunctionObject",
    "ElectricJunctionObject",
    "StructureEdgeObject",
    "ElectricEdgeObject",
)
REVERSE_DELETE_ORDER = tuple(reversed(LOAD_ORDER))
NON_SPATIAL_CLASSES = {"StructureJunctionObject", "ElectricJunctionObject", "StructureEdgeObject", "ElectricEdgeObject"}
RETIRED_TOKENS = ("khong van hanh", "chua van hanh", "thanh ly", "retired", "da thao do")
SPECIAL_TARGET_FIELDS = {
    "IGNORE",
    "SHAPE@X",
    "SHAPE@Y",
    "SHAPE@XY_STR",
    "JOIN_KEY:MA_VITRI",
    "SEARCH_ID",
    "PARENT_SEARCH_ID",
    "SORT_KEY:STTPMIS",
    "LINE_FROM",
    "LINE_TO",
    "PMIS_ID",
}


def _inputs_signature(excel_inputs: list[str | Path], contract_hash: str, workspace: str) -> str:
    h = hashlib.sha256()
    h.update(f"{workspace}|{contract_hash}".encode("utf-8"))
    for p in sorted(str(Path(x).resolve()) for x in excel_inputs):
        h.update(f"|{p}".encode("utf-8"))
    return h.hexdigest()[:12].upper()


def _safe_int(val: Any, default: int = 0) -> int:
    if val is None:
        return default
    s = str(val).strip()
    if not s:
        return default
    try:
        return int(float(s.replace(",", ".")))
    except ValueError:
        m = re.match(r"^(-?\d+)", s)
        return int(m.group(1)) if m else default


def _coerce_value(raw: str, field_type: str, length: int = 0, field_name: str = "") -> Any:
    if raw is None or str(raw).strip() == "":
        return None
    s = str(raw).strip()
    ft = field_type.lower()
    if field_name.upper() in ("PHASESNORMAL", "PHASESCURRENT") and ft in ("smallinteger", "integer", "long", "short"):
        return parse_phase_bitmask(s)
    if ft in ("smallinteger", "integer", "biginteger", "long", "short"):
        try:
            return int(float(s.replace(",", ".")))
        except ValueError:
            return None
    if ft in ("double", "single", "float"):
        try:
            return float(s.replace(",", "."))
        except ValueError:
            return None
    if ft == "date":
        for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y", "%d/%m/%Y %H:%M:%S", "%d-%m-%Y", "%Y/%m/%d"):
            try:
                return _dt.datetime.strptime(s, fmt)
            except ValueError:
                continue
        return None
    if length and length > 0 and len(s) > length:
        return s[:length]
    return s


def _make_dry_run_receipt(batch_id: str, sig: str) -> str:
    return f"{batch_id}:{sig}"


def _build_domain_lookup(contract: dict[str, Any]) -> dict[tuple[str, str], str]:
    out: dict[tuple[str, str], str] = {}
    for dm in contract.get("domain_mappings", []):
        out[(norm_key(dm.get("domain_name")), norm_key(dm.get("source_value")))] = str(dm.get("target_code", ""))
    return out


def _read_existing_pmis_map(arcpy_mod: Any, fc_path: str, has_pmis_id: bool) -> dict[str, str]:
    if not has_pmis_id:
        return {}
    flds = [f.name.upper() for f in arcpy_mod.ListFields(fc_path)]
    gid_field = "GLOBALID" if "GLOBALID" in flds else None
    read_cols = ["PMIS_ID"] + ([gid_field] if gid_field else [])
    existing: dict[str, str] = {}
    with arcpy_mod.da.SearchCursor(fc_path, read_cols) as cur:
        for row in cur:
            pid = str(row[0] or "").strip()
            if pid:
                existing[pid] = str(row[1]) if gid_field and len(row) > 1 else ""
    return existing


def _is_retired_status(raw_status: str) -> bool:
    ns = norm_key(raw_status)
    return bool(ns) and any(t in ns for t in RETIRED_TOKENS)


def _extract_records_from_contract(
    excel_inputs: list[str | Path],
    contract: dict[str, Any],
    domain_lookup: dict[tuple[str, str], str],
    schema_domains: dict[str, Any],
    schema_classes: dict[str, Any],
    rejected_rows: list[dict[str, Any]],
    retire_mode: str = "LOAD_WITH_STATUS",
) -> tuple[dict[str, list[dict[str, Any]]], list[dict[str, Any]], dict[str, set[str]], list[dict[str, Any]], int, int, int]:
    """Stream enabled sheets per Contract.

    Returns (records_by_class, merge_pole_bodies, retired_to_delete, physical_ledgers, read_total, swap_warns, split_extra_points).
    """
    files = discover_excel_files(excel_inputs, exclude_generated=True)
    routes_by_key = {str(r["source_sheet"]).strip(): r for r in contract.get("sheet_routing", [])}
    sname_counts: dict[str, int] = defaultdict(int)
    for k in routes_by_key:
        sname_counts[k.split("::")[-1].strip()] += 1
    routes_by_sname = {
        k.split("::")[-1].strip(): r
        for k, r in routes_by_key.items()
        if sname_counts[k.split("::")[-1].strip()] == 1
        and k.split("::")[-1].strip().lower() not in ("sheet1", "sheet2", "sheet3")
    }

    fmaps_by_sheet: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for fm in contract.get("field_mappings", []):
        if str(fm.get("target_un_field", "IGNORE")).upper() != "IGNORE":
            fmaps_by_sheet[str(fm["source_sheet"]).strip()].append(fm)

    records_by_class: dict[str, list[dict[str, Any]]] = defaultdict(list)
    merge_pole_bodies: list[dict[str, Any]] = []
    retired_to_delete: dict[str, set[str]] = defaultdict(set)
    physical_ledgers: list[dict[str, Any]] = []
    read_total = swap_warns = split_extra_points = 0
    seen_pmis_by_class: dict[str, set[str]] = defaultdict(set)
    rmode = (retire_mode or "LOAD_WITH_STATUS").upper()

    for f in files:
        def _on_sheet(ledger: dict[str, Any], row_iter: Iterator[tuple[int, list[str]]]):
            nonlocal read_total, swap_warns, split_extra_points
            sname = ledger["sheet_name"]
            full_key = f"{f.name} :: {sname}"
            route = routes_by_key.get(full_key) or routes_by_sname.get(sname)

            if not route or not route.get("enabled") or str(route.get("target_un_class", "")).upper() in ("IGNORE", "NON_SPATIAL_SKIP", ""):
                for _ in row_iter:
                    pass
                physical_ledgers.append(ledger)
                return

            tgt_cls_raw = str(route["target_un_class"])
            is_merge_pole = tgt_cls_raw.startswith("MERGE_INTO:")
            is_split_asm_junc = tgt_cls_raw == "SPLIT_ASSEMBLY_JUNCTION"
            effective_cls = "ElectricAssembly" if is_split_asm_junc else (tgt_cls_raw.split(":", 1)[1] if is_merge_pole else tgt_cls_raw)

            rkey = str(route["source_sheet"]).strip()
            fmaps = fmaps_by_sheet.get(rkey, [])
            cls_meta = schema_classes.get(effective_cls, {})
            cls_fields_meta = {fl["name"].upper(): fl for fl in cls_meta.get("fields", [])}
            missing_target_fields: list[str] = []
            for fm in fmaps:
                tcol = str(fm.get("target_un_field", "")).strip()
                tu = tcol.upper()
                if not tu or tu in SPECIAL_TARGET_FIELDS:
                    continue
                if tu not in cls_fields_meta and tcol not in missing_target_fields:
                    missing_target_fields.append(tcol)
            if missing_target_fields:
                emit_log(
                    "WARN",
                    "WARN-DOM-03",
                    "Mapping",
                    f"Sheet '{sname}' → {effective_cls}: {len(missing_target_fields)} cột đích không tồn tại trong lớp UN đích ({', '.join(missing_target_fields[:6])}).",
                )
            headers = ledger["headers"]
            col_to_idx = {h: i for i, h in enumerate(headers)}
            status_col_idx = next((i for i, h in enumerate(headers) if norm_key(h) in ("tinh trang van hanh", "trang thai")), None)

            for excel_row, rvals in row_iter:
                read_total += 1
                raw_status = rvals[status_col_idx] if status_col_idx is not None and status_col_idx < len(rvals) else ""
                rec: dict[str, Any] = {
                    "target_class": effective_cls,
                    "source_file": f.name,
                    "source_sheet": sname,
                    "excel_row": excel_row,
                    "asset_group": _safe_int(route.get("asset_group"), 0),
                    "asset_type": _safe_int(route.get("asset_type"), 0),
                    "terminal_config": str(route.get("terminal_config") or ""),
                    "attrs": {},
                    "lon": None, "lat": None, "pmis_id": "", "join_key": "",
                    "search_id": "", "parent_search_id": "", "sort_key": None,
                    "line_from": "", "line_from_candidates": [], "line_to": "", "feeder": "", "name": "",
                }
                x_raw = y_raw = xy_str = None
                domain_bad = None

                for fm in fmaps:
                    scol = str(fm.get("source_column", ""))
                    tcol = str(fm.get("target_un_field", ""))
                    ci = col_to_idx.get(scol)
                    if ci is None or ci >= len(rvals):
                        continue
                    val = rvals[ci]
                    tu = tcol.upper()
                    if tu == "SHAPE@X":
                        x_raw = val
                    elif tu == "SHAPE@Y":
                        y_raw = val
                    elif tu == "SHAPE@XY_STR":
                        xy_str = val
                    elif tu == "JOIN_KEY:MA_VITRI":
                        sval = val.strip()
                        if sval:
                            nsc = norm_key(scol)
                            if nsc in ("ma thiet bi cha", "ma vi tri", "ma_vitri") or not rec["join_key"] or "\\" in sval:
                                rec["join_key"] = sval
                    elif tu == "SEARCH_ID":
                        rec["search_id"] = val
                    elif tu == "PARENT_SEARCH_ID":
                        rec["parent_search_id"] = val
                    elif tu == "SORT_KEY:STTPMIS":
                        rec["sort_key"] = val
                    elif tu == "LINE_FROM":
                        sval = val.strip()
                        if sval:
                            nsc = norm_key(scol)
                            prio = 0 if nsc == "tram cap dien" else (1 if nsc == "diem dau" else 2)
                            rec["line_from_candidates"].append((prio, sval))
                    elif tu == "LINE_TO":
                        rec["line_to"] = val
                    elif tu == "PMIS_ID":
                        sval = val.strip()
                        if sval and (not rec["pmis_id"] or norm_key(scol) in ("ma thiet bi", "ma doi tuong", "pmis id", "mapmis")):
                            rec["pmis_id"] = sval
                            rec["attrs"]["PMIS_ID"] = sval
                    else:
                        if tu == "NOTES" and not rec["name"]:
                            rec["name"] = val
                        fmeta = cls_fields_meta.get(tu)
                        if fmeta:
                            dom_name = fmeta.get("domain", "")
                            if dom_name and val.strip():
                                dom_meta = schema_domains.get(dom_name)
                                mapped_code = domain_lookup.get((norm_key(dom_name), norm_key(val)))
                                if mapped_code is not None:
                                    val = mapped_code
                                elif dom_meta and dom_meta.get("domain_type") == "CodedValue":
                                    cvals = dom_meta.get("coded_values", {})
                                    if val not in cvals:
                                        lbl_match = next((k for k, lbl in cvals.items() if norm_key(lbl) == norm_key(val)), None)
                                        if lbl_match is not None:
                                            val = lbl_match
                                        else:
                                            domain_bad = (tcol, dom_name, val)
                            coerced = _coerce_value(val, fmeta["type"], fmeta.get("length", 0), fmeta["name"])
                            fname = fmeta["name"]
                            prev_val = rec["attrs"].get(fname)
                            if fname.upper() in ("NOTES", "GIS_NOTES"):
                                if coerced is not None and str(coerced).strip() != "":
                                    max_len = int(fmeta.get("length", 0) or 0)
                                    if prev_val is not None and str(prev_val).strip() != "":
                                        if str(coerced).strip() not in str(prev_val):
                                            joined = f"{prev_val} | {coerced}"
                                            rec["attrs"][fname] = joined[:max_len] if max_len > 0 else joined
                                    else:
                                        sval = str(coerced)
                                        rec["attrs"][fname] = sval[:max_len] if max_len > 0 else coerced
                            elif coerced is not None or fname not in rec["attrs"]:
                                rec["attrs"][fname] = coerced

                if rec["line_from_candidates"]:
                    ordered_lf: list[str] = []
                    for _, lfv in sorted(rec["line_from_candidates"], key=lambda x: x[0]):
                        if lfv not in ordered_lf:
                            ordered_lf.append(lfv)
                    rec["line_from_candidates"] = ordered_lf
                    rec["line_from"] = ordered_lf[0]

                for fh in ("MA_DUONGDAY", "Mã đường dây", "Mã đườn dây", "Tuyến", "Đường dây"):
                    if fh in col_to_idx and col_to_idx[fh] < len(rvals) and rvals[col_to_idx[fh]]:
                        rec["feeder"] = rvals[col_to_idx[fh]]
                        break

                if not rec["pmis_id"]:
                    rejected_rows.append({
                        "code": "ERR-KEY-04", "severity": "ERROR", "file_name": f.name, "sheet_name": sname,
                        "excel_row": excel_row, "pmis_id": "", "reason": "Trống PMIS_ID (bắt buộc cho UPSERT).",
                        "raw_preview": " | ".join(rvals[:4]),
                    })
                    continue

                # Check explicit DELETE_RETIRED BEFORE scrap-keyword filter so rows with "Thanh lý" in both status & notes still queue for deletion!
                if rmode == "DELETE_RETIRED" and _is_retired_status(raw_status):
                    retired_to_delete[effective_cls].add(rec["pmis_id"])
                    if is_split_asm_junc:
                        retired_to_delete["ElectricJunction"].add(f"{rec['pmis_id']}_BUS")
                    rejected_rows.append({
                        "code": "WARN-DOM-03", "severity": "WARN", "file_name": f.name, "sheet_name": sname,
                        "excel_row": excel_row, "pmis_id": rec["pmis_id"],
                        "reason": f"Thiết bị thanh lý/ngừng VH ('{raw_status}') — đưa vào hàng đợi xóa an toàn.",
                        "raw_preview": " | ".join(rvals[:4]),
                    })
                    continue

                if is_warehouse_scrap_path(rec["join_key"]) or is_warehouse_scrap_path(rec["name"]):
                    rejected_rows.append({
                        "code": "WARN-DOM-03", "severity": "WARN", "file_name": f.name, "sheet_name": sname,
                        "excel_row": excel_row, "pmis_id": rec["pmis_id"],
                        "reason": "Kho thu hồi / thiết bị nhập sai (xoá) — cách ly không nạp lưới vận hành.",
                        "raw_preview": " | ".join(rvals[:4]),
                    })
                    continue

                # Handle non-operating / retired rows per retire_mode
                if _is_retired_status(raw_status) and rmode == "QUARANTINE_SKIP":
                    rejected_rows.append({
                        "code": "WARN-DOM-03", "severity": "WARN", "file_name": f.name, "sheet_name": sname,
                        "excel_row": excel_row, "pmis_id": rec["pmis_id"],
                        "reason": f"Thiết bị '{raw_status}' — bỏ qua theo chế độ QUARANTINE_SKIP.",
                        "raw_preview": " | ".join(rvals[:4]),
                    })
                    continue

                if is_merge_pole:
                    merge_pole_bodies.append(rec)
                    continue

                if rec["pmis_id"] in seen_pmis_by_class[effective_cls]:
                    rejected_rows.append({
                        "code": "ERR-KEY-04", "severity": "ERROR", "file_name": f.name, "sheet_name": sname,
                        "excel_row": excel_row, "pmis_id": rec["pmis_id"],
                        "reason": f"Trùng PMIS_ID '{rec['pmis_id']}' trong cùng batch.",
                        "raw_preview": " | ".join(rvals[:4]),
                    })
                    continue
                seen_pmis_by_class[effective_cls].add(rec["pmis_id"])

                if domain_bad:
                    rejected_rows.append({
                        "code": "ERR-DOM-02", "severity": "ERROR", "file_name": f.name, "sheet_name": sname,
                        "excel_row": excel_row, "pmis_id": rec["pmis_id"],
                        "reason": f"Giá trị '{domain_bad[2]}' không khớp Domain '{domain_bad[1]}' của cột {domain_bad[0]}.",
                        "raw_preview": " | ".join(rvals[:4]),
                    })
                    continue

                if x_raw is not None or y_raw is not None or xy_str is not None:
                    coord = parse_xy_pair(x_raw, y_raw, xy_str)
                    if coord:
                        rec["lon"], rec["lat"], swapped = coord
                        if swapped:
                            swap_warns += 1

                records_by_class[effective_cls].append(rec)

                # 1 -> 2 Split: companion internal busbar ElectricJunction contained inside ElectricAssembly
                if is_split_asm_junc:
                    bus_rec = {
                        "target_class": "ElectricJunction",
                        "source_file": f.name,
                        "source_sheet": sname,
                        "excel_row": excel_row,
                        "asset_group": 0,
                        "asset_type": 0,
                        "terminal_config": "",
                        "attrs": {"PMIS_ID": f"{rec['pmis_id']}_BUS"} if "ElectricJunction" in schema_classes else {},
                        "lon": rec["lon"],
                        "lat": rec["lat"],
                        "pmis_id": f"{rec['pmis_id']}_BUS",
                        "join_key": rec["pmis_id"],
                        "immediate_parent_id": rec["pmis_id"],
                        "search_id": "",
                        "parent_search_id": rec["search_id"],
                        "sort_key": None, "line_from": "", "line_to": "", "feeder": "",
                        "name": f"Busbar {rec['name'] or rec['pmis_id']}",
                        "is_split_child": True,
                    }
                    records_by_class["ElectricJunction"].append(bus_rec)
                    split_extra_points += 1

            physical_ledgers.append(ledger)

        read_sheet_stream_with_ledger(f, on_sheet_callback=_on_sheet)

    return dict(records_by_class), merge_pole_bodies, dict(retired_to_delete), physical_ledgers, read_total, swap_warns, split_extra_points


def _write_associations_csv(
    out_csv: Path,
    written_records: list[dict[str, Any]],
    guid_by_class_pmis: dict[tuple[str, str], str],
    class_full_names: dict[str, str],
    assoc_kind: str = "STRUCTURAL_ATTACHMENT",
) -> int:
    rows: list[list[str]] = []
    for rec in written_records:
        if assoc_kind == "STRUCTURAL_ATTACHMENT":
            parent_pid = rec.get("joined_from_pole")
            if not parent_pid:
                continue
            from_guid = guid_by_class_pmis.get(("StructureJunction", parent_pid))
            to_guid = guid_by_class_pmis.get((rec["target_class"], rec["pmis_id"]))
            if from_guid and to_guid:
                rows.append([
                    class_full_names.get("StructureJunction", "StructureJunction"), from_guid, "0",
                    class_full_names.get(rec["target_class"], rec["target_class"]), to_guid, "0",
                    "Structural Attachment", "1",
                ])
        elif assoc_kind == "CONTAINMENT":
            imm = rec.get("immediate_parent_id")
            if not imm or rec["target_class"] not in ("ElectricDevice", "ElectricJunction"):
                continue
            from_guid = guid_by_class_pmis.get(("ElectricAssembly", imm))
            to_guid = guid_by_class_pmis.get((rec["target_class"], rec["pmis_id"]))
            if from_guid and to_guid:
                rows.append([
                    class_full_names.get("ElectricAssembly", "ElectricAssembly"), from_guid, "0",
                    class_full_names.get(rec["target_class"], rec["target_class"]), to_guid, "0",
                    "Containment", "1",
                ])
        elif assoc_kind == "JUNCTION_JUNCTION_CONNECTIVITY":
            anc = rec.get("anchor_junction_id")
            if not anc:
                continue
            # Match anchor across ElectricDevice / ElectricJunction / ElectricAssembly
            from_guid = None
            from_cls = None
            for cand_cls in ("ElectricDevice", "ElectricJunction", "ElectricAssembly"):
                g = guid_by_class_pmis.get((cand_cls, anc))
                if g:
                    from_guid, from_cls = g, cand_cls
                    break
            to_guid = guid_by_class_pmis.get((rec["target_class"], rec["pmis_id"]))
            if from_guid and to_guid and from_guid != to_guid:
                rows.append([
                    class_full_names.get(from_cls, from_cls), from_guid, "0",
                    class_full_names.get(rec["target_class"], rec["target_class"]), to_guid, "0",
                    "Junction Junction Connectivity", "1",
                ])
    if not rows:
        return 0
    with open(out_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["FromClass", "FromGlobalID", "FromTerminalID", "ToClass", "ToGlobalID", "ToTerminalID", "AssociationType", "IsContentVisible"])
        w.writerows(rows)
    return len(rows)


def _export_preview_file_gdb(
    arcpy_mod: Any,
    out_base: Path,
    ds_sr: Any,
    recs_by_class: dict[str, list[dict[str, Any]]],
    offset_links: list[dict[str, Any]],
    batch_id: str,
) -> str | None:
    """Persist DRY-RUN geometry into SVT_Preview.gdb so ArcGIS Pro C# LayerFactory can render it on MapView.Active."""
    prev_dir = out_base / "preview"
    prev_dir.mkdir(parents=True, exist_ok=True)
    gdb_name = "SVT_Preview.gdb"
    gdb_path = prev_dir / gdb_name
    try:
        if gdb_path.exists():
            arcpy_mod.management.Delete(str(gdb_path))
    except Exception:
        gdb_name = f"SVT_Preview_{batch_id}.gdb"
        gdb_path = prev_dir / gdb_name
    try:
        arcpy_mod.management.CreateFileGDB(str(prev_dir), gdb_name)
        gstr = str(gdb_path)

        # 1. Poles
        poles = [r for r in recs_by_class.get("StructureJunction", []) if r.get("x") is not None]
        if poles:
            fc = os.path.join(gstr, "Preview_Poles")
            arcpy_mod.management.CreateFeatureclass(gstr, "Preview_Poles", "POINT", spatial_reference=ds_sr)
            arcpy_mod.management.AddFields(fc, [["PMIS_ID", "TEXT", "PMIS_ID", 64], ["NAME_NOTE", "TEXT", "NAME_NOTE", 128]])
            with arcpy_mod.da.InsertCursor(fc, ["PMIS_ID", "NAME_NOTE", "SHAPE@XY"]) as cur:
                for p in poles:
                    note = str(p.get("attrs", {}).get("NOTES") or p.get("name", ""))[:128]
                    cur.insertRow([p["pmis_id"][:64], note, (float(p["x"]), float(p["y"]))])

        # 2. Devices / Assemblies / Junctions
        devs = []
        for cn in ("ElectricAssembly", "ElectricDevice", "ElectricJunction"):
            devs.extend([r for r in recs_by_class.get(cn, []) if r.get("x") is not None])
        if devs:
            fc = os.path.join(gstr, "Preview_Devices")
            arcpy_mod.management.CreateFeatureclass(gstr, "Preview_Devices", "POINT", spatial_reference=ds_sr)
            arcpy_mod.management.AddFields(fc, [
                ["PMIS_ID", "TEXT", "PMIS_ID", 64], ["UN_CLASS", "TEXT", "UN_CLASS", 32],
                ["TERM_CFG", "TEXT", "TERM_CFG", 16], ["OFFSET_M", "DOUBLE", "OFFSET_M", None],
                ["NAME_NOTE", "TEXT", "NAME_NOTE", 128],
            ])
            with arcpy_mod.da.InsertCursor(fc, ["PMIS_ID", "UN_CLASS", "TERM_CFG", "OFFSET_M", "NAME_NOTE", "SHAPE@XY"]) as cur:
                for d in devs:
                    note = str(d.get("attrs", {}).get("NOTES") or d.get("name", ""))[:128]
                    cur.insertRow([
                        d["pmis_id"][:64], d["target_class"][:32], str(d.get("terminal_config", ""))[:16],
                        float(d.get("offset_m", 0.0)), note, (float(d["x"]), float(d["y"])),
                    ])

        # 3. Synthesized Lines
        lines = [r for r in recs_by_class.get("ElectricLine", []) if r.get("coords_xy") and len(r["coords_xy"]) >= 2]
        if lines:
            fc = os.path.join(gstr, "Preview_Lines")
            arcpy_mod.management.CreateFeatureclass(gstr, "Preview_Lines", "POLYLINE", spatial_reference=ds_sr)
            arcpy_mod.management.AddFields(fc, [
                ["PMIS_ID", "TEXT", "PMIS_ID", 64], ["JUMP_LINE", "TEXT", "JUMP_LINE", 8],
                ["FROM_TERM", "SHORT", "FROM_TERM", None], ["TO_TERM", "SHORT", "TO_TERM", None],
                ["NAME_NOTE", "TEXT", "NAME_NOTE", 128],
            ])
            with arcpy_mod.da.InsertCursor(fc, ["PMIS_ID", "JUMP_LINE", "FROM_TERM", "TO_TERM", "NAME_NOTE", "SHAPE@"]) as cur:
                for ln in lines:
                    arr = arcpy_mod.Array([arcpy_mod.Point(x, y) for x, y in ln["coords_xy"]])
                    note = str(ln.get("attrs", {}).get("NOTES") or ln.get("name", ""))[:128]
                    cur.insertRow([
                        ln["pmis_id"][:64], "YES" if ln.get("jump_line") else "NO",
                        ln.get("from_terminal_id"), ln.get("to_terminal_id"), note, arcpy_mod.Polyline(arr, ds_sr),
                    ])

        # 4. Anti-Stacking Offset Spider-Leg Links
        if offset_links:
            fc = os.path.join(gstr, "Preview_Offset_Links")
            arcpy_mod.management.CreateFeatureclass(gstr, "Preview_Offset_Links", "POLYLINE", spatial_reference=ds_sr)
            arcpy_mod.management.AddFields(fc, [["PMIS_ID", "TEXT", "PMIS_ID", 64], ["ANCHOR_ID", "TEXT", "ANCHOR_ID", 64]])
            with arcpy_mod.da.InsertCursor(fc, ["PMIS_ID", "ANCHOR_ID", "SHAPE@"]) as cur:
                for lk in offset_links:
                    fx, fy = lk["from_xy"]
                    tx, ty = lk["to_xy"]
                    arr = arcpy_mod.Array([arcpy_mod.Point(fx, fy), arcpy_mod.Point(tx, ty)])
                    cur.insertRow([lk["pmis_id"][:64], lk["anchor_id"][:64], arcpy_mod.Polyline(arr, ds_sr)])
        return gstr
    except Exception as exc:
        emit_log("WARN", "WARN-DOM-03", "Preview", f"Không tạo được SVT_Preview.gdb: {exc}")
        return None


def _precheck_rules_coverage(
    recs_by_class: dict[str, list[dict[str, Any]]],
    rules_summary: dict[str, Any] | None,
) -> list[str]:
    if not rules_summary or rules_summary.get("total_rules", 0) == 0:
        return ["UN đích hiện có 0 Network Rules — ValidateTopology có thể báo Rule Violation."]
    covered = {(c, str(ag), str(at)) for c, ag, at in rules_summary.get("covered_ag_at", [])}
    missing: set[str] = set()
    for cname, recs in recs_by_class.items():
        if cname in NON_SPATIAL_CLASSES:
            continue
        for r in recs[:50]:
            tup = (cname, str(r["asset_group"]), str(r["asset_type"]))
            if tup not in covered:
                missing.add(f"{cname}[AG={r['asset_group']},AT={r['asset_type']}]")
    return sorted(missing)


def _find_un_associations_table(
    arcpy_mod: Any,
    workspace: str,
    class_full_names: dict[str, str],
    domains: dict[str, Any] | list[str] | None = None,
) -> str | None:
    prefixes = [""]
    for fn in class_full_names.values():
        if "." in fn:
            p = fn.split(".", 1)[0] + "."
            if p not in prefixes:
                prefixes.append(p)

    # 1. O(1) lookup via '<UnName>_<id>_AssociationStatus' system domain name (avoids 34x Exists loop on remote SDE!)
    domain_names: list[str] = []
    if isinstance(domains, dict):
        domain_names = [str(k) for k in domains.keys()]
    elif isinstance(domains, (list, tuple, set)):
        domain_names = [str(k) for k in domains]
    else:
        try:
            domain_names = [d.name for d in (arcpy_mod.da.ListDomains(workspace) or [])]
        except Exception:
            domain_names = []

    for dname in domain_names:
        m = re.search(r"_(\d+)_AssociationStatus$", dname, re.I)
        if m:
            nid = m.group(1)
            for pref in prefixes:
                cand = os.path.join(workspace, f"{pref}UN_{nid}_Associations")
                try:
                    if arcpy_mod.Exists(cand):
                        return cand
                except Exception:
                    continue

    # 2. Fallback: ListTables wildcard scan
    old_ws = arcpy_mod.env.workspace
    try:
        arcpy_mod.env.workspace = workspace
        for tbl in arcpy_mod.ListTables("*Associations*") or []:
            if "element" not in tbl.lower():
                return os.path.join(workspace, tbl)
    except Exception:
        pass
    finally:
        arcpy_mod.env.workspace = old_ws

    # 3. Local GDB-only numeric fallback (never scan range over remote .sde WAN/LAN)
    if not str(workspace).lower().endswith(".sde"):
        for pref in prefixes:
            for nid in range(1, 15):
                cand = os.path.join(workspace, f"{pref}UN_{nid}_Associations")
                try:
                    if arcpy_mod.Exists(cand):
                        return cand
                except Exception:
                    continue
    return None


def run_un_load(
    workspace: str,
    excel_inputs: list[str | Path],
    contract_path: str | Path,
    mode: str = "DRY_RUN",
    snap_tolerance_m: float = 0.50,
    update_attributes_only: bool = False,
    anti_stacking_mode: str = "RADIAL_OFFSET",
    offset_radius_m: float = 0.85,
    auto_disable_topology: bool = True,
    retire_mode: str = "LOAD_WITH_STATUS",
    export_preview_gdb: bool = True,
    subnetwork_controllers_csv: str | None = None,
    out_dir: str | Path | None = None,
    cancel_file: str | None = None,
    dry_run_receipt: str | None = None,
    schema_audit_cache: dict[str, Any] | None = None,
) -> dict[str, Any]:
    import arcpy

    mode_u = (mode or "DRY_RUN").upper()
    batch_id = f"SVT-{_dt.datetime.now().strftime('%Y%m%d-%H%M%S')}"
    out_base = Path(out_dir) if out_dir else Path(os.environ.get("LOCALAPPDATA", ".")) / "SVT_UN" / "output"
    out_base.mkdir(parents=True, exist_ok=True)

    # STEP 1: Gates (COMMIT ALWAYS runs fresh live audit; DRY_RUN may reuse matching schema_audit_cache)
    emit_progress(8, "Step 1/6 · Gates", "Kiểm định Schema UN, Rules & chữ ký Contract...")
    use_cached = (
        mode_u == "DRY_RUN"
        and isinstance(schema_audit_cache, dict)
        and str(schema_audit_cache.get("workspace", "")).lower() == str(workspace).lower()
        and isinstance(schema_audit_cache.get("catalog"), dict)
        and bool(schema_audit_cache.get("feature_dataset"))
    )
    audit = schema_audit_cache if use_cached else audit_un_schema(workspace)
    contract = load_and_verify_contract_xlsx(contract_path)

    if mode_u == "COMMIT":
        if not audit.get("schema_ready"):
            raise RuntimeError("ERR-SCHEMA-01: UN đích chưa đạt chuẩn (Subtype/Domain/Tiers). Đã chặn COMMIT.")
        if not contract.get("hash_valid"):
            raise RuntimeError("ERR-SCHEMA-01: Contract Excel đã bị sửa đổi sau khi ký (Hash không khớp). Đã chặn COMMIT.")
        if not contract.get("contract_signed"):
            raise RuntimeError("ERR-SCHEMA-01: Contract chưa được ký duyệt đầy đủ. Đã chặn COMMIT.")
        expected_sig = _inputs_signature(excel_inputs, contract["contract_hash"], workspace)
        if not dry_run_receipt or not dry_run_receipt.endswith(f":{expected_sig}"):
            raise RuntimeError("ERR-SCHEMA-01: Chưa chạy DRY-RUN cho phiên Contract & dữ liệu hiện tại. Đã chặn COMMIT.")

    check_cancelled(cancel_file)

    # STEP 2: Extract & Normalize per Contract
    emit_progress(22, "Step 2/6 · Extract", "Đọc Excel PMIS theo Contract (streaming Zero-Leak + 1→2 Split)...")
    rejected_rows: list[dict[str, Any]] = []
    schema_classes = audit["catalog"]["classes"]
    schema_domains = audit["catalog"]["domains"]
    dom_lookup = _build_domain_lookup(contract)
    recs_by_class, merge_pole_bodies, retired_to_delete, physical_ledgers, read_total, swap_warns, split_extra_points = _extract_records_from_contract(
        excel_inputs, contract, dom_lookup, schema_domains, schema_classes, rejected_rows, retire_mode=retire_mode
    )
    if swap_warns > 0:
        emit_log("WARN", "WARN-GEO-03", "Loader", f"Đã tự động hoán đổi {swap_warns} cặp tọa độ Lat/Lon theo miền Việt Nam.")

    merged_pole_rows = 0
    if merge_pole_bodies:
        poles_list = recs_by_class.get("StructureJunction", [])
        poles_list, merged_cnt = merge_pole_attributes_into_positions(poles_list, merge_pole_bodies)
        recs_by_class["StructureJunction"] = poles_list
        merged_pole_rows = len(merge_pole_bodies)
        emit_log(
            "INFO" if merged_cnt == merged_pole_rows else "WARN",
            "INF-INIT-00" if merged_cnt == merged_pole_rows else "WARN-JOIN-01",
            "PoleMerge",
            f"Đã gộp {merged_cnt}/{merged_pole_rows} dòng Trụ điện vào Vị trí cha.",
        )

    # Pre-check Network Rules coverage
    rule_warnings = _precheck_rules_coverage(recs_by_class, audit["catalog"].get("rules_summary"))
    if rule_warnings:
        emit_log("WARN", "WARN-DOM-03", "Rules", f"Cảnh báo Network Rules ({len(rule_warnings)}): {', '.join(rule_warnings[:3])}")

    check_cancelled(cancel_file)

    # STEP 3: Spatial Synthesis with MultiHopSpatialIndex (1..6 hops)
    emit_progress(40, "Step 3/6 · Multi-Hop", "Multi-Hop Auto-Join X/Y, check ServiceTerritory & dựng Polyline Z...")
    bounds = audit.get("service_territory_bounds")
    poles_all = recs_by_class.get("StructureJunction", [])
    poles_valid: list[dict[str, Any]] = []
    spatial_idx = MultiHopSpatialIndex()

    cached_wkid = int(audit.get("spatial_reference", {}).get("wkid") or 0)
    if mode_u == "DRY_RUN" and cached_wkid > 0:
        ds_sr = arcpy.SpatialReference(cached_wkid)
    else:
        ds_sr = arcpy.Describe(audit["feature_dataset"]).spatialReference
    proj_xy, proj_back_4326, datum_tx = get_projection_helper(arcpy, ds_sr)
    if datum_tx:
        emit_log("INFO", "INF-INIT-00", "Project", f"Áp dụng phép chuyển Datum tự động: {datum_tx}")

    if not update_attributes_only:
        for p in poles_all:
            if p.get("lon") is None or p.get("lat") is None:
                spatial_idx.register_node(
                    node_id=p["pmis_id"], lon=None, lat=None,
                    parent_id=p.get("join_key", ""), search_id=p.get("search_id", ""),
                    parent_search_id=p.get("parent_search_id", ""),
                    cpc_path=p.get("join_key", "") if "\\" in p.get("join_key", "") else "",
                    name=p.get("name", ""), is_pole=True, sheet_name=p.get("source_sheet", ""),
                )
                rejected_rows.append({
                    "code": "ERR-GEO-01", "severity": "ERROR", "file_name": p["source_file"], "sheet_name": p["source_sheet"],
                    "excel_row": p["excel_row"], "pmis_id": p["pmis_id"], "reason": "Cột thiếu tọa độ X/Y (ListNonLatLong).",
                })
                continue
            ok_b, dist_m = check_within_bounds(p["lon"], p["lat"], bounds)
            if not ok_b:
                rejected_rows.append({
                    "code": "ERR-GEO-01", "severity": "ERROR", "file_name": p["source_file"], "sheet_name": p["source_sheet"],
                    "excel_row": p["excel_row"], "pmis_id": p["pmis_id"], "reason": f"Ngoài biên ServiceTerritory (~{dist_m/1000:.1f} km).",
                    "lon": p["lon"], "lat": p["lat"],
                })
                continue
            poles_valid.append(p)
            spatial_idx.register_node(
                node_id=p["pmis_id"], lon=p["lon"], lat=p["lat"],
                parent_id=p.get("join_key", ""), search_id=p.get("search_id", ""),
                parent_search_id=p.get("parent_search_id", ""),
                cpc_path=p.get("join_key", "") if "\\" in p.get("join_key", "") else "",
                name=p.get("name", ""), is_pole=True, sheet_name=p.get("source_sheet", ""),
            )
        recs_by_class["StructureJunction"] = poles_valid

        # Multi-batch fallback: seed MultiHopSpatialIndex with existing StructureJunction poles already in UN
        poles_for_lines = list(poles_valid)
        has_dependent = any(recs_by_class.get(cn) for cn in ("ElectricAssembly", "ElectricDevice", "ElectricJunction", "ElectricLine"))
        sj_meta = schema_classes.get("StructureJunction")
        if has_dependent and sj_meta and int(sj_meta.get("count", 0)) > 0:
            sj_fmap = {f["name"].upper(): f["name"] for f in sj_meta.get("fields", [])}
            if "PMIS_ID" in sj_fmap:
                batch_pole_ids = {p["pmis_id"] for p in poles_valid}
                existing_pole_cnt = 0
                try:
                    with arcpy.da.SearchCursor(sj_meta["catalog_path"], [sj_fmap["PMIS_ID"], "SHAPE@XY"]) as pcur:
                        for pid_v, xy in pcur:
                            pid_s = str(pid_v or "").strip()
                            if not pid_s or pid_s in batch_pole_ids or not xy or xy[0] is None or xy[1] is None:
                                continue
                            lon_e, lat_e = proj_back_4326(float(xy[0]), float(xy[1]))
                            spatial_idx.register_node(
                                node_id=pid_s,
                                lon=lon_e,
                                lat=lat_e,
                                is_pole=True,
                                sheet_name="StructureJunction(existing)",
                            )
                            poles_for_lines.append({
                                "pmis_id": pid_s,
                                "lon": lon_e,
                                "lat": lat_e,
                                "name": pid_s,
                                "feeder": "",
                                "sort_key": None,
                            })
                            existing_pole_cnt += 1
                    if existing_pole_cnt > 0:
                        emit_log("INFO", "INF-INIT-00", "MultiBatch", f"Đã nạp bổ sung {existing_pole_cnt} Cột sẵn có trong UN vào bộ chỉ mục Multi-Hop.")
                except Exception as exc:
                    emit_log("WARN", "WARN-DOM-03", "MultiBatch", f"Không đọc được Cột sẵn có trong StructureJunction: {exc}")

        for cname in ("ElectricAssembly", "ElectricDevice", "ElectricJunction"):
            for eq in recs_by_class.get(cname, []):
                spatial_idx.register_node(
                    node_id=eq["pmis_id"], lon=eq.get("lon"), lat=eq.get("lat"),
                    parent_id=eq.get("join_key", ""), search_id=eq.get("search_id", ""),
                    parent_search_id=eq.get("parent_search_id", ""),
                    cpc_path=eq.get("join_key", "") if "\\" in eq.get("join_key", "") else "",
                    name=eq.get("name", ""), is_pole=False, sheet_name=eq.get("source_sheet", ""),
                )

        joined_total = 0
        for cls_name in ("ElectricAssembly", "ElectricDevice", "ElectricJunction"):
            if cls_name not in recs_by_class:
                continue
            resolved, unmatched, jcnt = auto_join_equipment_coords(recs_by_class[cls_name], spatial_idx)
            joined_total += jcnt
            for u in unmatched:
                if u.get("is_split_child"):
                    split_extra_points = max(0, split_extra_points - 1)
                    continue
                diag = spatial_idx.resolve_coord_detailed(
                    node_id=str(u.get("pmis_id", "")),
                    parent_id=str(u.get("join_key", "")),
                    parent_search_id=str(u.get("parent_search_id", "")),
                    cpc_path=str(u.get("join_key", "")) if "\\" in str(u.get("join_key", "")) else "",
                )
                if diag["status"] == "MISSING_ROOT_XY":
                    rpid = diag.get("root_pole_id", "")
                    rname = diag.get("root_pole_name", "")
                    reason = f"Thiếu tọa độ gốc: Vị trí cha '{rname or rpid}' ({rpid}) thiếu X/Y ({diag['hops']} tầng)."
                else:
                    mref = diag.get("missing_ref") or u.get("join_key", "")
                    reason = f"Đứt khóa cha: không tìm thấy '{mref}' trong cây PMIS — không join được tọa độ."
                rejected_rows.append({
                    "code": "ERR-GEO-01", "severity": "ERROR", "file_name": u["source_file"], "sheet_name": u["source_sheet"],
                    "excel_row": u["excel_row"], "pmis_id": u["pmis_id"], "reason": reason,
                })
            valid_eq: list[dict[str, Any]] = []
            for eq in resolved:
                ok_b, dist_m = check_within_bounds(eq["lon"], eq["lat"], bounds)
                if not ok_b:
                    if eq.get("is_split_child"):
                        split_extra_points = max(0, split_extra_points - 1)
                        continue
                    rejected_rows.append({
                        "code": "ERR-GEO-01", "severity": "ERROR", "file_name": eq["source_file"], "sheet_name": eq["source_sheet"],
                        "excel_row": eq["excel_row"], "pmis_id": eq["pmis_id"],
                        "reason": f"Ngoài biên ServiceTerritory (~{dist_m/1000:.1f} km).",
                        "lon": eq["lon"], "lat": eq["lat"],
                    })
                else:
                    valid_eq.append(eq)
            recs_by_class[cls_name] = valid_eq
        if joined_total > 0:
            emit_log("WARN", "WARN-JOIN-01", "Loader", f"Đã Multi-Hop Auto-Join tọa độ cho {joined_total} thiết bị/trạm từ cây Vị trí.")

        if "ElectricLine" in recs_by_class:
            res_lines, unres_lines = build_tree_ordered_polylines(recs_by_class["ElectricLine"], poles_for_lines)
            tap_cnt = sum(1 for ln in res_lines if ln.get("tap_connected"))
            if tap_cnt > 0:
                emit_log("INFO", "INF-INIT-00", "LineTap", f"Đã tự động đấu nối {tap_cnt} nhánh rẽ vào cột rẽ nhánh trên tuyến cha.")
            for ul in unres_lines:
                rejected_rows.append({
                    "code": "ERR-GEO-01", "severity": "ERROR", "file_name": ul["source_file"], "sheet_name": ul["source_sheet"],
                    "excel_row": ul["excel_row"], "pmis_id": ul["pmis_id"], "reason": "Không đủ ≥ 2 cột để dựng Polyline Z.",
                })
            recs_by_class["ElectricLine"] = res_lines

    check_cancelled(cancel_file)

    # STEP 4: Dynamic Projection + Snapping/Splitting + Auto Terminals + Anti-Stacking Radial Offset
    emit_progress(58, "Step 4/6 · Snap & Terminals", "Project động, Snap/Split, gán Terminal & tách chồng điểm...")

    snap_warns: list[dict[str, Any]] = []
    offset_links: list[dict[str, Any]] = []
    offset_count = assigned_terminals = split_extra_segments = 0

    if not update_attributes_only:
        proj_points: list[dict[str, Any]] = []
        for cname in ("StructureJunction", "ElectricAssembly", "ElectricDevice", "ElectricJunction"):
            for rec in recs_by_class.get(cname, []):
                x, y = proj_xy(rec["lon"], rec["lat"])
                rec["x"], rec["y"] = x, y
                proj_points.append(rec)

        proj_lines: list[dict[str, Any]] = []
        for ln in recs_by_class.get("ElectricLine", []):
            ln["coords_xy"] = [proj_xy(lon, lat) for lon, lat in ln["coords_wgs84"]]
            proj_lines.append(ln)

        orig_line_cnt = len(proj_lines)
        snapped_pts, final_lines, snap_warns, snap_rejs = controlled_snap_and_split(
            proj_points, proj_lines, tolerance_m=snap_tolerance_m, split_inline=True
        )
        split_extra_segments = max(0, len(final_lines) - orig_line_cnt)
        pt_by_id = {pt["pmis_id"]: pt for pt in snapped_pts}
        rejected_pid = {r["pmis_id"] for r in snap_rejs}
        for sr in snap_rejs:
            src_pt = pt_by_id.get(sr["pmis_id"], {})
            if src_pt.get("is_split_child"):
                split_extra_points = max(0, split_extra_points - 1)
                continue
            rejected_rows.append({
                "code": sr["code"], "severity": "ERROR",
                "file_name": src_pt.get("source_file", ""),
                "sheet_name": src_pt.get("source_sheet", ""),
                "excel_row": src_pt.get("excel_row", ""),
                "pmis_id": sr["pmis_id"], "reason": sr["detail"],
            })
        valid_pts = [pt for pt in snapped_pts if pt["pmis_id"] not in rejected_pid]

        # Assign integer FROMDEVICETERMINAL / TODEVICETERMINAL BEFORE radial offset shifts non-anchor devices!
        final_lines, assigned_terminals = assign_line_endpoint_terminals(
            final_lines, valid_pts, terminal_configs=audit["catalog"].get("terminal_configs")
        )

        # Anti-Stacking Radial Offset + Connectivity spider-leg links
        offset_pts, offset_links, offset_count = apply_anti_stacking_offset(
            valid_pts, radius_m=offset_radius_m, mode=anti_stacking_mode
        )
        if offset_count > 0:
            emit_log("INFO", "INF-INIT-00", "AntiStack", f"Đã tách bán kính {offset_radius_m:.2f}m cho {offset_count} điểm chồng lấn (+ Connectivity links).")

        rebuilt: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for pt in offset_pts:
            rebuilt[pt["target_class"]].append(pt)
        rebuilt["ElectricLine"] = final_lines
        # Preserve non-spatial object records untouched!
        for nsc in NON_SPATIAL_CLASSES:
            if nsc in recs_by_class:
                rebuilt[nsc] = recs_by_class[nsc]
        recs_by_class = dict(rebuilt)
        if snap_warns:
            emit_log("WARN", "WARN-SNAP-02", "Snap", f"Đã bắt dính {len(snap_warns)} thiết bị trong ngưỡng ≤ {snap_tolerance_m:.2f}m.")

    check_cancelled(cancel_file)

    # STEP 5: DRY-RUN (+ Preview GDB) OR COMMIT (Auto-Disable Topology + arcpy.da.Editor)
    per_class_stats: dict[str, dict[str, int]] = {}
    inserted_total = updated_total = deleted_retired_count = removed_retired_assocs = 0
    skipped_total = merged_pole_rows
    assoc_attach_count = assoc_contain_count = assoc_conn_count = 0
    controllers_imported = False
    topology_disabled = False
    preview_gdb_path = None
    guid_by_class_pmis: dict[tuple[str, str], str] = {}
    class_full_names = {k: v["full_name"] for k, v in schema_classes.items()}

    if mode_u == "DRY_RUN":
        emit_progress(78, "Step 5/6 · DRY-RUN", "Đối soát UPSERT chỉ-đọc & dựng SVT_Preview.gdb...")
        for cname in LOAD_ORDER:
            recs = recs_by_class.get(cname, [])
            if not recs:
                continue
            cinfo = schema_classes.get(cname)
            if not cinfo:
                skipped_total += len(recs)
                per_class_stats[cname] = {"inserted": 0, "updated": 0, "skipped": len(recs)}
                continue
            has_pid = any(f["name"].upper() == "PMIS_ID" for f in cinfo["fields"])
            is_spatial = bool(cinfo.get("is_spatial", cname not in NON_SPATIAL_CLASSES))
            existing = {} if int(cinfo.get("count", -1)) == 0 else _read_existing_pmis_map(arcpy, cinfo["catalog_path"], has_pid)
            if update_attributes_only and is_spatial:
                upd = sum(1 for r in recs if r["pmis_id"] in existing)
                skp = len(recs) - upd
                updated_total += upd
                skipped_total += skp
                per_class_stats[cname] = {"inserted": 0, "updated": upd, "skipped": skp}
            else:
                ins = sum(1 for r in recs if r["pmis_id"] not in existing)
                upd = len(recs) - ins
                inserted_total += ins
                updated_total += upd
                per_class_stats[cname] = {"inserted": ins, "updated": upd, "skipped": 0}
        if retired_to_delete and retire_mode.upper() == "DELETE_RETIRED":
            for cname in REVERSE_DELETE_ORDER:
                pids_del = retired_to_delete.get(cname)
                if not pids_del:
                    continue
                cinfo = schema_classes.get(cname)
                if not cinfo:
                    continue
                has_pid = any(f["name"].upper() == "PMIS_ID" for f in cinfo["fields"])
                cur_map = {} if int(cinfo.get("count", -1)) == 0 else _read_existing_pmis_map(arcpy, cinfo["catalog_path"], has_pid)
                deleted_retired_count += sum(1 for pid in pids_del if pid in cur_map)
            if deleted_retired_count > 0:
                emit_log(
                    "INFO",
                    "INF-INIT-00",
                    "RetireSync",
                    f"DRY-RUN: dự kiến gỡ Association và xóa an toàn {deleted_retired_count} đối tượng thanh lý đang tồn tại trong UN.",
                )
        if export_preview_gdb and not update_attributes_only:
            preview_gdb_path = _export_preview_file_gdb(arcpy, out_base, ds_sr, recs_by_class, offset_links, batch_id)
    else:
        un_path = audit.get("un_path")
        if auto_disable_topology and un_path:
            try:
                arcpy.un.DisableNetworkTopology(un_path)
                topology_disabled = True
                emit_log("INFO", "INF-INIT-00", "Topology", "Đã tự động DisableNetworkTopology trước khi nạp hàng loạt.")
            except Exception:
                pass

        emit_progress(75, "Step 5/6 · COMMIT", f"Đang ghi dữ liệu vào UN qua arcpy.da.Editor (Batch {batch_id})...")
        is_ver = bool(audit.get("is_versioned", False))
        editor = arcpy.da.Editor(workspace)
        editor.startEditing(False, is_ver)
        editor.startOperation()
        all_written: list[dict[str, Any]] = []
        try:
            for cname in LOAD_ORDER:
                check_cancelled(cancel_file)
                recs = recs_by_class.get(cname, [])
                if not recs:
                    continue
                cinfo = schema_classes.get(cname)
                if not cinfo:
                    skipped_total += len(recs)
                    per_class_stats[cname] = {"inserted": 0, "updated": 0, "skipped": len(recs)}
                    continue
                fc_path = cinfo["catalog_path"]
                is_spatial = bool(cinfo.get("is_spatial", cname not in NON_SPATIAL_CLASSES))
                is_line = cname == "ElectricLine"
                fmap = {f["name"].upper(): f["name"] for f in cinfo["fields"]}
                fl_len_map = {f["name"].upper(): int(f.get("length", 0) or 0) for f in cinfo["fields"]}
                if "PMIS_ID" not in fmap:
                    skipped_total += len(recs)
                    per_class_stats[cname] = {"inserted": 0, "updated": 0, "skipped": len(recs)}
                    continue

                if is_line:
                    try:
                        all_fc_fields = {f.name.upper(): f.name for f in (arcpy.da.Describe(fc_path).get("fields", []) or [])}
                    except Exception:
                        all_fc_fields = dict(fmap)
                else:
                    all_fc_fields = dict(fmap)

                existing = _read_existing_pmis_map(arcpy, fc_path, True)
                attr_keys: list[str] = sorted(
                    {fmap[k.upper()] for r in recs for k in r["attrs"] if k.upper() in fmap and k.upper() != "PMIS_ID"}
                )
                for sys_c in ("ASSETGROUP", "ASSETTYPE", "GIS_NOTES"):
                    if sys_c in fmap and fmap[sys_c] not in attr_keys:
                        attr_keys.append(fmap[sys_c])

                has_from_t = is_line and "FROMDEVICETERMINAL" in all_fc_fields
                has_to_t = is_line and "TODEVICETERMINAL" in all_fc_fields
                if has_from_t:
                    attr_keys.append(all_fc_fields["FROMDEVICETERMINAL"])
                if has_to_t:
                    attr_keys.append(all_fc_fields["TODEVICETERMINAL"])

                def _clamp_str(val_in: Any, col_upper: str) -> Any:
                    if isinstance(val_in, str):
                        ml = fl_len_map.get(col_upper, 0)
                        if ml > 0 and len(val_in) > ml:
                            return val_in[:ml]
                    return val_in

                pid_fld = fmap["PMIS_ID"]
                shape_token = "SHAPE@" if is_line else "SHAPE@XYZ"
                use_geom = is_spatial and not update_attributes_only

                to_update = {r["pmis_id"]: r for r in recs if r["pmis_id"] in existing}
                to_insert = [r for r in recs if r["pmis_id"] not in existing]

                upd_cnt = 0
                if to_update:
                    u_cols = [pid_fld] + attr_keys + ([shape_token] if use_geom else [])
                    with arcpy.da.UpdateCursor(fc_path, u_cols) as ucur:
                        for row in ucur:
                            check_cancelled(cancel_file)
                            pid = str(row[0] or "").strip()
                            if pid not in to_update:
                                continue
                            rec = to_update[pid]
                            for idx_a, ak in enumerate(attr_keys, 1):
                                aku = ak.upper()
                                if aku == "ASSETGROUP":
                                    row[idx_a] = rec["asset_group"]
                                elif aku == "ASSETTYPE":
                                    row[idx_a] = rec["asset_type"]
                                elif aku == "GIS_NOTES":
                                    uval = str(rec["attrs"].get(ak) or "").strip()
                                    tag = f"Batch:{batch_id}"
                                    row[idx_a] = _clamp_str(f"{uval} | {tag}" if uval else tag, aku)
                                elif aku == "FROMDEVICETERMINAL" and rec.get("from_terminal_id") is not None:
                                    row[idx_a] = int(rec["from_terminal_id"])
                                elif aku == "TODEVICETERMINAL" and rec.get("to_terminal_id") is not None:
                                    row[idx_a] = int(rec["to_terminal_id"])
                                elif ak in rec["attrs"]:
                                    row[idx_a] = _clamp_str(rec["attrs"][ak], aku)
                            if use_geom:
                                if is_line:
                                    arr = arcpy.Array([arcpy.Point(x, y, 0.0, 0.0) for x, y in rec["coords_xy"]])
                                    row[-1] = arcpy.Polyline(arr, ds_sr, True, True)
                                else:
                                    row[-1] = (float(rec["x"]), float(rec["y"]), 0.0)
                            ucur.updateRow(row)
                            upd_cnt += 1
                            all_written.append(rec)

                ins_cnt = 0
                if to_insert and (not update_attributes_only or not is_spatial):
                    i_cols = [pid_fld] + attr_keys + ([shape_token] if is_spatial else [])
                    with arcpy.da.InsertCursor(fc_path, i_cols) as icur:
                        for i_n, rec in enumerate(to_insert, 1):
                            if i_n % 200 == 0:
                                check_cancelled(cancel_file)
                            vals_out: list[Any] = [rec["pmis_id"]]
                            for ak in attr_keys:
                                aku = ak.upper()
                                if aku == "ASSETGROUP":
                                    vals_out.append(rec["asset_group"])
                                elif aku == "ASSETTYPE":
                                    vals_out.append(rec["asset_type"])
                                elif aku == "GIS_NOTES":
                                    uval = str(rec["attrs"].get(ak) or "").strip()
                                    tag = f"Batch:{batch_id}"
                                    vals_out.append(_clamp_str(f"{uval} | {tag}" if uval else tag, aku))
                                elif aku == "FROMDEVICETERMINAL":
                                    vals_out.append(int(rec["from_terminal_id"]) if rec.get("from_terminal_id") is not None else None)
                                elif aku == "TODEVICETERMINAL":
                                    vals_out.append(int(rec["to_terminal_id"]) if rec.get("to_terminal_id") is not None else None)
                                else:
                                    vals_out.append(_clamp_str(rec["attrs"].get(ak), aku))
                            if is_spatial:
                                if is_line:
                                    arr = arcpy.Array([arcpy.Point(x, y, 0.0, 0.0) for x, y in rec["coords_xy"]])
                                    vals_out.append(arcpy.Polyline(arr, ds_sr, True, True))
                                else:
                                    vals_out.append((float(rec["x"]), float(rec["y"]), 0.0))
                            icur.insertRow(vals_out)
                            ins_cnt += 1
                            all_written.append(rec)
                elif to_insert and update_attributes_only and is_spatial:
                    skipped_total += len(to_insert)

                ref_map = _read_existing_pmis_map(arcpy, fc_path, True)
                for pid, gid in ref_map.items():
                    guid_by_class_pmis[(cname, pid)] = gid

                inserted_total += ins_cnt
                updated_total += upd_cnt
                per_class_stats[cname] = {"inserted": ins_cnt, "updated": upd_cnt, "skipped": len(to_insert) if (update_attributes_only and is_spatial) else 0}

            # Safe Retire Sync: unlink UN_*_Associations rows first, then delete retired features in reverse dependency order!
            if retired_to_delete and retire_mode.upper() == "DELETE_RETIRED":
                retired_guids: set[str] = set()
                for cname in REVERSE_DELETE_ORDER:
                    pids_del = retired_to_delete.get(cname)
                    if not pids_del:
                        continue
                    cinfo = schema_classes.get(cname)
                    if not cinfo:
                        continue
                    cur_map = _read_existing_pmis_map(arcpy, cinfo["catalog_path"], True)
                    for pid, gid in cur_map.items():
                        if pid in pids_del and gid:
                            retired_guids.add(gid.upper())

                if retired_guids:
                    assoc_tbl = _find_un_associations_table(arcpy, workspace, class_full_names, domains=schema_domains)
                    if assoc_tbl:
                        with arcpy.da.UpdateCursor(assoc_tbl, ["OID@", "FROMGLOBALID", "TOGLOBALID"]) as acur:
                            for _oid, fg, tg in acur:
                                if (fg or "").upper() in retired_guids or (tg or "").upper() in retired_guids:
                                    acur.deleteRow()
                                    removed_retired_assocs += 1

                for cname in REVERSE_DELETE_ORDER:
                    pids_del = retired_to_delete.get(cname)
                    if not pids_del:
                        continue
                    cinfo = schema_classes.get(cname)
                    if not cinfo:
                        continue
                    fmap = {f["name"].upper(): f["name"] for f in cinfo["fields"]}
                    if "PMIS_ID" not in fmap:
                        continue
                    with arcpy.da.UpdateCursor(cinfo["catalog_path"], ["OID@", fmap["PMIS_ID"]]) as dcur:
                        for _oid, pid_v in dcur:
                            if str(pid_v or "").strip() in pids_del:
                                dcur.deleteRow()
                                deleted_retired_count += 1
                if deleted_retired_count > 0 or removed_retired_assocs > 0:
                    emit_log(
                        "INFO",
                        "INF-INIT-00",
                        "RetireSync",
                        f"Đã gỡ {removed_retired_assocs} quan hệ Association và xóa an toàn {deleted_retired_count} đối tượng thanh lý theo thứ tự ngược.",
                    )

            editor.stopOperation()
            editor.stopEditing(True)
        except Exception:
            try:
                editor.abortOperation()
            except Exception:
                pass
            try:
                editor.stopEditing(False)
            except Exception:
                pass
            raise

        # Associations import (Attachment, Containment & Radial-Offset Connectivity)
        if un_path and all_written:
            for assoc_kind, fname_suf in (
                ("STRUCTURAL_ATTACHMENT", "attach"),
                ("CONTAINMENT", "contain"),
                ("JUNCTION_JUNCTION_CONNECTIVITY", "conn"),
            ):
                assoc_csv = out_base / f"associations_{fname_suf}_{batch_id}.csv"
                cnt_a = _write_associations_csv(assoc_csv, all_written, guid_by_class_pmis, class_full_names, assoc_kind=assoc_kind)
                if assoc_kind == "STRUCTURAL_ATTACHMENT":
                    assoc_attach_count = cnt_a
                elif assoc_kind == "CONTAINMENT":
                    assoc_contain_count = cnt_a
                else:
                    assoc_conn_count = cnt_a
                if cnt_a > 0:
                    try:
                        arcpy.un.ImportAssociations(un_path, assoc_kind, str(assoc_csv))
                        emit_log("PASS", "PASS-CRS-01", "Associations", f"Đã nạp {cnt_a} quan hệ {assoc_kind}.")
                    except Exception as exc:
                        emit_log("WARN", "WARN-DOM-03", "Associations", f"{assoc_kind} cảnh báo (thiếu Network Rule?): {exc}")
            if subnetwork_controllers_csv and os.path.exists(subnetwork_controllers_csv):
                try:
                    arcpy.un.ImportSubnetworkControllers(un_path, subnetwork_controllers_csv)
                    controllers_imported = True
                except Exception as exc:
                    emit_log("WARN", "WARN-DOM-03", "Controllers", f"ImportSubnetworkControllers cảnh báo: {exc}")

    # STEP 6: 5-sheet Quarantine Excel + Audit JSON + Zero-Leak Equation
    emit_progress(95, "Step 6/6 · Audit", "Ghi 5-sheet Rejected_Rows.xlsx & Audit JSON...")
    rej_path = out_base / f"Rejected_Rows_{batch_id}.xlsx"
    rej_out = write_rejected_rows_xlsx(rejected_rows, rej_path, ledger_rows=physical_ledgers)
    rejected_count = len(rejected_rows)
    logical_loaded = inserted_total + updated_total - split_extra_segments - split_extra_points
    equation_ok = (read_total == logical_loaded + skipped_total + rejected_count)

    sig = _inputs_signature(excel_inputs, contract["contract_hash"], workspace)
    receipt = _make_dry_run_receipt(batch_id, sig) if mode_u == "DRY_RUN" else ""

    audit_payload = {
        "batch_id": batch_id,
        "mode": mode_u,
        "workspace": workspace,
        "contract_hash": contract["contract_hash"],
        "datum_transform": datum_tx,
        "update_attributes_only": update_attributes_only,
        "anti_stacking_mode": anti_stacking_mode,
        "offset_radius_m": offset_radius_m,
        "offset_count": offset_count,
        "assigned_terminals": assigned_terminals,
        "topology_disabled": topology_disabled,
        "deleted_retired_count": deleted_retired_count,
        "removed_retired_associations": removed_retired_assocs,
        "rule_warnings": rule_warnings,
        "preview_gdb": preview_gdb_path,
        "equation": {
            "read_total": read_total,
            "inserted": inserted_total,
            "updated": updated_total,
            "split_extra_segments": split_extra_segments,
            "split_extra_points": split_extra_points,
            "logical_loaded": logical_loaded,
            "merged_into_parent": merged_pole_rows,
            "skipped": skipped_total,
            "rejected": rejected_count,
            "equation_ok": equation_ok,
        },
        "physical_ledger": physical_ledgers,
        "per_class": per_class_stats,
        "snap_warn_count": len(snap_warns),
        "association_count": assoc_attach_count + assoc_contain_count + assoc_conn_count,
        "association_attach_count": assoc_attach_count,
        "association_contain_count": assoc_contain_count,
        "association_conn_count": assoc_conn_count,
        "controllers_imported": controllers_imported,
        "rejected_xlsx": rej_out,
        "dry_run_receipt": receipt,
        "timestamp": _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    audit_json_path = out_base / f"audit_{batch_id}.json"
    audit_json_path.write_text(json.dumps(audit_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    audit_payload["audit_json"] = str(audit_json_path)

    emit_progress(100, "UN Loader", f"Hoàn tất {mode_u} (Batch {batch_id}).")
    emit_log(
        "PASS" if (rejected_count == 0 and equation_ok) else "WARN",
        "PASS-LOAD-01",
        "Loader",
        f"[{mode_u}] Batch {batch_id} · Đọc={read_total} | Thêm={inserted_total} | Sửa={updated_total} | Offset={offset_count} | Term={assigned_terminals} | CáchLy={rejected_count} | Khớp1-1={equation_ok}.",
    )
    return audit_payload
