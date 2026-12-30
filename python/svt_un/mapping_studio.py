"""Mapping Studio v1.2.6: Zero-collision 23-sheet SPC Raw + EVN-ICT 25-core + CPC + NPT matcher,
Excel Contract Dropdowns & tamper-evident SHA-256 Approval Hash."""

from __future__ import annotations

import datetime as _dt
import difflib
import hashlib
import json
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .protocol import emit_log, emit_progress, norm_key

FIELD_ALIAS_RULES: list[tuple[list[str], str, int, str]] = [
    (["ma thiet bi", "ma doi tuong", "pmis id", "mapmis", "ma cot dien", "id thiet bi"], "PMIS_ID", 100, "Khóa định danh UPSERT"),
    (["ma duong day", "ma duon day", "maduongday", "ma dz"], "PMIS_ID", 98, "Khóa tuyến (bắt cả lỗi chính tả 'Mã đườn dây')"),
    (["ma tram"], "ASSETID", 96, "Mã trạm biến áp / Assembly"),
    (["ma thiet bi cha"], "JOIN_KEY:MA_VITRI", 100, "Khóa Multi-Hop Parent Join (EVN-ICT)"),
    (["ma vi tri", "ma_vitri"], "JOIN_KEY:MA_VITRI", 98, "Khóa vị trí (Multi-Hop)"),
    (["vi tri lap dat"], "JOIN_KEY:MA_VITRI", 95, "Khóa vị trí lắp đặt (CPC fallback)"),
    (["ma tim kiem thiet bi"], "SEARCH_ID", 98, "Mã tìm kiếm thiết bị (alias Multi-Hop)"),
    (["ma tim kiem cha"], "PARENT_SEARCH_ID", 98, "Mã tìm kiếm cha (alias Multi-Hop)"),
    (["thiet bi cong trinh", "ten thiet bi", "ten vi tri", "ten cot dien", "ten duong day", "ten doi tuong"], "NOTES", 95, "Tên thiết bị / vị trí"),
    (["stt", "sttpmis", "stt pmis", "thu tu"], "SORT_KEY:STTPMIS", 96, "Thứ tự nối dây Polyline Z"),
    (["ma cmis", "cmis id"], "CMIS_ID", 100, "Mã CMIS"),
    (["ma fmis", "fmis id"], "FMIS_ID", 95, "Mã FMIS"),
    (["scada", "ma scada", "scada id"], "SCADA_ID", 95, "Mã SCADA"),
    (["serial number", "so che tao", "so che tao serial", "serial"], "SERIAL_NUMBER", 95, "Số chế tạo"),
    (["toa do x", "x", "lon", "long", "longitude", "kinh do", "kinh do doi tuong"], "SHAPE@X", 100, "Kinh độ / X (tự Project)"),
    (["toa do y", "y", "lat", "latitude", "vi do", "vi do doi tuong"], "SHAPE@Y", 100, "Vĩ độ / Y (tự Project)"),
    (["toa do", "coord", "coordinates"], "SHAPE@XY_STR", 97, "Chuỗi gộp Lat/Lon (tự hoán đổi)"),
    (["tram cap dien"], "LINE_FROM", 99, "Trạm / Cột rẽ nhánh đầu tuyến"),
    (["diem dau"], "LINE_FROM", 97, "Điểm đầu tuyến Polyline Z"),
    (["tu tram"], "LINE_FROM", 95, "Từ trạm (dự phòng điểm đầu)"),
    (["diem cuoi", "den tram"], "LINE_TO", 96, "Điểm cuối tuyến Polyline Z"),
    (["chieu cao", "height"], "HEIGHT", 98, "Chiều cao cột (m)"),
    (["so mach di chung", "so mach", "so mach day dan", "circuits"], "CIRCUITS", 96, "Số mạch"),
    (["cong dung", "cong dung cot"], "POLE_USE", 95, "Domain UN_Str_PoleUse"),
    (["loai cot", "kieu cot"], "POLE_CATEGORY", 95, "Domain UN_Str_PoleCategory"),
    (["cong suat", "tong cong suat", "rated power"], "RATED_POWER_KVA", 98, "Công suất định mức (kVA)"),
    (["to dau day", "vector group"], "VECTOR_GROUP", 97, "Tổ đấu dây MBA"),
    (["pha lap dat", "so pha", "phase"], "PHASESNORMAL", 96, "Bitmask pha (A=4, B=2, C=1, ABC=7)"),
    (["i dinh muc", "dong dien dinh muc", "dong dinh muc"], "RATED_CURRENT", 96, "Dòng định mức (A)"),
    (["i cat ngan mach", "dong cat ngan mach"], "SHORT_CIRCUIT_I", 95, "Dòng cắt ngắn mạch"),
    (["u dinh muc", "u lam viec", "dien ap dinh muc", "dien ap lam viec lon nhat"], "NOMINALVOLTAGE", 96, "Điện áp định mức / làm việc"),
    (["dien ap van hanh", "dien ap lam viec", "hieu dien the", "cap dien ap", "dien ap", "dien ap mba"], "NOMINALVOLTAGE", 95, "Cấp điện áp"),
    (["tong chieu dai", "chieu dai"], "LINE_LENGTH_M", 95, "Chiều dài tham chiếu (m)"),
    (["hang san xuat", "nha san xuat"], "MANUFACTURER", 96, "Hãng sản xuất"),
    (["so huu", "ownership"], "OWNERSHIP", 95, "Domain UN_Shared_Ownership"),
    (["tinh trang van hanh", "trang thai"], "LIFECYCLESTATUS", 95, "Trạng thái vận hành"),
    (["ngay van hanh"], "INSTALLDATE", 96, "Ngày vận hành"),
    (["ngay lap dat"], "INSTALLDATE", 95, "Ngày lắp đặt"),
    (["ghi chu", "notes"], "NOTES", 95, "Ghi chú nghiệp vụ"),
]

# Control & identity tokens must NEVER match by fuzzy similarity (prevents 'Loại thiết bị' -> 'PMIS_ID', etc.)
EXACT_ONLY_TARGETS = {
    "PMIS_ID",
    "JOIN_KEY:MA_VITRI",
    "SEARCH_ID",
    "PARENT_SEARCH_ID",
    "SORT_KEY:STTPMIS",
    "SHAPE@X",
    "SHAPE@Y",
    "SHAPE@XY_STR",
    "LINE_FROM",
    "LINE_TO",
}

FUZZY_BLOCKED_SOURCE_KEYS = {
    "loai thiet bi",
    "nam san xuat",
    "nuoc san xuat",
    "ngay san xuat",
    "ngay sua doi",
    "ngay chinh sua",
    "thiet bi cong trinh cha",
    "vi tri lap dat",
}

TERMINAL_BY_SHEET = [
    ("mba", "2wXFR"),
    ("may bien ap", "2wXFR"),
    ("rec", "CBD"),
    ("lbs", "CBD"),
    ("dcl", "CBD"),
    ("dao cach ly", "CBD"),
    ("fco", "CBD"),
    ("cau chi tu roi", "CBD"),
    ("rmu", "CBD"),
]

NON_SPATIAL_KEYWORDS = (
    "su 22", "xa 22", "day chang", "tiep dia", "day dan",
    "tu dieu khien", "bien dien ap", "ma do dem", "aptomat",
    "cap ha the", "dau cap ngam",
)

FILL_HDR = PatternFill("solid", fgColor="312E81")
FILL_META = PatternFill("solid", fgColor="E0E7FF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_BOLD = Font(name="Calibri", size=10, bold=True)


def _token_jaccard(a: str, b: str) -> float:
    ta, tb = set(a.split()), set(b.split())
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / len(ta | tb)


def suggest_sheet_routing(sheet_name: str, coord_strategy: str) -> tuple[str, str, str, str, bool]:
    """Return (target_un_class, asset_group, asset_type, terminal_config, enabled)."""
    ns = norm_key(sheet_name)
    if ns == "matrix" or ns.startswith("dm ") or "danh muc" in coord_strategy.lower():
        return ("IGNORE", "0", "0", "", False)
    if "tru dien" in ns or ("cot dien" in ns and "gop thuoc tinh" in coord_strategy.lower()):
        return ("MERGE_INTO:StructureJunction", "101", "1", "", True)
    if any(k in ns for k in NON_SPATIAL_KEYWORDS) or "non spatial" in norm_key(coord_strategy):
        return ("NON_SPATIAL_SKIP", "0", "0", "", False)
    if any(k in ns for k in ("cot", "vi tri", "pole", "mong")) and "xuat tuyen" not in ns:
        return ("StructureJunction", "101", "1", "", True)
    # Cáp ngầm & Đường dây 0,4kV trong export 22kV không đủ ≥2 đỉnh cột; mặc định tắt để tránh báo lỗi ERR-GEO-01 giả
    if ("cap ngam" in ns and "dau cap" not in ns) or ("duong day" in ns and any(k in ns for k in ("0 4kv", "04kv", "ha the"))):
        return ("ElectricLine", "201", "1", "", False)
    if any(k in ns for k in ("dz", "duong day", "cap ngam")) or "Polyline" in coord_strategy:
        return ("ElectricLine", "201", "1", "", True)
    if "tba" in ns or "tram" in ns:
        return ("ElectricAssembly", "301", "1", "", True)
    term = next((t for k, t in TERMINAL_BY_SHEET if k in ns), "")
    if any(k in ns for k in ("mba", "may bien ap", "rec", "lbs", "rmu", "dcl", "dao cach ly", "fco", "cau chi tu roi", "chong set", "thiet bi")):
        return ("ElectricDevice", "401", "1", term, True)
    return ("ElectricDevice", "401", "1", "", False)


def suggest_field_mapping(
    source_col: str,
    target_fields: list[str] | None = None,
) -> tuple[str, int, str]:
    nk = norm_key(source_col)
    if not nk:
        return ("IGNORE", 0, "Cột rỗng")

    for aliases, target, conf, note in FIELD_ALIAS_RULES:
        if nk in aliases:
            if target_fields and not target.startswith(("SHAPE@", "JOIN_KEY:", "SORT_KEY:", "LINE_", "SEARCH_ID", "PARENT_SEARCH_ID", "IGNORE")):
                tf_upper = {f.upper(): f for f in target_fields}
                if target.upper() in tf_upper:
                    return (tf_upper[target.upper()], conf, note)
            else:
                return (target, conf, note)

    if nk in FUZZY_BLOCKED_SOURCE_KEYS:
        return ("IGNORE", 35, "Giữ lại tham chiếu / gom NOTES nếu cần")

    best_target, best_score, best_note = "IGNORE", 0.0, "Không khớp tự động — đưa vào NOTES hoặc bỏ qua"
    for aliases, target, _, note in FIELD_ALIAS_RULES:
        if target in EXACT_ONLY_TARGETS:
            continue
        for al in aliases:
            seq = difflib.SequenceMatcher(None, nk, al).ratio()
            jac = _token_jaccard(nk, al)
            score = max(seq, jac * 0.92 + seq * 0.08)
            if score > best_score:
                best_score = score
                best_target = target
                best_note = f"{note} (gợi ý mờ)"
    if best_score >= 0.80:
        conf_pct = int(round(min(94, best_score * 100)))
        if target_fields and not best_target.startswith(("SHAPE@", "JOIN_KEY:", "SORT_KEY:", "LINE_", "SEARCH_ID", "PARENT_SEARCH_ID", "IGNORE")):
            tf_upper = {f.upper(): f for f in target_fields}
            if best_target.upper() in tf_upper:
                return (tf_upper[best_target.upper()], conf_pct, best_note)
        return (best_target, conf_pct, best_note)

    if target_fields:
        best_f, best_fs = "", 0.0
        for tf in target_fields:
            if tf.upper() in EXACT_ONLY_TARGETS:
                continue
            ntf = norm_key(tf.replace("_", " "))
            r = difflib.SequenceMatcher(None, nk, ntf).ratio()
            if r > best_fs:
                best_fs = r
                best_f = tf
        if best_fs >= 0.72:
            return (best_f, int(round(best_fs * 95)), "Khớp mờ trực tiếp cột UN")

    return ("IGNORE", 35, "Giữ lại tham chiếu / gom NOTES nếu cần")


def propose_mapping(
    profile_result: dict[str, Any],
    schema_catalog: dict[str, Any] | None = None,
) -> dict[str, Any]:
    emit_progress(15, "Mapping Studio", "Đang phân tích ánh xạ PMIS ↔ UN...")
    classes = (schema_catalog or {}).get("classes", {})
    sheet_routing: list[dict[str, Any]] = []
    field_mappings: list[dict[str, Any]] = []

    for sh in profile_result.get("sheets", []):
        skey = sh.get("key") or f"{sh.get('file_name', '')} :: {sh.get('sheet_name', '')}"
        sname = sh.get("sheet_name", skey)
        strat = sh.get("coord_strategy", "")
        tgt_cls, ag, at, term, enabled = suggest_sheet_routing(sname, strat)

        lookup_cls = tgt_cls.split(":")[-1] if tgt_cls.startswith("MERGE_INTO:") else tgt_cls
        cls_info = classes.get(lookup_cls, {})
        if cls_info:
            non_zero_sts = [int(k) for k in cls_info.get("subtypes", {}) if int(k) != 0]
            if non_zero_sts and int(ag) not in non_zero_sts:
                ag = str(sorted(non_zero_sts)[0])

        sheet_routing.append({
            "source_sheet": skey,
            "target_un_class": tgt_cls,
            "coord_strategy": strat,
            "asset_group": str(ag),
            "asset_type": str(at),
            "terminal_config": term,
            "enabled": enabled,
        })
        tgt_fields = [f["name"] for f in cls_info.get("fields", [])] if cls_info else None
        sheet_rows: list[dict[str, Any]] = []
        for col in sh.get("headers", []):
            tgt_f, conf, note = suggest_field_mapping(col, tgt_fields)
            sheet_rows.append({
                "source_sheet": skey,
                "source_column": col,
                "target_un_field": tgt_f,
                "transform_or_domain": note,
                "confidence_pct": conf,
                "approved": False,
            })

        # Per-sheet 1-to-1 target lock: only NOTES and GIS_NOTES allow multi-column concatenation
        by_tgt: dict[str, list[tuple[int, dict[str, Any]]]] = {}
        for idx_r, fm in enumerate(sheet_rows):
            tu = str(fm.get("target_un_field", "IGNORE")).strip().upper()
            if tu in ("IGNORE", "NOTES", "GIS_NOTES", ""):
                continue
            by_tgt.setdefault(tu, []).append((idx_r, fm))
        for tu, grp in by_tgt.items():
            if len(grp) < 2:
                continue
            _, winner = max(grp, key=lambda pair: (int(pair[1].get("confidence_pct", 0)), -pair[0]))
            for _, loser in grp:
                if loser is winner:
                    continue
                loser["target_un_field"] = "IGNORE"
                loser["transform_or_domain"] = f"Bỏ trùng đích {winner['target_un_field']} (ưu tiên '{winner['source_column']}')"
                loser["confidence_pct"] = min(int(loser.get("confidence_pct", 0)), 40)

        field_mappings.extend(sheet_rows)

    contract: dict[str, Any] = {
        "target_workspace": "",
        "status": "DRAFT",
        "signed_by": "",
        "signed_at": "",
        "contract_signed": False,
        "contract_hash": "",
        "sheet_routing": sheet_routing,
        "field_mappings": field_mappings,
        "domain_mappings": [],
    }
    contract["contract_hash"] = compute_contract_hash(contract)
    emit_progress(100, "Mapping Studio", "Hoàn tất gợi ý ánh xạ.")
    emit_log("INFO", "INF-INIT-00", "Mapping", f"Đã gợi ý {len(sheet_routing)} sheet & {len(field_mappings)} cột (Hash nháp #{contract['contract_hash']}).")
    return contract


def _canonical_contract_payload(contract_data: dict[str, Any]) -> dict[str, Any]:
    routes = sorted(
        [
            {
                "source_sheet": str(r.get("source_sheet", "")).strip(),
                "target_un_class": str(r.get("target_un_class", "")).strip(),
                "asset_group": str(r.get("asset_group", "")).strip(),
                "asset_type": str(r.get("asset_type", "")).strip(),
                "terminal_config": str(r.get("terminal_config", "")).strip(),
                "enabled": bool(r.get("enabled", False)),
            }
            for r in contract_data.get("sheet_routing", [])
        ],
        key=lambda x: x["source_sheet"],
    )
    fields = sorted(
        [
            {
                "source_sheet": str(f.get("source_sheet", "")).strip(),
                "source_column": str(f.get("source_column", "")).strip(),
                "target_un_field": str(f.get("target_un_field", "")).strip(),
                "transform_or_domain": str(f.get("transform_or_domain", "")).strip(),
                "approved": bool(f.get("approved", False)),
            }
            for f in contract_data.get("field_mappings", [])
        ],
        key=lambda x: (x["source_sheet"], x["source_column"]),
    )
    domains = sorted(
        [
            {
                "domain_name": str(d.get("domain_name", "")).strip(),
                "source_value": str(d.get("source_value", "")).strip(),
                "target_code": str(d.get("target_code", "")).strip(),
            }
            for d in contract_data.get("domain_mappings", [])
        ],
        key=lambda x: (x["domain_name"], x["source_value"]),
    )
    return {"sheet_routing": routes, "field_mappings": fields, "domain_mappings": domains}


def compute_contract_hash(contract_data: dict[str, Any]) -> str:
    canonical = json.dumps(_canonical_contract_payload(contract_data), ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()[:8].upper()


def _is_active_class(cls_name: str) -> bool:
    return cls_name.upper() not in ("IGNORE", "NON_SPATIAL_SKIP", "")


def sign_contract(contract_data: dict[str, Any], signer: str = "GIS_User") -> dict[str, Any]:
    out = dict(contract_data)
    enabled_sheets = {
        str(r.get("source_sheet", "")).strip()
        for r in out.get("sheet_routing", [])
        if bool(r.get("enabled", False)) and _is_active_class(str(r.get("target_un_class", "")))
    }
    unapproved = [
        f"{f.get('source_sheet')}::{f.get('source_column')}"
        for f in out.get("field_mappings", [])
        if str(f.get("source_sheet", "")).strip() in enabled_sheets
        and str(f.get("target_un_field", "IGNORE")).strip().upper() != "IGNORE"
        and not bool(f.get("approved", False))
    ]
    if unapproved:
        raise ValueError(f"Còn {len(unapproved)} dòng ánh xạ đang hoạt động chưa tick 'Duyệt' (VD: {', '.join(unapproved[:3])}).")
    out["status"] = "SIGNED"
    out["signed_by"] = signer
    out["signed_at"] = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    out["contract_signed"] = True
    out["contract_hash"] = compute_contract_hash(out)
    return out


def export_contract_xlsx(
    contract_data: dict[str, Any],
    output_xlsx: str | Path,
    schema_catalog: dict[str, Any] | None = None,
) -> str:
    wb = openpyxl.Workbook()
    chash = compute_contract_hash(contract_data)
    contract_data["contract_hash"] = chash

    ws_meta = wb.active
    ws_meta.title = "_Metadata_Hash"
    ws_meta.append(["Key", "Value"])
    for ci in (1, 2):
        ws_meta.cell(1, ci).fill = FILL_HDR
        ws_meta.cell(1, ci).font = FONT_HDR
    total_approved = sum(1 for f in contract_data.get("field_mappings", []) if f.get("approved"))
    for k, v in [
        ("Contract_Hash", chash),
        ("Status", contract_data.get("status", "DRAFT")),
        ("Signed_By", contract_data.get("signed_by", "")),
        ("Signed_At", contract_data.get("signed_at", "")),
        ("Target_Workspace", contract_data.get("target_workspace", "")),
        ("Total_Approved", total_approved),
    ]:
        ws_meta.append([k, v])
        ws_meta.cell(ws_meta.max_row, 1).fill = FILL_META
        ws_meta.cell(ws_meta.max_row, 1).font = FONT_BOLD
    ws_meta.column_dimensions["A"].width = 22
    ws_meta.column_dimensions["B"].width = 50

    ws_rt = wb.create_sheet("_Sheet_Routing")
    rt_hdr = ["Source_Sheet", "Target_UN_Class", "Coord_Strategy", "AssetGroup", "AssetType", "Terminal_Config", "Enabled"]
    ws_rt.append(rt_hdr)
    for ci in range(1, len(rt_hdr) + 1):
        ws_rt.cell(1, ci).fill = FILL_HDR
        ws_rt.cell(1, ci).font = FONT_HDR
    for r in contract_data.get("sheet_routing", []):
        ws_rt.append([
            r.get("source_sheet", ""), r.get("target_un_class", "IGNORE"), r.get("coord_strategy", ""),
            str(r.get("asset_group", "0")), str(r.get("asset_type", "0")), r.get("terminal_config", ""),
            "YES" if r.get("enabled", False) else "NO",
        ])
    ws_rt.freeze_panes = "A2"

    ws_fm = wb.create_sheet("_Field_Mapping")
    fm_hdr = ["Source_Sheet", "Source_Column", "Target_UN_Field", "Transform_Or_Domain", "Confidence_Pct", "Approved"]
    ws_fm.append(fm_hdr)
    for ci in range(1, len(fm_hdr) + 1):
        ws_fm.cell(1, ci).fill = FILL_HDR
        ws_fm.cell(1, ci).font = FONT_HDR
    for f in contract_data.get("field_mappings", []):
        ws_fm.append([
            f.get("source_sheet", ""), f.get("source_column", ""), f.get("target_un_field", "IGNORE"),
            f.get("transform_or_domain", ""), int(f.get("confidence_pct", 0)),
            "YES" if f.get("approved", False) else "NO",
        ])
    ws_fm.freeze_panes = "A2"

    ws_dm = wb.create_sheet("_Domain_Mapping")
    dm_hdr = ["Domain_Name", "Source_Value", "Target_Code", "Target_Label"]
    ws_dm.append(dm_hdr)
    for ci in range(1, len(dm_hdr) + 1):
        ws_dm.cell(1, ci).fill = FILL_HDR
        ws_dm.cell(1, ci).font = FONT_HDR
    for d in contract_data.get("domain_mappings", []):
        ws_dm.append([d.get("domain_name", ""), d.get("source_value", ""), d.get("target_code", ""), d.get("target_label", "")])
    ws_dm.freeze_panes = "A2"

    ws_lk = wb.create_sheet("_UN_Lookups")
    un_classes = [
        "StructureJunction", "MERGE_INTO:StructureJunction", "StructureLine", "StructureBoundary",
        "ElectricAssembly", "SPLIT_ASSEMBLY_JUNCTION", "ElectricLine", "ElectricDevice", "ElectricJunction",
        "StructureJunctionObject", "StructureEdgeObject", "ElectricJunctionObject", "ElectricEdgeObject",
        "NON_SPATIAL_SKIP", "IGNORE",
    ]
    all_fields_set = {
        "IGNORE", "PMIS_ID", "ASSETID", "POLE_NUMBER", "HEIGHT", "CIRCUITS", "POLE_USE", "POLE_CATEGORY",
        "CMIS_ID", "FMIS_ID", "SCADA_ID", "SERIAL_NUMBER", "RATED_POWER_KVA", "VECTOR_GROUP", "PHASESNORMAL",
        "RATED_CURRENT", "SHORT_CIRCUIT_I", "NOMINALVOLTAGE", "LINE_LENGTH_M", "MANUFACTURER", "OWNERSHIP",
        "LIFECYCLESTATUS", "INSTALLDATE", "NOTES", "GIS_NOTES", "SHAPE@X", "SHAPE@Y", "SHAPE@XY_STR",
        "JOIN_KEY:MA_VITRI", "SEARCH_ID", "PARENT_SEARCH_ID", "SORT_KEY:STTPMIS", "LINE_FROM", "LINE_TO",
    }
    if schema_catalog:
        for cinfo in schema_catalog.get("classes", {}).values():
            for f in cinfo.get("fields", []):
                all_fields_set.add(f["name"])
    sorted_fields = sorted(all_fields_set)
    ws_lk.append(["UN_Classes", "Target_Fields", "YesNo"])
    for i in range(max(len(un_classes), len(sorted_fields), 2)):
        ws_lk.append([
            un_classes[i] if i < len(un_classes) else None,
            sorted_fields[i] if i < len(sorted_fields) else None,
            "YES" if i == 0 else ("NO" if i == 1 else None),
        ])

    max_rt = max(2, ws_rt.max_row + 50)
    max_fm = max(2, ws_fm.max_row + 100)
    dv_cls = DataValidation(type="list", formula1=f"='_UN_Lookups'!$A$2:$A${len(un_classes) + 1}", allow_blank=False)
    dv_yesno_rt = DataValidation(type="list", formula1="='_UN_Lookups'!$C$2:$C$3", allow_blank=False)
    ws_rt.add_data_validation(dv_cls)
    ws_rt.add_data_validation(dv_yesno_rt)
    dv_cls.add(f"B2:B{max_rt}")
    dv_yesno_rt.add(f"G2:G{max_rt}")

    dv_fld = DataValidation(type="list", formula1=f"='_UN_Lookups'!$B$2:$B${len(sorted_fields) + 1}", allow_blank=True)
    dv_yesno_fm = DataValidation(type="list", formula1="='_UN_Lookups'!$C$2:$C$3", allow_blank=False)
    ws_fm.add_data_validation(dv_fld)
    ws_fm.add_data_validation(dv_yesno_fm)
    dv_fld.add(f"C2:C{max_fm}")
    dv_yesno_fm.add(f"F2:F{max_fm}")

    for ws in (ws_rt, ws_fm, ws_dm):
        for ci in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 24

    out_path = Path(output_xlsx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    emit_log("PASS", "PASS-LOAD-01", "Mapping", f"Đã xuất Contract Excel (#{chash}): {out_path}")
    return str(out_path)


def _str_bool(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    return str(val or "").strip().upper() in ("YES", "TRUE", "1", "Y")


def load_and_verify_contract_xlsx(xlsx_path: str | Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(str(xlsx_path), read_only=True, data_only=True)
    try:
        meta: dict[str, Any] = {}
        if "_Metadata_Hash" in wb.sheetnames:
            for row in wb["_Metadata_Hash"].iter_rows(min_row=2, values_only=True):
                if row and row[0]:
                    meta[str(row[0]).strip()] = "" if row[1] is None else str(row[1]).strip()

        sheet_routing: list[dict[str, Any]] = []
        if "_Sheet_Routing" in wb.sheetnames:
            for row in wb["_Sheet_Routing"].iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                sheet_routing.append({
                    "source_sheet": str(row[0]).strip(),
                    "target_un_class": str(row[1] or "IGNORE").strip(),
                    "coord_strategy": str(row[2] or "").strip(),
                    "asset_group": str(row[3] if row[3] is not None else "0").strip(),
                    "asset_type": str(row[4] if row[4] is not None else "0").strip(),
                    "terminal_config": str(row[5] or "").strip(),
                    "enabled": _str_bool(row[6]),
                })

        field_mappings: list[dict[str, Any]] = []
        if "_Field_Mapping" in wb.sheetnames:
            for row in wb["_Field_Mapping"].iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                raw_conf = str(row[4] if len(row) > 4 and row[4] is not None else "0").replace("%", "").strip()
                try:
                    conf_pct = int(float(raw_conf))
                except ValueError:
                    conf_pct = 0
                field_mappings.append({
                    "source_sheet": str(row[0]).strip(),
                    "source_column": str(row[1] or "").strip(),
                    "target_un_field": str(row[2] or "IGNORE").strip(),
                    "transform_or_domain": str(row[3] or "").strip(),
                    "confidence_pct": conf_pct,
                    "approved": _str_bool(row[5]),
                })

        domain_mappings: list[dict[str, Any]] = []
        if "_Domain_Mapping" in wb.sheetnames:
            for row in wb["_Domain_Mapping"].iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                domain_mappings.append({
                    "domain_name": str(row[0]).strip(),
                    "source_value": str(row[1] or "").strip(),
                    "target_code": str(row[2] if row[2] is not None else "").strip(),
                    "target_label": str(row[3] or "").strip(),
                })
    finally:
        wb.close()

    contract = {
        "contract_path": str(xlsx_path),
        "target_workspace": meta.get("Target_Workspace", ""),
        "status": meta.get("Status", "DRAFT"),
        "signed_by": meta.get("Signed_By", ""),
        "signed_at": meta.get("Signed_At", ""),
        "sheet_routing": sheet_routing,
        "field_mappings": field_mappings,
        "domain_mappings": domain_mappings,
    }
    stored_hash = meta.get("Contract_Hash", "").upper()
    computed_hash = compute_contract_hash(contract)
    hash_valid = bool(stored_hash) and stored_hash == computed_hash

    enabled_sheets = {r["source_sheet"] for r in sheet_routing if r["enabled"] and _is_active_class(r["target_un_class"])}
    all_active_approved = all(
        f["approved"]
        for f in field_mappings
        if f["source_sheet"] in enabled_sheets and f["target_un_field"].upper() != "IGNORE"
    )
    contract_signed = (contract["status"].upper() == "SIGNED") and hash_valid and all_active_approved

    contract["stored_hash"] = stored_hash
    contract["contract_hash"] = computed_hash
    contract["hash_valid"] = hash_valid
    contract["all_active_approved"] = all_active_approved
    contract["contract_signed"] = contract_signed
    return contract
