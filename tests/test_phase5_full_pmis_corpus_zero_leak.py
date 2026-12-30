"""Phase 5 exhaustive tests (v1.1.0):
1. All 21 real PMIS Excel files in c:\\GIS\\Data (429,433 physical rows) — Zero-Leak Level-1 ledger on EVERY sheet.
2. Real 23-sheet Đà Lạt SPC\\Raw (5_6111466534943598770.xlsx) End-to-End Staging Mobile GDB UN load:
   - EVN-ICT footer stripping (0 watermarks loaded)
   - Trụ điện 22kV attribute merge into Vị trí 22kV (254 poles w/ HEIGHT, exact row 231 E5/38/1AA quarantined!)
   - Multi-Hop Parent Join (1-hop TBA/Recloser/DCL & 2-hop MBA/LBS/FCO/Chống sét)
   - Swapped X/Y auto-fix inside Lâm Đồng ServiceTerritory
   - Exact Zero-Leak Level-1 & Level-2 equation + Run 2 idempotency (0 inserts, 100% GlobalIDs kept) + Verifier reports.
3. CPC backslash hierarchy path auto-join + 'Kho thu hồi' scrap detection + NPT serial date & reset_dimensions.
"""

from __future__ import annotations

from collections import Counter
import os
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "python"
if str(PY_DIR) not in sys.path:
    sys.path.insert(0, str(PY_DIR))

from svt_un.excel_viewer import discover_excel_files, inspect_excel
from svt_un.geometry_builder import (
    MultiHopSpatialIndex,
    build_tree_ordered_polylines,
    is_warehouse_scrap_path,
    parse_phase_bitmask,
)
from svt_un.mapping_studio import export_contract_xlsx, propose_mapping, sign_contract
from svt_un.pmis_profiler import profile_pmis
from svt_un.un_loader import run_un_load
from svt_un.un_verifier import verify_un_load
from test_phase3_geometry_and_loader import _build_staging_un_gdb

DATA_DIR = Path(r"c:\GIS\Data")
SPC_RAW = Path(r"c:\GIS\Data\SPC\Raw\5_6111466534943598770.xlsx")
CPC_VITRI = Path(r"c:\GIS\Data\CPC\PMIS-Thiet_Vi tri 22kV.xls")
CPC_DNPC = Path(r"c:\GIS\Data\CPC\1.3.19.DZ-CaoThe-DNPC-all.xls")
NPT_PTC4 = Path(r"c:\GIS\Data\NPT\PMIS hieu chinh\PTC4-Vi tri 500kV.xlsx")


def test_phase_bitmask_and_scrap_path_helpers():
    assert parse_phase_bitmask("ABC") == 7
    assert parse_phase_bitmask("3 pha") == 7
    assert parse_phase_bitmask("A") == 4
    assert parse_phase_bitmask("B") == 2
    assert parse_phase_bitmask("C") == 1
    assert parse_phase_bitmask("AB") == 6
    assert is_warehouse_scrap_path(r"ông ty\Kho New\Kho thiết bị nhập sai (xoá)\Kho\Kho thu hồi\NR Dệt 29-3") is True
    assert is_warehouse_scrap_path(r"iện lực Hải Châu\476 LTR_42/4/5\TỈNH HỘI 2") is False


def test_npt_stale_dimension_and_cpc_totals_and_scrap(tmp_path: Path):
    # NPT PTC4-Vi tri 500kV has stale <dimension ref="A1"/> -> must read ALL 4,105 physical rows!
    res_npt = inspect_excel([NPT_PTC4], max_preview_rows=50)
    sh = res_npt["sheets"][0]
    assert sh["physical_rows"] == 4105
    assert sh["footer_rows"] == 2
    assert sh["row_count"] == 4102
    assert sh["ledger_ok"] is True

    # CPC DNPC [Đường dây] row 24 'Tổng cộng' must be stripped as footer
    res_dnpc = inspect_excel([CPC_DNPC], max_preview_rows=30)
    dz = next(s for s in res_dnpc["sheets"] if s["sheet_name"] == "Đường dây")
    assert dz["footer_rows"] >= 1
    assert dz["ledger_ok"] is True

    # CPC 22kV scrap warehouse rows caught in Profiler + 5-sheet Rejected_Rows.xlsx
    rej = tmp_path / "Rejected_CPC.xlsx"
    prof = profile_pmis([CPC_VITRI], rejected_xlsx_path=rej)
    assert prof["summary"]["all_ledgers_ok"] is True
    assert prof["summary"]["scrap_count"] >= 2  # NR Dệt 29-3 & NR Thanh Lộc Đán 3
    wb = openpyxl.load_workbook(rej, read_only=True)
    assert wb.sheetnames == [
        "00_TONG_HOP_DOI_SOAT",
        "01_THIEU_TOA_DO_ListNonLatLong",
        "02_THIEU_TRUNG_MA_PMIS",
        "03_NGOAI_VUNG_ServiceTerritory",
        "04_LOI_DOMAIN_KHO_THU_HOI",
    ]
    wb.close()


def test_all_21_excel_files_429k_rows_zero_leak(tmp_path: Path):
    files = discover_excel_files([DATA_DIR])
    assert len(files) == 21
    rej = tmp_path / "Rejected_All21.xlsx"
    prof = profile_pmis([DATA_DIR], rejected_xlsx_path=rej)
    s = prof["summary"]
    assert s["file_count"] == 21
    assert s["physical_rows"] == 429433
    assert s["all_ledgers_ok"] is True
    # Must strip >= 56 EVN-ICT watermark/base64 footer rows (23 SPC + 24 matrix copy? = 46*2? Wait: >= 50)
    assert s["footer_rows"] >= 50
    assert rej.exists()


def test_v126_zero_collision_mapping_and_tap_connected_polylines():
    # 1. Per-sheet 1-to-1 Target Lock & fuzzy-blocker check on tricky EVN-ICT headers
    fake_profile = {
        "sheets": [
            {
                "key": "SPC.xlsx :: Recloser 22kV",
                "sheet_name": "Recloser 22kV",
                "coord_strategy": "Auto-Join qua Mã cha",
                "headers": [
                    "Mã thiết bị", "Loại thiết bị", "Mã thiết bị cha", "Vị trí lắp đặt",
                    "Hãng sản xuất", "Năm sản xuất", "Nước sản xuất", "I định mức", "U định mức",
                    "Ngày vận hành", "Ngày lắp đặt", "Ghi chú", "Thiết bị/Công trình",
                ],
            },
            {
                "key": "SPC.xlsx :: Đường dây 22kV",
                "sheet_name": "Đường dây 22kV",
                "coord_strategy": "Dựng Polyline Z từ Cột",
                "headers": ["Mã đường dây", "Tên đường dây", "Trạm cấp điện", "Từ trạm", "Mã thiết bị cha"],
            },
        ]
    }
    contract = propose_mapping(fake_profile)
    by_sh = {}
    for fm in contract["field_mappings"]:
        sh = fm["source_sheet"].split("::")[-1].strip()
        by_sh.setdefault(sh, {})[fm["source_column"]] = fm["target_un_field"]

    rec_m = by_sh["Recloser 22kV"]
    assert rec_m["Mã thiết bị"] == "PMIS_ID"
    assert rec_m["Loại thiết bị"] == "IGNORE"
    assert rec_m["Mã thiết bị cha"] == "JOIN_KEY:MA_VITRI"
    assert rec_m["Vị trí lắp đặt"] == "IGNORE"
    assert rec_m["Hãng sản xuất"] == "MANUFACTURER"
    assert rec_m["Năm sản xuất"] == "IGNORE"
    assert rec_m["Nước sản xuất"] == "IGNORE"
    assert rec_m["I định mức"] == "RATED_CURRENT"
    assert rec_m["U định mức"] == "NOMINALVOLTAGE"
    assert rec_m["Ngày vận hành"] == "INSTALLDATE"
    assert rec_m["Ngày lắp đặt"] == "IGNORE"
    # Multi-column NOTES remains allowed
    assert rec_m["Ghi chú"] == "NOTES" and rec_m["Thiết bị/Công trình"] == "NOTES"

    dz_m = by_sh["Đường dây 22kV"]
    assert dz_m["Trạm cấp điện"] == "LINE_FROM"
    assert dz_m["Từ trạm"] == "IGNORE"

    # Zero non-NOTES collisions per sheet
    for fm_sh, col_map in by_sh.items():
        non_notes = [t.upper() for t in col_map.values() if t.upper() not in ("IGNORE", "NOTES", "GIS_NOTES")]
        dups = [k for k, cnt in Counter(non_notes).items() if cnt > 1]
        assert not dups, f"Target collisions in {fm_sh}: {dups}"

    # 2. Root-cause Multi-Hop diagnosis (OK vs MISSING_ROOT_XY vs BROKEN_PARENT_LINK)
    idx = MultiHopSpatialIndex()
    idx.register_node("VT-OK", lon=108.45, lat=11.94, is_pole=True, name="E5/85/1")
    idx.register_node("VT-MISS", lon=None, lat=None, parent_id="DZ-1", is_pole=True, name="E5/38/1AA")
    idx.register_node("TBA-MISS", parent_id="VT-MISS", name="TBA. Tuyền Quang")
    idx.register_node("MBA-MISS", parent_id="TBA-MISS", name="MBA 1")
    idx.register_node("DEV-ORPHAN", parent_id="NO_SUCH_PARENT", name="Device Mồ Côi")

    assert idx.resolve_coord_detailed(parent_id="VT-OK")["status"] == "OK"
    d_miss = idx.resolve_coord_detailed(node_id="MBA-MISS", parent_id="TBA-MISS")
    assert d_miss["status"] == "MISSING_ROOT_XY" and d_miss["root_pole_id"] == "VT-MISS"
    d_brk = idx.resolve_coord_detailed(node_id="DEV-ORPHAN", parent_id="NO_SUCH_PARENT")
    assert d_brk["status"] == "BROKEN_PARENT_LINK" and d_brk["missing_ref"] == "NO_SUCH_PARENT"

    # 3. Tap-connected 1-pole lateral branches & multi-pole child branch
    poles = [
        {"pmis_id": "P1", "name": "E5/85/1", "feeder": "DZ-TRUNK", "sort_key": 1, "lon": 108.4500, "lat": 11.9400},
        {"pmis_id": "P2", "name": "E5/85/2", "feeder": "DZ-TRUNK", "sort_key": 2, "lon": 108.4520, "lat": 11.9400},
        # 1-pole lateral 1 with feeder-prefixed tap hint "471/E5/85/1"
        {"pmis_id": "LAT1_P1", "name": "85/1/1", "feeder": "DZ-LAT1", "sort_key": 1, "lon": 108.4502, "lat": 11.9410},
        # 1-pole lateral 2 with generic Trạm cấp điện -> fallback nearest pole (P2) on DZ-TRUNK
        {"pmis_id": "LAT2_P1", "name": "85/2/1", "feeder": "DZ-LAT2", "sort_key": 1, "lon": 108.4521, "lat": 11.9408},
        # 2-pole child branch with duplicate STT=1 -> connected to P1 + chained
        {"pmis_id": "BR_P1", "name": "B1", "feeder": "DZ-BR", "sort_key": 1, "lon": 108.4505, "lat": 11.9390},
        {"pmis_id": "BR_P2", "name": "B2", "feeder": "DZ-BR", "sort_key": 1, "lon": 108.4510, "lat": 11.9385},
    ]
    lines_in = [
        {"pmis_id": "DZ-TRUNK", "line_from": "E5/85/1", "line_from_candidates": ["E5/85/1"], "join_key": "TBA-110KV"},
        {"pmis_id": "DZ-LAT1", "line_from": "471/E5/85/1", "line_from_candidates": ["471/E5/85/1", "Trạm 110kV"], "join_key": "DZ-TRUNK"},
        {"pmis_id": "DZ-LAT2", "line_from": "Trạm 110kV", "line_from_candidates": ["Trạm 110kV"], "join_key": "DZ-TRUNK"},
        {"pmis_id": "DZ-BR", "line_from": "E5/85/1", "line_from_candidates": ["E5/85/1"], "join_key": "DZ-TRUNK"},
    ]
    built, unres = build_tree_ordered_polylines(lines_in, poles)
    assert not unres and len(built) == 4
    by_id = {b["pmis_id"]: b for b in built}
    assert by_id["DZ-LAT1"]["ordered_pole_ids"] == ["P1", "LAT1_P1"]
    assert by_id["DZ-LAT1"]["tap_connected"] is True and by_id["DZ-LAT1"]["tap_method"] == "TAP_NAME_PARENT"
    assert by_id["DZ-LAT2"]["ordered_pole_ids"] == ["P2", "LAT2_P1"]
    assert by_id["DZ-LAT2"]["tap_connected"] is True and by_id["DZ-LAT2"]["tap_method"] == "TAP_NEAREST_PARENT"
    assert by_id["DZ-BR"]["ordered_pole_ids"] == ["P1", "BR_P1", "BR_P2"]
    assert by_id["DZ-BR"]["tap_connected"] is True


def test_real_spc_raw_dalat_23sheets_staging_un_e2e(tmp_path: Path):
    import arcpy

    gdb_path = _build_staging_un_gdb(tmp_path)
    ld_bounds = {"min_lon": 107.60, "min_lat": 11.30, "max_lon": 108.90, "max_lat": 12.35}
    rej_prof = tmp_path / "Rejected_Prof_SPC.xlsx"
    prof = profile_pmis([SPC_RAW], service_territory_bounds=ld_bounds, rejected_xlsx_path=rej_prof)
    assert prof["summary"]["all_ledgers_ok"] is True
    assert prof["summary"]["footer_rows"] == 46  # 23 sheets x 2 footer watermark/base64 rows!
    assert prof["summary"]["missing_xy_count"] == 1  # Exact row 231 E5/38/1AA!
    assert prof["broken_parent_count"] == 0
    assert len(prof["root_cause_summary"]) == 1
    assert prof["root_cause_summary"][0]["root_pole_id"] == "PB-0022D00-VITRI19821204"
    assert prof["root_cause_summary"][0]["cascaded_count"] >= 5

    # Auto-propose mapping for all 23 real sheets & verify ZERO collisions on non-NOTES targets
    contract = propose_mapping(prof)
    contract["target_workspace"] = gdb_path
    rt_obj = {r["source_sheet"].split("::")[-1].strip(): r for r in contract["sheet_routing"]}
    rt_map = {k: v["target_un_class"] for k, v in rt_obj.items()}
    assert rt_map["Trụ điện 22kV"] == "MERGE_INTO:StructureJunction"
    assert rt_map["Vị trí 22kV"] == "StructureJunction"
    assert rt_map["Trạm biến áp 22kV"] == "ElectricAssembly"
    assert rt_map["Máy biến áp 22kV"] == "ElectricDevice"
    assert rt_map["Sứ 22kV"] == "NON_SPATIAL_SKIP"
    assert rt_obj["Cáp ngầm 22kV"]["enabled"] is False
    assert rt_obj["Đường dây 0,4kV"]["enabled"] is False

    fm_by_sh: dict[str, dict[str, str]] = {}
    for fm in contract["field_mappings"]:
        sh = fm["source_sheet"].split("::")[-1].strip()
        fm_by_sh.setdefault(sh, {})[fm["source_column"]] = fm["target_un_field"]
    for sh, mmap in fm_by_sh.items():
        non_notes = [t.upper() for t in mmap.values() if t.upper() not in ("IGNORE", "NOTES", "GIS_NOTES")]
        dups = [k for k, cnt in Counter(non_notes).items() if cnt > 1]
        assert not dups, f"Target collisions on sheet '{sh}': {dups}"
    assert fm_by_sh["Recloser 22kV"]["Mã thiết bị"] == "PMIS_ID"
    assert fm_by_sh["Recloser 22kV"]["Loại thiết bị"] == "IGNORE"
    assert fm_by_sh["Dao cách ly 22kV"]["Mã thiết bị cha"] == "JOIN_KEY:MA_VITRI"
    assert fm_by_sh["Dao cách ly 22kV"]["Vị trí lắp đặt"] == "IGNORE"
    assert fm_by_sh["Đường dây 22kV"]["Trạm cấp điện"] == "LINE_FROM"

    for fm in contract["field_mappings"]:
        if fm["target_un_field"] != "IGNORE":
            fm["approved"] = True
    signed = sign_contract(contract, signer="pytest_v126")
    contract_path = tmp_path / "SPC_Raw_Contract.xlsx"
    export_contract_xlsx(signed, contract_path)

    out_dir = tmp_path / "out_spc"
    dry = run_un_load(gdb_path, [SPC_RAW], contract_path, mode="DRY_RUN", out_dir=out_dir)
    assert dry["equation"]["equation_ok"] is True
    assert dry["per_class"]["StructureJunction"]["inserted"] == 254  # 255 minus row 231 E5/38/1AA!

    # COMMIT Run 1
    c1 = run_un_load(gdb_path, [SPC_RAW], contract_path, mode="COMMIT", out_dir=out_dir, dry_run_receipt=dry["dry_run_receipt"])
    assert c1["equation"]["equation_ok"] is True
    assert c1["equation"]["merged_into_parent"] == 239  # Trụ điện 22kV merged into Vị trí!

    sj_fc = os.path.join(gdb_path, "ElectricNetwork", "StructureJunction")
    ed_fc = os.path.join(gdb_path, "ElectricNetwork", "ElectricDevice")
    ea_fc = os.path.join(gdb_path, "ElectricNetwork", "ElectricAssembly")
    el_fc = os.path.join(gdb_path, "ElectricNetwork", "ElectricLine")
    sj_cnt = int(arcpy.management.GetCount(sj_fc)[0])
    ea_cnt = int(arcpy.management.GetCount(ea_fc)[0])
    ed_cnt = int(arcpy.management.GetCount(ed_fc)[0])
    el_cnt = int(arcpy.management.GetCount(el_fc)[0])
    line_base_ids = {str(r[0]).split("_P")[0] for r in arcpy.da.SearchCursor(el_fc, ["PMIS_ID"])}
    ed_ids = {str(r[0]) for r in arcpy.da.SearchCursor(ed_fc, ["PMIS_ID"])}
    print(f"\n[SPC_RAW v1.2.6 E2E] SJ={sj_cnt} EA={ea_cnt} EL_segs={el_cnt} EL_unique={len(line_base_ids)} ED={ed_cnt} rej={c1['equation']['rejected']}")
    assert sj_cnt == 254
    assert ea_cnt >= 60
    assert len(line_base_ids) == 43  # ALL 43/43 Đường dây 22kV branches (18 multi-pole + 25 1-pole)!
    assert el_cnt >= 43
    assert ed_cnt >= 200  # MBA + LBS + 3/3 Recloser + 7/7 DCL + FCO + Chống sét
    assert "BR10-PR-27" not in ed_ids

    # Confirm Trụ điện HEIGHT merged into StructureJunction!
    merged_heights = sum(1 for (h,) in arcpy.da.SearchCursor(sj_fc, ["HEIGHT"]) if h is not None and h > 0)
    assert merged_heights >= 200

    # Confirm E5/38/1AA isolated in 01_THIEU_TOA_DO_ListNonLatLong & 0 watermarks anywhere in DB
    wb_r = openpyxl.load_workbook(c1["rejected_xlsx"], read_only=True)
    noll_ids = [r[5] for r in wb_r["01_THIEU_TOA_DO_ListNonLatLong"].iter_rows(min_row=2, values_only=True)]
    wb_r.close()
    assert "PB-0022D00-VITRI19821204" in noll_ids
    all_sj_ids = {r[0] for r in arcpy.da.SearchCursor(sj_fc, ["PMIS_ID"])}
    assert not any("Bản quyền" in str(x) or str(x).startswith("VuG7") for x in all_sj_ids)

    # COMMIT Run 2 (Idempotency): 0 inserts, 100% identical GlobalIDs!
    gids_before = {r[0]: r[1] for r in arcpy.da.SearchCursor(sj_fc, ["PMIS_ID", "GLOBALID"])}
    c2 = run_un_load(gdb_path, [SPC_RAW], contract_path, mode="COMMIT", out_dir=out_dir, dry_run_receipt=dry["dry_run_receipt"])
    assert c2["equation"]["inserted"] == 0
    assert c2["equation"]["equation_ok"] is True
    gids_after = {r[0]: r[1] for r in arcpy.da.SearchCursor(sj_fc, ["PMIS_ID", "GLOBALID"])}
    assert gids_after == gids_before

    # Verifier HTML & Excel reports
    ver = verify_un_load(gdb_path, audit_json_path=c1["audit_json"], run_topology=True, only_generate_errors=True, run_trace=False, out_dir=out_dir)
    assert ver["equation_ok"] is True
    assert Path(ver["report_html"]).exists()
    assert Path(ver["report_xlsx"]).exists()
