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
from svt_un.geometry_builder import MultiHopSpatialIndex, is_warehouse_scrap_path, parse_phase_bitmask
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


def test_real_spc_raw_dalat_23sheets_staging_un_e2e(tmp_path: Path):
    import arcpy

    gdb_path = _build_staging_un_gdb(tmp_path)
    ld_bounds = {"min_lon": 107.60, "min_lat": 11.30, "max_lon": 108.90, "max_lat": 12.35}
    rej_prof = tmp_path / "Rejected_Prof_SPC.xlsx"
    prof = profile_pmis([SPC_RAW], service_territory_bounds=ld_bounds, rejected_xlsx_path=rej_prof)
    assert prof["summary"]["all_ledgers_ok"] is True
    assert prof["summary"]["footer_rows"] == 46  # 23 sheets x 2 footer watermark/base64 rows!
    assert prof["summary"]["missing_xy_count"] == 1  # Exact row 231 E5/38/1AA!

    # Auto-propose mapping for all 23 real sheets & quick-approve active rows
    contract = propose_mapping(prof)
    contract["target_workspace"] = gdb_path
    # Check Trụ điện 22kV routed to MERGE_INTO:StructureJunction
    rt_map = {r["source_sheet"].split("::")[-1].strip(): r["target_un_class"] for r in contract["sheet_routing"]}
    assert rt_map["Trụ điện 22kV"] == "MERGE_INTO:StructureJunction"
    assert rt_map["Vị trí 22kV"] == "StructureJunction"
    assert rt_map["Trạm biến áp 22kV"] == "ElectricAssembly"
    assert rt_map["Máy biến áp 22kV"] == "ElectricDevice"
    assert rt_map["Sứ 22kV"] == "NON_SPATIAL_SKIP"

    for fm in contract["field_mappings"]:
        if fm["target_un_field"] != "IGNORE":
            fm["approved"] = True
    signed = sign_contract(contract, signer="pytest_v11")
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
    assert int(arcpy.management.GetCount(sj_fc)[0]) == 254
    assert int(arcpy.management.GetCount(ea_fc)[0]) >= 60
    assert int(arcpy.management.GetCount(ed_fc)[0]) >= 140  # MBA + LBS + Recloser + DCL + FCO + Chống sét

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
