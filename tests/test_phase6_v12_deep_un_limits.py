"""Phase 6 deep-UN tests (v1.2.0):
1. Anti-Stacking Radial Offset (distinct coords + anchor CBD kept + spider-leg offset links).
2. Auto Terminal Assignment (MV/LV MBA 2wXFR High=1 / Low=2, CBD Source=1 / Load=2).
3. Full Staging Mobile GDB E2E: 1->2 Split (SPLIT_ASSEMBLY_JUNCTION), Non-Spatial Object table
   (StructureJunctionObject), SVT_Preview.gdb creation, Auto-Disable Topology, FROM/TODEVICETERMINAL
   written to ElectricLine, and reverse-order Safe Retire Delete (DELETE_RETIRED).
"""

from __future__ import annotations

import math
import os
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "python"
if str(PY_DIR) not in sys.path:
    sys.path.insert(0, str(PY_DIR))

from svt_un.geometry_builder import apply_anti_stacking_offset, assign_line_endpoint_terminals
from svt_un.mapping_studio import export_contract_xlsx, sign_contract
from svt_un.schema_audit import audit_un_schema
from svt_un.un_loader import run_un_load
from test_phase3_geometry_and_loader import _build_staging_un_gdb


def test_anti_stacking_radial_offset_keeps_anchor_and_separates_stack():
    pts = [
        {"pmis_id": "VT-01", "target_class": "StructureJunction", "terminal_config": "", "x": 1000.0, "y": 2000.0},
        {"pmis_id": "REC-01", "target_class": "ElectricDevice", "terminal_config": "CBD", "x": 1000.0, "y": 2000.0},
        {"pmis_id": "MBA-01", "target_class": "ElectricDevice", "terminal_config": "2wXFR", "x": 1000.0, "y": 2000.0},
        {"pmis_id": "FCO-01", "target_class": "ElectricDevice", "terminal_config": "CBD", "x": 1000.0, "y": 2000.0},
        {"pmis_id": "FCO-02", "target_class": "ElectricDevice", "terminal_config": "CBD", "x": 1000.0, "y": 2000.0},
    ]
    out_pts, links, cnt = apply_anti_stacking_offset(pts, radius_m=0.85, mode="RADIAL_OFFSET")
    assert cnt == 3
    assert len(links) == 3

    by_id = {p["pmis_id"]: p for p in out_pts}
    # Pole & anchor CBD Recloser stay untouched at exact (1000, 2000)
    assert by_id["VT-01"]["x"] == 1000.0 and by_id["VT-01"]["y"] == 2000.0
    assert by_id["REC-01"]["x"] == 1000.0 and by_id["REC-01"]["y"] == 2000.0
    # 3 shifted devices sit at exact radius 0.85m with 0 duplicate positions
    moved_xy = set()
    for mid in ("MBA-01", "FCO-01", "FCO-02"):
        dist = math.hypot(by_id[mid]["x"] - 1000.0, by_id[mid]["y"] - 2000.0)
        assert abs(dist - 0.85) < 1e-6
        moved_xy.add((round(by_id[mid]["x"], 4), round(by_id[mid]["y"], 4)))
        assert by_id[mid]["anchor_junction_id"] == "REC-01"
    assert len(moved_xy) == 3


def test_auto_terminal_assignment_mba_and_switchgear():
    pts = [
        {"pmis_id": "MBA-01", "target_class": "ElectricDevice", "terminal_config": "2wXFR", "x": 100.0, "y": 0.0},
        {"pmis_id": "REC-01", "target_class": "ElectricDevice", "terminal_config": "CBD", "x": 50.0, "y": 0.0},
    ]
    lines = [
        {"pmis_id": "MV_IN", "coords_xy": [(0.0, 0.0), (50.0, 0.0)], "attrs": {"NOMINALVOLTAGE": "22kV"}, "source_sheet": "DZ"},
        {"pmis_id": "MV_MID", "coords_xy": [(50.0, 0.0), (100.0, 0.0)], "attrs": {"NOMINALVOLTAGE": "22kV"}, "source_sheet": "DZ"},
        {"pmis_id": "LV_OUT", "coords_xy": [(100.0, 0.0), (150.0, 0.0)], "attrs": {"NOMINALVOLTAGE": "0.4kV"}, "source_sheet": "DZ 0.4"},
    ]
    tcs = [
        {"name": "2wXFR", "upstream_id": 1, "downstream_id": 2},
        {"name": "CBD", "upstream_id": 1, "downstream_id": 2},
    ]
    out_lines, cnt = assign_line_endpoint_terminals(lines, pts, terminal_configs=tcs)
    assert cnt == 4
    lm = {l["pmis_id"]: l for l in out_lines}
    assert lm["MV_IN"]["to_terminal_id"] == 1     # entering CBD source
    assert lm["MV_MID"]["from_terminal_id"] == 2  # leaving CBD load
    assert lm["MV_MID"]["to_terminal_id"] == 1    # MV entering MBA High
    assert lm["LV_OUT"]["from_terminal_id"] == 2  # LV leaving MBA Low


def test_staging_v12_split_nonspatial_preview_terminals_and_retire(tmp_path: Path):
    import arcpy

    gdb_path = _build_staging_un_gdb(tmp_path)
    # Add PMIS_ID to StructureJunctionObject & ElectricJunction for non-spatial + 1->2 split tests!
    sjo_path = os.path.join(gdb_path, "main.StructureJunctionObject")
    if not arcpy.Exists(sjo_path):
        sjo_path = os.path.join(gdb_path, "StructureJunctionObject")
    ej_path = os.path.join(gdb_path, "ElectricNetwork", "ElectricJunction")
    arcpy.management.AddFields(sjo_path, [["PMIS_ID", "TEXT", "PMIS_ID", 50], ["NOTES", "TEXT", "NOTES", 255]])
    arcpy.management.AddFields(ej_path, [["PMIS_ID", "TEXT", "PMIS_ID", 50], ["NOTES", "TEXT", "NOTES", 255]])

    audit = audit_un_schema(gdb_path)
    assert audit["schema_ready"] is True
    assert "StructureJunctionObject" in audit["catalog"]["non_spatial_objects"]
    assert "terminal_configs" in audit["catalog"]
    assert "rules_summary" in audit["catalog"]

    # Build Excel: 2 poles, 1 TBA (1->2 split), 1 line, 1 MBA + 1 FCO stacked on VT-02, 1 non-spatial Sứ 22kV
    excel_path = tmp_path / "PMIS_v12_Test.xlsx"
    wb = openpyxl.Workbook()
    ws_p = wb.active
    ws_p.title = "Cột"
    ws_p.append(["Mã thiết bị", "Thiết bị/Công trình", "MA_DUONGDAY", "STTPMIS", "X", "Y", "Tình trạng vận hành"])
    ws_p.append(["VT-01", "Cột 1", "DZ-1", 1, 11.9400, 108.4500, "Vận hành"])
    ws_p.append(["VT-02", "Cột 2", "DZ-1", 2, 11.9410, 108.4510, "Vận hành"])

    ws_tba = wb.create_sheet("TBA")
    ws_tba.append(["Mã thiết bị", "Thiết bị/Công trình", "Mã thiết bị cha", "Tình trạng vận hành"])
    ws_tba.append(["TBA-01", "Trạm Đà Lạt", "VT-02", "Vận hành"])

    ws_dz = wb.create_sheet("DZ")
    ws_dz.append(["Mã thiết bị", "Thiết bị/Công trình", "Điểm đầu", "Điện áp vận hành"])
    ws_dz.append(["DZ-1", "Tuyến 1", "VT-01", "22kV"])

    ws_mba = wb.create_sheet("MBA")
    ws_mba.append(["Mã thiết bị", "Thiết bị/Công trình", "Mã thiết bị cha", "Tình trạng vận hành"])
    ws_mba.append(["MBA-01", "MBA 1", "TBA-01", "Vận hành"])

    ws_fco = wb.create_sheet("FCO")
    ws_fco.append(["Mã thiết bị", "Thiết bị/Công trình", "Mã thiết bị cha", "Tình trạng vận hành"])
    ws_fco.append(["FCO-01", "FCO 1", "TBA-01", "Vận hành"])

    ws_su = wb.create_sheet("Sứ 22kV")
    ws_su.append(["Mã thiết bị", "Thiết bị/Công trình", "Mã thiết bị cha", "Tình trạng vận hành"])
    ws_su.append(["SU-01", "Sứ đứng 22kV", "VT-01", "Vận hành"])
    wb.save(excel_path)

    fn = excel_path.name
    contract = {
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{fn} :: Cột", "target_un_class": "StructureJunction", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "101", "asset_type": "1", "terminal_config": "", "enabled": True},
            {"source_sheet": f"{fn} :: TBA", "target_un_class": "SPLIT_ASSEMBLY_JUNCTION", "coord_strategy": "Auto-Join qua Mã cha", "asset_group": "301", "asset_type": "1", "terminal_config": "", "enabled": True},
            {"source_sheet": f"{fn} :: DZ", "target_un_class": "ElectricLine", "coord_strategy": "Dựng Polyline Z từ Cột", "asset_group": "201", "asset_type": "1", "terminal_config": "", "enabled": True},
            {"source_sheet": f"{fn} :: MBA", "target_un_class": "ElectricDevice", "coord_strategy": "Auto-Join qua Mã cha", "asset_group": "401", "asset_type": "1", "terminal_config": "2wXFR", "enabled": True},
            {"source_sheet": f"{fn} :: FCO", "target_un_class": "ElectricDevice", "coord_strategy": "Auto-Join qua Mã cha", "asset_group": "401", "asset_type": "1", "terminal_config": "CBD", "enabled": True},
            {"source_sheet": f"{fn} :: Sứ 22kV", "target_un_class": "StructureJunctionObject", "coord_strategy": "Phụ kiện / Non-Spatial", "asset_group": "0", "asset_type": "0", "terminal_config": "", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{fn} :: Cột", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: Cột", "source_column": "Thiết bị/Công trình", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{fn} :: Cột", "source_column": "STTPMIS", "target_un_field": "SORT_KEY:STTPMIS", "transform_or_domain": "", "confidence_pct": 96, "approved": True},
            {"source_sheet": f"{fn} :: Cột", "source_column": "X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: Cột", "source_column": "Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: TBA", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: TBA", "source_column": "Thiết bị/Công trình", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{fn} :: TBA", "source_column": "Mã thiết bị cha", "target_un_field": "JOIN_KEY:MA_VITRI", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
            {"source_sheet": f"{fn} :: DZ", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: DZ", "source_column": "Điểm đầu", "target_un_field": "LINE_FROM", "transform_or_domain": "", "confidence_pct": 96, "approved": True},
            {"source_sheet": f"{fn} :: DZ", "source_column": "Điện áp vận hành", "target_un_field": "NOMINALVOLTAGE", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{fn} :: MBA", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: MBA", "source_column": "Mã thiết bị cha", "target_un_field": "JOIN_KEY:MA_VITRI", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
            {"source_sheet": f"{fn} :: FCO", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: FCO", "source_column": "Mã thiết bị cha", "target_un_field": "JOIN_KEY:MA_VITRI", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
            {"source_sheet": f"{fn} :: Sứ 22kV", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn} :: Sứ 22kV", "source_column": "Thiết bị/Công trình", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{fn} :: Sứ 22kV", "source_column": "Mã thiết bị cha", "target_un_field": "JOIN_KEY:MA_VITRI", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
        ],
        "domain_mappings": [],
    }
    signed = sign_contract(contract, signer="pytest_v12")
    contract_path = tmp_path / "Contract_v12.xlsx"
    export_contract_xlsx(signed, contract_path)

    out_dir = tmp_path / "out_v12"
    dry = run_un_load(gdb_path, [excel_path], contract_path, mode="DRY_RUN", out_dir=out_dir, anti_stacking_mode="RADIAL_OFFSET", offset_radius_m=0.85, export_preview_gdb=True)
    assert dry["equation"]["equation_ok"] is True
    assert dry["offset_count"] >= 3  # TBA, TBA_BUS, MBA shifted away from anchor FCO-01!
    assert dry["assigned_terminals"] >= 1
    assert dry["preview_gdb"] and Path(dry["preview_gdb"]).exists()
    for pfc in ("Preview_Poles", "Preview_Devices", "Preview_Lines", "Preview_Offset_Links"):
        assert arcpy.Exists(os.path.join(dry["preview_gdb"], pfc))

    c1 = run_un_load(gdb_path, [excel_path], contract_path, mode="COMMIT", out_dir=out_dir, dry_run_receipt=dry["dry_run_receipt"], anti_stacking_mode="RADIAL_OFFSET", offset_radius_m=0.85, auto_disable_topology=True)
    assert c1["equation"]["equation_ok"] is True
    assert c1["equation"]["split_extra_points"] == 1
    assert int(arcpy.management.GetCount(os.path.join(gdb_path, "ElectricNetwork", "ElectricAssembly"))[0]) == 1
    assert int(arcpy.management.GetCount(ej_path)[0]) == 1  # Companion TBA-01_BUS created!
    assert int(arcpy.management.GetCount(sjo_path)[0]) == 1  # Non-spatial Sứ 22kV loaded!
    assert int(arcpy.management.GetCount(os.path.join(gdb_path, "ElectricNetwork", "ElectricDevice"))[0]) == 2

    assert c1["association_attach_count"] >= 1
    assert c1["association_contain_count"] >= 1
    assert c1["association_conn_count"] >= 1

    # Verify TODEVICETERMINAL == 1 was written cleanly onto ElectricLine!
    el_rows = list(arcpy.da.SearchCursor(os.path.join(gdb_path, "ElectricNetwork", "ElectricLine"), ["PMIS_ID", "TODEVICETERMINAL"]))
    assert el_rows and el_rows[0][1] == 1

    # Verify Safe Retire Delete (flip FCO-01 to 'Thanh lý' -> unlink associations & delete cleanly on DELETE_RETIRED run!)
    wb2 = openpyxl.load_workbook(excel_path)
    wb2["FCO"]["D2"] = "Thanh lý"
    wb2.save(excel_path)
    wb2.close()

    c2 = run_un_load(gdb_path, [excel_path], contract_path, mode="COMMIT", out_dir=out_dir, dry_run_receipt=dry["dry_run_receipt"], retire_mode="DELETE_RETIRED", auto_disable_topology=True)
    assert c2["removed_retired_associations"] >= 1
    assert c2["deleted_retired_count"] == 1
    assert int(arcpy.management.GetCount(os.path.join(gdb_path, "ElectricNetwork", "ElectricDevice"))[0]) == 1
