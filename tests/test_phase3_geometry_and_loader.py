"""Phase 3 tests: Geometry synthesis unit tests + REAL isolated Staging Mobile GDB Utility Network Integration Test (DRY-RUN, COMMIT Run 1, Idempotent COMMIT Run 2)."""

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

from svt_un.geometry_builder import (
    auto_join_equipment_coords,
    build_pole_index,
    build_tree_ordered_polylines,
    check_within_bounds,
    controlled_snap_and_split,
    parse_xy_pair,
)
from svt_un.mapping_studio import export_contract_xlsx, sign_contract
from svt_un.schema_audit import audit_un_schema
from svt_un.un_loader import run_un_load


def test_parse_xy_and_vn_latlon_autoswap():
    lon, lat, sw = parse_xy_pair(combined_raw="16.06954 108.18744")
    assert sw is True
    assert abs(lon - 108.18744) < 1e-6 and abs(lat - 16.06954) < 1e-6

    lon2, lat2, sw2 = parse_xy_pair(x_raw="108,4512", y_raw="11,9404")
    assert sw2 is False
    assert abs(lon2 - 108.4512) < 1e-6 and abs(lat2 - 11.9404) < 1e-6


def test_bounds_auto_join_and_tree_polyline_order():
    ld = {"min_lon": 107.6688, "min_lat": 11.3618, "max_lon": 108.8640, "max_lat": 12.3263}
    ok_in, d_in = check_within_bounds(108.45, 11.94, ld)
    assert ok_in is True and d_in == 0.0
    ok_out, d_out = check_within_bounds(108.20, 16.07, ld)
    assert ok_out is False and d_out > 400_000

    poles = [
        {"pmis_id": "VT-03", "join_key": "VT-03", "feeder": "DZ-471", "sort_key": 3, "lon": 108.453, "lat": 11.940},
        {"pmis_id": "VT-01", "join_key": "VT-01", "feeder": "DZ-471", "sort_key": 1, "lon": 108.451, "lat": 11.940},
        {"pmis_id": "VT-02", "join_key": "VT-02", "feeder": "DZ-471", "sort_key": 2, "lon": 108.452, "lat": 11.940},
    ]
    pidx = build_pole_index(poles)
    eq = [
        {"pmis_id": "MBA-01", "join_key": "VT-02", "lon": None, "lat": None},
        {"pmis_id": "MBA-MISS", "join_key": "VT-999", "lon": None, "lat": None},
    ]
    resolved, unmatched, jcnt = auto_join_equipment_coords(eq, pidx)
    assert jcnt == 1 and len(resolved) == 1 and len(unmatched) == 1
    assert abs(resolved[0]["lon"] - 108.452) < 1e-6

    # STTPMIS forces exact order VT-01 -> VT-02 -> VT-03 (never zigzagging!)
    lines, unres = build_tree_ordered_polylines([{"pmis_id": "DZ-471", "line_from": "VT-01"}], poles)
    assert len(lines) == 1 and not unres
    assert lines[0]["ordered_pole_ids"] == ["VT-01", "VT-02", "VT-03"]


def test_controlled_snap_and_inline_split():
    lines = [{"pmis_id": "DZ-471", "coords_xy": [(0.0, 0.0), (100.0, 0.0)]}]
    pts = [
        {"pmis_id": "REC-01", "target_class": "ElectricDevice", "terminal_config": "CBD", "x": 50.0, "y": 0.30},
        {"pmis_id": "LBS-FAR", "target_class": "ElectricDevice", "terminal_config": "CBD", "x": 75.0, "y": 2.50},
    ]
    spts, slines, warns, rejs = controlled_snap_and_split(pts, lines, tolerance_m=0.50, split_inline=True)
    assert len(warns) == 1 and warns[0]["pmis_id"] == "REC-01"
    assert abs(spts[0]["y"] - 0.0) < 1e-6
    assert len(rejs) == 1 and rejs[0]["pmis_id"] == "LBS-FAR"
    # Line split into 2 segments at x=50
    assert len(slines) == 2
    assert slines[0]["pmis_id"] == "DZ-471_P1" and slines[1]["pmis_id"] == "DZ-471_P2"


def _build_staging_un_gdb(tmp_path: Path) -> str:
    """Create an isolated staging Mobile GDB UN with Subtypes, Domains, PMIS_ID, Tiers & Rules (schema_ready == True)."""
    import arcpy

    gdb_path = str(tmp_path / "SVT_UN_Staging.geodatabase")
    arcpy.management.CreateMobileGDB(str(tmp_path), "SVT_UN_Staging")
    sr = arcpy.SpatialReference(3857)
    dts = os.path.join(gdb_path, "ElectricNetwork")
    arcpy.management.CreateFeatureDataset(gdb_path, "ElectricNetwork", sr)
    st_fc = os.path.join(dts, "ServiceTerritory")
    arcpy.management.CreateFeatureclass(dts, "ServiceTerritory", "POLYGON", has_m="ENABLED", has_z="ENABLED", spatial_reference=sr)

    # Lâm Đồng box projected to EPSG:3857
    sr4326 = arcpy.SpatialReference(4326)
    p1 = arcpy.PointGeometry(arcpy.Point(107.60, 11.30), sr4326).projectAs(sr).firstPoint
    p2 = arcpy.PointGeometry(arcpy.Point(108.90, 12.35), sr4326).projectAs(sr).firstPoint
    ring = arcpy.Array([
        arcpy.Point(p1.X, p1.Y, 0, 0),
        arcpy.Point(p2.X, p1.Y, 0, 0),
        arcpy.Point(p2.X, p2.Y, 0, 0),
        arcpy.Point(p1.X, p2.Y, 0, 0),
        arcpy.Point(p1.X, p1.Y, 0, 0),
    ])
    with arcpy.da.InsertCursor(st_fc, ["SHAPE@"]) as cur:
        cur.insertRow([arcpy.Polygon(ring, sr, True, True)])

    un_path = os.path.join(dts, "SVT_ElectricUN")
    arcpy.un.CreateUtilityNetwork(dts, "SVT_ElectricUN", st_fc)
    arcpy.un.AddDomainNetwork(un_path, "Electric", "HIERARCHICAL", "SOURCE", "Luoi Dien Staging")

    # Add EVN business fields + Subtypes + Coded Domains (all ASSETTYPE <= 1023, SplitPolicy=DUPLICATE)
    class_configs = [
        ("StructureJunction", 101, "Pole", "AT_SJ_101", {1: "Cot BTLT"}, [("PMIS_ID", "TEXT", 50), ("HEIGHT", "DOUBLE", None), ("NOTES", "TEXT", 255), ("GIS_NOTES", "TEXT", 255)]),
        ("ElectricAssembly", 301, "Substation", "AT_EA_301", {1: "Tram Bien Ap"}, [("PMIS_ID", "TEXT", 50), ("NOTES", "TEXT", 255), ("GIS_NOTES", "TEXT", 255)]),
        ("ElectricLine", 201, "MV Line", "AT_EL_201", {1: "Duong day 22kV"}, [("PMIS_ID", "TEXT", 50), ("NOMINALVOLTAGE", "TEXT", 30), ("NOTES", "TEXT", 255), ("GIS_NOTES", "TEXT", 255)]),
        ("ElectricDevice", 401, "Transformer", "AT_ED_401", {1: "MBA 22kV"}, [("PMIS_ID", "TEXT", 50), ("RATED_POWER_KVA", "DOUBLE", None), ("NOTES", "TEXT", 255), ("GIS_NOTES", "TEXT", 255)]),
    ]
    for cname, ag, ag_name, dname, dvals, flds in class_configs:
        fc = os.path.join(dts, cname)
        arcpy.management.AddFields(fc, [[fn, ft, fn, fl] for fn, ft, fl in flds])
        arcpy.management.CreateDomain(gdb_path, dname, dname, "SHORT", "CODED", "DUPLICATE", "DEFAULT")
        for k, v in dvals.items():
            arcpy.management.AddCodedValueToDomain(gdb_path, dname, k, v)
        arcpy.management.AddSubtype(fc, ag, ag_name)
        arcpy.management.AssignDomainToField(fc, "ASSETTYPE", dname, str(ag))
        arcpy.management.AssignDefaultToField(fc, "ASSETTYPE", 1, str(ag))

    # Add Tier Group & Tier while tables are EMPTY
    arcpy.un.AddTierGroup(un_path, "Electric", "MV_Group")
    arcpy.un.AddTier(
        in_utility_network=un_path,
        domain_network="Electric",
        name="MV_22kV",
        rank=1,
        topology_type="MESH",
        tier_group_name="MV_Group",
        subnetwork_field_name="MV_SUBNETWORK",
    )
    return gdb_path


def _write_sample_pmis_and_contract(tmp_path: Path, gdb_path: str) -> tuple[Path, Path]:
    excel_path = tmp_path / "PMIS_Staging_Sample.xlsx"
    wb = openpyxl.Workbook()

    ws_cot = wb.active
    ws_cot.title = "Cột"
    ws_cot.append(["Mã đối tượng", "Tên thiết bị", "MA_DUONGDAY", "STTPMIS", "Tọa độ X", "Tọa độ Y", "Chiều cao"])
    ws_cot.append(["VT-01", "Cột 1", "DZ-471", 1, 108.4500, 11.9400, 12.0])
    ws_cot.append(["VT-02", "Cột 2", "DZ-471", 2, 108.4510, 11.9400, 12.0])
    ws_cot.append(["VT-03", "Cột 3", "DZ-471", 3, 108.4520, 11.9400, 14.0])
    # Deliberately bad rows: 1 out-of-bounds, 1 blank PMIS_ID
    ws_cot.append(["VT-OOB", "Cột Đà Nẵng", "DZ-471", 4, 108.2000, 16.0700, 12.0])
    ws_cot.append(["", "Cột trống ID", "DZ-471", 5, 108.4530, 11.9400, 12.0])

    ws_dz = wb.create_sheet("DZ")
    ws_dz.append(["Mã đối tượng", "Tên thiết bị", "Điểm đầu", "Điểm cuối", "Điện áp làm việc"])
    ws_dz.append(["DZ-471", "Tuyến 471 Đà Lạt", "VT-01", "VT-03", "22kV"])

    ws_mba = wb.create_sheet("MBA")
    ws_mba.append(["Mã đối tượng", "Tên thiết bị", "Vị trí lắp đặt", "Công suất"])
    ws_mba.append(["MBA-01", "MBA Đà Lạt 1", "VT-02", 400])

    wb.save(excel_path)

    contract = {
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{excel_path.name} :: Cột", "target_un_class": "StructureJunction", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "101", "asset_type": "1", "terminal_config": "", "enabled": True},
            {"source_sheet": f"{excel_path.name} :: DZ", "target_un_class": "ElectricLine", "coord_strategy": "Dựng Polyline Z từ Cột", "asset_group": "201", "asset_type": "1", "terminal_config": "", "enabled": True},
            {"source_sheet": f"{excel_path.name} :: MBA", "target_un_class": "ElectricDevice", "coord_strategy": "Auto-Join qua MA_VITRI", "asset_group": "401", "asset_type": "1", "terminal_config": "", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{excel_path.name} :: Cột", "source_column": "Mã đối tượng", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{excel_path.name} :: Cột", "source_column": "Tên thiết bị", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{excel_path.name} :: Cột", "source_column": "STTPMIS", "target_un_field": "SORT_KEY:STTPMIS", "transform_or_domain": "", "confidence_pct": 96, "approved": True},
            {"source_sheet": f"{excel_path.name} :: Cột", "source_column": "Tọa độ X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{excel_path.name} :: Cột", "source_column": "Tọa độ Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{excel_path.name} :: Cột", "source_column": "Chiều cao", "target_un_field": "HEIGHT", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
            {"source_sheet": f"{excel_path.name} :: DZ", "source_column": "Mã đối tượng", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{excel_path.name} :: DZ", "source_column": "Tên thiết bị", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{excel_path.name} :: DZ", "source_column": "Điểm đầu", "target_un_field": "LINE_FROM", "transform_or_domain": "", "confidence_pct": 96, "approved": True},
            {"source_sheet": f"{excel_path.name} :: DZ", "source_column": "Điện áp làm việc", "target_un_field": "NOMINALVOLTAGE", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{excel_path.name} :: MBA", "source_column": "Mã đối tượng", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{excel_path.name} :: MBA", "source_column": "Tên thiết bị", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{excel_path.name} :: MBA", "source_column": "Vị trí lắp đặt", "target_un_field": "JOIN_KEY:MA_VITRI", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
            {"source_sheet": f"{excel_path.name} :: MBA", "source_column": "Công suất", "target_un_field": "RATED_POWER_KVA", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
        ],
        "domain_mappings": [],
    }
    signed = sign_contract(contract, signer="pytest")
    contract_path = tmp_path / "PMIS_to_UN_Contract.xlsx"
    export_contract_xlsx(signed, contract_path)
    return excel_path, contract_path


def test_staging_mobile_gdb_dry_run_commit_and_idempotency(tmp_path: Path):
    import arcpy

    gdb_path = _build_staging_un_gdb(tmp_path)
    audit = audit_un_schema(gdb_path)
    assert audit["schema_ready"] is True, audit["checks"]

    excel_path, contract_path = _write_sample_pmis_and_contract(tmp_path, gdb_path)
    out_dir = tmp_path / "out"

    # Gate 3 enforcement: COMMIT without dry-run receipt MUST fail
    with pytest.raises(RuntimeError, match="DRY-RUN"):
        run_un_load(gdb_path, [excel_path], contract_path, mode="COMMIT", out_dir=out_dir)

    # DRY-RUN: writes 0 records, quarantines 2 bad rows
    dry = run_un_load(gdb_path, [excel_path], contract_path, mode="DRY_RUN", out_dir=out_dir)
    assert dry["equation"]["read_total"] == 7
    assert dry["equation"]["inserted"] == 5  # 3 poles + 1 line + 1 MBA
    assert dry["equation"]["rejected"] == 2  # 1 OOB + 1 blank PMIS_ID
    assert dry["dry_run_receipt"]
    assert dry["rejected_xlsx"] and Path(dry["rejected_xlsx"]).exists()
    assert int(arcpy.management.GetCount(os.path.join(gdb_path, "ElectricNetwork", "StructureJunction"))[0]) == 0

    # COMMIT Run 1
    c1 = run_un_load(gdb_path, [excel_path], contract_path, mode="COMMIT", out_dir=out_dir, dry_run_receipt=dry["dry_run_receipt"])
    assert c1["equation"]["inserted"] == 5
    assert c1["equation"]["updated"] == 0
    assert c1["equation"]["rejected"] == 2

    sj_fc = os.path.join(gdb_path, "ElectricNetwork", "StructureJunction")
    el_fc = os.path.join(gdb_path, "ElectricNetwork", "ElectricLine")
    ed_fc = os.path.join(gdb_path, "ElectricNetwork", "ElectricDevice")
    assert int(arcpy.management.GetCount(sj_fc)[0]) == 3
    assert int(arcpy.management.GetCount(el_fc)[0]) == 1
    assert int(arcpy.management.GetCount(ed_fc)[0]) == 1

    # Capture GlobalIDs after Run 1
    gids_before = {r[0]: r[1] for r in arcpy.da.SearchCursor(sj_fc, ["PMIS_ID", "GLOBALID"])}

    # COMMIT Run 2 (Idempotency): 0 inserts, 5 updates, 100% identical GlobalIDs!
    c2 = run_un_load(gdb_path, [excel_path], contract_path, mode="COMMIT", out_dir=out_dir, dry_run_receipt=dry["dry_run_receipt"])
    assert c2["equation"]["inserted"] == 0
    assert c2["equation"]["updated"] == 5
    gids_after = {r[0]: r[1] for r in arcpy.da.SearchCursor(sj_fc, ["PMIS_ID", "GLOBALID"])}
    assert gids_after == gids_before
