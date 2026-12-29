"""Phase 7 regression tests (SVT_UN v1.2.1 audit fixes):
1. Recursive SQL subfolder discovery (rglob) + exclude_patterns (*_all_*.sql).
2. Folder export_clean_excel with colliding sheet names across multiple .xlsx files.
3. pmis_profiler pole indexing does not stop at 20,000 rows for pole sheets.
4. un_loader SPLIT_ASSEMBLY_JUNCTION rejected OOB parent keeps equation_ok=True without duplicate _BUS row.
5. un_loader multi-batch equipment-only load auto-joins coords from existing UN StructureJunction poles.
6. un_verifier marks passed=False when topology_status or trace_status starts with 'WARN:'.
7. _find_un_associations_table resolves high UN numeric ID (e.g. UN_406_Associations) in O(1) from domain name.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from unittest.mock import patch

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "python"
if str(PY_DIR) not in sys.path:
    sys.path.insert(0, str(PY_DIR))

from svt_un.excel_viewer import export_clean_excel
from svt_un.mapping_studio import export_contract_xlsx, sign_contract
from svt_un.pmis_profiler import profile_pmis
from svt_un.schema_audit import _extract_un_numeric_id, audit_un_schema
from svt_un.sql_viewer import discover_sql_files
from svt_un.un_loader import _find_un_associations_table, run_un_load
from svt_un.un_verifier import verify_un_load
from test_phase3_geometry_and_loader import _build_staging_un_gdb


def test_sql_rglob_and_exclude_merged(tmp_path: Path):
    sub = tmp_path / "nested" / "sub"
    sub.mkdir(parents=True)
    f1 = tmp_path / "tuyen_471.sql"
    f2 = sub / "tuyen_472.sql"
    f3 = sub / "insert_all_merged.sql"
    for f in (f1, f2, f3):
        f.write_text("-- stub\n", encoding="utf-8")

    inc, exc = discover_sql_files([tmp_path], exclude_patterns=["*_all_*.sql"])
    inc_names = {p.name for p in inc}
    exc_names = {p.name for p, _ in exc}
    assert inc_names == {"tuyen_471.sql", "tuyen_472.sql"}
    assert exc_names == {"insert_all_merged.sql"}


def test_export_clean_excel_folder_with_colliding_sheets(tmp_path: Path):
    in_dir = tmp_path / "pmis_folder"
    in_dir.mkdir()
    for fname, val in (("fileA.xlsx", "VT-A1"), ("fileB.xlsx", "VT-B1")):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Cột"
        ws.append(["Mã thiết bị", "X", "Y"])
        ws.append([val, 108.45, 11.94])
        wb.save(in_dir / fname)

    out_xlsx = tmp_path / "clean_folder.xlsx"
    res = export_clean_excel(in_dir, out_xlsx)
    assert out_xlsx.exists()
    assert res["file_count"] == 2
    assert res["sheet_count"] == 2
    assert res["total_rows"] == 2

    wb_check = openpyxl.load_workbook(out_xlsx, read_only=True)
    try:
        assert len(wb_check.sheetnames) == 2
        assert len(set(wb_check.sheetnames)) == 2
    finally:
        wb_check.close()


def test_extract_un_numeric_id_and_o1_associations_lookup():
    domains = {
        "ElectricUN_406_IsDirty": {},
        "ElectricUN_406_AssociationStatus": {},
    }
    assert _extract_un_numeric_id(domains) == "406"

    checked_paths: list[str] = []

    class _FakeArcpy:
        class env:
            workspace = ""

        @staticmethod
        def Exists(p: str) -> bool:
            checked_paths.append(p)
            return p.endswith("UNO.UN_406_Associations")

        @staticmethod
        def ListTables(pattern: str = ""):
            raise AssertionError("Should not fall back to ListTables when domain ID matched!")

    found = _find_un_associations_table(
        _FakeArcpy,
        r"c:\fake\EUNDemo_uno.sde",
        {"StructureJunction": "UNO.StructureJunction"},
        domains=domains,
    )
    assert found is not None and found.endswith("UNO.UN_406_Associations")
    # O(1): only checked prefixes for UN_406_Associations, never a 1..34 loop
    assert len(checked_paths) <= 2


def test_pmis_profiler_indexes_poles_past_20k_rows(tmp_path: Path):
    # Minimal pole sheet with 20,002 rows so the last pole (VT-20002) is beyond the old 20,000 cutoff
    excel_path = tmp_path / "big_poles.xlsx"
    wb = openpyxl.Workbook(write_only=True)
    ws_p = wb.create_sheet("Cột")
    ws_p.append(["Mã thiết bị", "X", "Y"])
    for i in range(1, 20003):
        ws_p.append([f"VT-{i}", 108.45, 11.94])
    ws_m = wb.create_sheet("MBA")
    ws_m.append(["Mã thiết bị", "Mã thiết bị cha"])
    ws_m.append(["MBA-LAST", "VT-20002"])
    wb.save(excel_path)

    res = profile_pmis([excel_path], rejected_xlsx_path=tmp_path / "rej.xlsx")
    by_sh = {s["sheet_name"]: s for s in res["sheets"]}
    assert by_sh["Cột"]["row_count"] == 20002
    assert by_sh["MBA"]["joined_ok_count"] == 1
    assert by_sh["MBA"]["joined_miss_count"] == 0


def test_split_assembly_oob_and_multibatch_existing_poles(tmp_path: Path):
    import arcpy

    gdb_path = _build_staging_un_gdb(tmp_path)
    ej_path = os.path.join(gdb_path, "ElectricNetwork", "ElectricJunction")
    arcpy.management.AddFields(ej_path, [["PMIS_ID", "TEXT", "PMIS_ID", 50], ["NOTES", "TEXT", "NOTES", 255]])
    audit = audit_un_schema(gdb_path)
    assert audit["schema_ready"] is True

    # Batch 1: 1 valid pole (VT-01) + 1 OOB TBA (SPLIT_ASSEMBLY_JUNCTION) whose parent coord is far outside bounds
    xlsx1 = tmp_path / "batch1_pole_and_oob_tba.xlsx"
    wb1 = openpyxl.Workbook()
    ws_p = wb1.active
    ws_p.title = "Cột"
    ws_p.append(["Mã thiết bị", "Thiết bị/Công trình", "X", "Y"])
    ws_p.append(["VT-01", "Cột 1", 108.4500, 11.9400])
    ws_tba = wb1.create_sheet("TBA")
    ws_tba.append(["Mã thiết bị", "Thiết bị/Công trình", "X", "Y"])
    ws_tba.append(["TBA-OOB", "Trạm ngoài vùng", 105.0000, 21.0000])
    wb1.save(xlsx1)

    fn1 = xlsx1.name
    c1 = sign_contract({
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{fn1} :: Cột", "target_un_class": "StructureJunction", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "101", "asset_type": "1", "terminal_config": "", "enabled": True},
            {"source_sheet": f"{fn1} :: TBA", "target_un_class": "SPLIT_ASSEMBLY_JUNCTION", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "301", "asset_type": "1", "terminal_config": "", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{fn1} :: Cột", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn1} :: Cột", "source_column": "X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn1} :: Cột", "source_column": "Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn1} :: TBA", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn1} :: TBA", "source_column": "X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn1} :: TBA", "source_column": "Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
        ],
        "domain_mappings": [],
    }, signer="pytest_v121")
    c1_path = tmp_path / "c1.xlsx"
    export_contract_xlsx(c1, c1_path, schema_catalog=audit["catalog"])

    dr1 = run_un_load(gdb_path, [xlsx1], c1_path, mode="DRY_RUN", export_preview_gdb=False, out_dir=tmp_path / "out1")
    assert dr1["equation"]["read_total"] == 2
    assert dr1["equation"]["rejected"] == 1  # ONLY TBA-OOB, NOT duplicate TBA-OOB_BUS!
    assert dr1["equation"]["split_extra_points"] == 0
    assert dr1["equation"]["equation_ok"] is True

    cm1 = run_un_load(
        gdb_path, [xlsx1], c1_path, mode="COMMIT", export_preview_gdb=False,
        out_dir=tmp_path / "out1_c", dry_run_receipt=dr1["dry_run_receipt"],
    )
    assert cm1["equation"]["inserted"] == 1
    assert cm1["equation"]["equation_ok"] is True

    # Batch 2: Equipment-only workbook referencing VT-01 already committed in UN (no Cột sheet!)
    xlsx2 = tmp_path / "batch2_mba_only.xlsx"
    wb2 = openpyxl.Workbook()
    ws_m = wb2.active
    ws_m.title = "MBA"
    ws_m.append(["Mã thiết bị", "Mã thiết bị cha"])
    ws_m.append(["MBA-B2", "VT-01"])
    wb2.save(xlsx2)

    fn2 = xlsx2.name
    c2 = sign_contract({
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{fn2} :: MBA", "target_un_class": "ElectricDevice", "coord_strategy": "Auto-Join qua Mã cha", "asset_group": "401", "asset_type": "1", "terminal_config": "2wXFR", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{fn2} :: MBA", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{fn2} :: MBA", "source_column": "Mã thiết bị cha", "target_un_field": "JOIN_KEY:MA_VITRI", "transform_or_domain": "", "confidence_pct": 98, "approved": True},
        ],
        "domain_mappings": [],
    }, signer="pytest_v121")
    c2_path = tmp_path / "c2.xlsx"
    export_contract_xlsx(c2, c2_path, schema_catalog=audit["catalog"])

    dr2 = run_un_load(gdb_path, [xlsx2], c2_path, mode="DRY_RUN", export_preview_gdb=False, out_dir=tmp_path / "out2")
    assert dr2["equation"]["inserted"] == 1
    assert dr2["equation"]["rejected"] == 0
    assert dr2["equation"]["equation_ok"] is True


def test_verifier_fails_when_topology_warns(tmp_path: Path):
    audit_json = tmp_path / "audit_fake.json"
    audit_json.write_text(json.dumps({
        "batch_id": "FAKE01",
        "equation": {"read_total": 1, "inserted": 1, "updated": 0, "skipped": 0, "rejected": 0, "equation_ok": True},
        "per_class": {},
    }), encoding="utf-8")

    fake_schema = {
        "feature_dataset": None,
        "un_path": None,
        "catalog": {"classes": {}},
    }
    # Force topology_status="WARN: ..." via mocking arcpy.un.EnableNetworkTopology failure
    gdb_path = _build_staging_un_gdb(tmp_path)
    with patch("arcpy.un.EnableNetworkTopology", side_effect=RuntimeError("Simulated topology failure")):
        res = verify_un_load(
            workspace=gdb_path,
            audit_json_path=audit_json,
            run_topology=True,
            run_trace=False,
            out_dir=tmp_path / "ver_out",
        )
    assert res["topology_status"].startswith("WARN:")
    assert res["passed"] is False
