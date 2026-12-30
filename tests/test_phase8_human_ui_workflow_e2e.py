"""Phase 8 human QA/PM step-by-step workflow tests (SVT_UN v1.2.2):
1. Incremental multi-file SQL workflow (add file 1 -> add file 2 -> 3-layer Excel export -> ERR-FILE-LOCK check).
2. Cross-folder incremental multi-file Excel workflow (inspect + export_clean_excel + profile_pmis Multi-Hop).
3. Self-ingestion guard when PMIS_to_UN_Contract.xlsx / Rejected_Rows.xlsx live inside source PMIS folder.
4. Multi-column NOTES concatenation (no blank overwrite) + generic 'Sheet1' cross-file isolation.
5. UpdateAttributesOnly + DELETE_RETIRED DRY_RUN == COMMIT parity + split equation shown in Verifier HTML/Excel reports.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path
from unittest.mock import patch

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "python"
CLI_PY = PY_DIR / "cli.py"
if str(PY_DIR) not in sys.path:
    sys.path.insert(0, str(PY_DIR))

from svt_un.excel_viewer import export_clean_excel, inspect_excel
from svt_un.mapping_studio import export_contract_xlsx, sign_contract
from svt_un.pmis_profiler import profile_pmis
from svt_un.schema_audit import audit_un_schema
from svt_un.sql_viewer import export_sql_to_excel, inspect_sql
from svt_un.un_loader import run_un_load
from svt_un.un_verifier import verify_un_load
from test_phase3_geometry_and_loader import _build_staging_un_gdb

SQL_1 = Path(r"c:\GIS\TrungThe\insert_tuyen_471.sql")
SQL_2 = Path(r"c:\GIS\TrungThe\insert_capngam_dalat.sql")
NPT_COT = Path(r"c:\GIS\Data\NPT\xxx\Vị trí - Cột điện.xlsx")
NPT_MBA = Path(r"c:\GIS\Data\NPT\PMIS hieu chinh\PTC4-Cot dien 500kV.xlsx")


def test_incremental_multifile_sql_and_file_lock_error(tmp_path: Path):
    # Step 1: inspect 1 SQL file
    r1 = inspect_sql([SQL_1], max_preview_rows=50, exclude_patterns=["*_all_*.sql"])
    # Step 2: "+ Thêm" second SQL file
    r2 = inspect_sql([SQL_1, SQL_2], max_preview_rows=50, exclude_patterns=["*_all_*.sql"])
    assert r2["summary"]["file_count"] == 2
    assert r2["summary"]["row_count"] > r1["summary"]["row_count"]

    out_xlsx = tmp_path / "sql_multi.xlsx"
    exp = export_sql_to_excel([SQL_1, SQL_2], out_xlsx, exclude_patterns=["*_all_*.sql"])
    assert out_xlsx.exists()
    assert exp["verification"]["verified"] is True

    # Step 3: CLI PermissionError translates to ERR-FILE-LOCK friendly Vietnamese message
    args_file = tmp_path / "args.json"
    args_file.write_text(json.dumps({"inputs": [str(SQL_1)], "output_xlsx": str(out_xlsx)}), encoding="utf-8")
    code = (
        "import sys; sys.path.insert(0, r'" + str(PY_DIR) + "'); "
        "from unittest.mock import patch; "
        "import cli; "
        "p = patch('svt_un.sql_viewer.export_sql_to_excel', side_effect=PermissionError(13, 'Permission denied', r'C:\\locked\\test.xlsx')); "
        "p.start(); sys.exit(cli.main(['sql-export-xlsx', '--args-file', r'" + str(args_file) + "']))"
    )
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == 1
    assert "ERR-FILE-LOCK" in proc.stdout
    assert "Microsoft Excel" in proc.stdout


def test_cross_folder_multifile_excel_and_clean_export(tmp_path: Path):
    assert NPT_COT.exists() and NPT_MBA.exists()
    # Confirm they truly live in different folders
    assert NPT_COT.parent != NPT_MBA.parent

    res = inspect_excel([NPT_COT, NPT_MBA], max_preview_rows=50)
    assert res["summary"]["file_count"] == 2
    assert res["summary"]["sheet_count"] >= 2

    clean_out = tmp_path / "clean_multi.xlsx"
    exp = export_clean_excel([NPT_COT, NPT_MBA], clean_out)
    assert clean_out.exists()
    assert exp["file_count"] == 2
    assert exp["sheet_count"] >= 2

    prof = profile_pmis([NPT_COT, NPT_MBA], rejected_xlsx_path=tmp_path / "rej.xlsx")
    assert prof["summary"]["file_count"] == 2
    assert prof["summary"]["all_ledgers_ok"] is True


def test_self_ingestion_guard_skips_generated_workbooks(tmp_path: Path):
    src_dir = tmp_path / "pmis_src"
    src_dir.mkdir()
    good = src_dir / "pmis_poles.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cột"
    ws.append(["Mã thiết bị", "X", "Y"])
    ws.append(["VT-100", 108.45, 11.94])
    wb.save(good)

    # Simulate user saving SVT_UN outputs straight into the source PMIS folder!
    for gen_name in ("PMIS_to_UN_Contract.xlsx", "Rejected_Rows.xlsx", "SVT_UN_Report_01.xlsx", "my_custom_contract.xlsx"):
        gwb = openpyxl.Workbook()
        gwb.active.append(["Junk", "Data"])
        gwb.save(src_dir / gen_name)

    prof = profile_pmis([src_dir])
    assert prof["summary"]["file_count"] == 1
    assert prof["files"][0]["file_name"] == "pmis_poles.xlsx"

    # Explicit single-file selection in Excel Viewer still works for Rejected_Rows.xlsx
    single = inspect_excel([src_dir / "Rejected_Rows.xlsx"], max_preview_rows=20)
    assert single["summary"]["file_count"] == 1


def test_notes_multi_column_preservation_and_generic_sheet1_isolation(tmp_path: Path):
    import arcpy

    gdb_path = _build_staging_un_gdb(tmp_path)
    audit = audit_un_schema(gdb_path)

    # File 1 uses generic sheet name 'Sheet1' with two columns both mapped to NOTES
    f1 = tmp_path / "file1_poles.xlsx"
    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "Sheet1"
    ws1.append(["Mã thiết bị", "Thiết bị/Công trình", "Ghi chú", "X", "Y"])
    ws1.append(["VT-01", "Trụ Đà Lạt 1", "", 108.4500, 11.9400])       # blank Ghi chú must NOT wipe Tên!
    ws1.append(["VT-02", "Trụ Đà Lạt 2", "Trạm treo", 108.4510, 11.9410])  # non-blank concatenates!
    wb1.save(f1)

    # File 2 ALSO named 'Sheet1' — NOT in Contract — must be IGNORED (not hijack file1's route!)
    f2 = tmp_path / "file2_unrelated.xlsx"
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "Sheet1"
    ws2.append(["Mã thiết bị", "Thiết bị/Công trình", "Ghi chú", "X", "Y"])
    ws2.append(["BAD-99", "Không được nạp", "", 108.4520, 11.9420])
    wb2.save(f2)

    contract = sign_contract({
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{f1.name} :: Sheet1", "target_un_class": "StructureJunction", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "101", "asset_type": "1", "terminal_config": "", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{f1.name} :: Sheet1", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f1.name} :: Sheet1", "source_column": "Thiết bị/Công trình", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{f1.name} :: Sheet1", "source_column": "Ghi chú", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{f1.name} :: Sheet1", "source_column": "X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f1.name} :: Sheet1", "source_column": "Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
        ],
        "domain_mappings": [],
    }, signer="qa_20yr")
    cpath = tmp_path / "contract.xlsx"
    export_contract_xlsx(contract, cpath, schema_catalog=audit["catalog"])

    dr = run_un_load(gdb_path, [f1, f2], cpath, mode="DRY_RUN", export_preview_gdb=False, out_dir=tmp_path / "dr")
    assert dr["equation"]["read_total"] == 2  # file2 Sheet1 was NOT hijacked!
    assert dr["equation"]["inserted"] == 2

    cm = run_un_load(gdb_path, [f1, f2], cpath, mode="COMMIT", export_preview_gdb=False, out_dir=tmp_path / "cm", dry_run_receipt=dr["dry_run_receipt"])
    assert cm["equation"]["inserted"] == 2

    sj = os.path.join(gdb_path, "ElectricNetwork", "StructureJunction")
    notes_by_id = {}
    with arcpy.da.SearchCursor(sj, ["PMIS_ID", "NOTES"]) as cur:
        for pid, notes in cur:
            notes_by_id[pid] = notes
    assert set(notes_by_id.keys()) == {"VT-01", "VT-02"}
    assert notes_by_id["VT-01"] == "Trụ Đà Lạt 1"
    assert notes_by_id["VT-02"] == "Trụ Đà Lạt 2 | Trạm treo"


def test_update_attrs_delete_retired_parity_and_verifier_split_report(tmp_path: Path):
    gdb_path = _build_staging_un_gdb(tmp_path)
    audit = audit_un_schema(gdb_path)

    # Seed 1 pole (VT-01)
    f_seed = tmp_path / "seed.xlsx"
    wbs = openpyxl.Workbook()
    wss = wbs.active
    wss.title = "Cột"
    wss.append(["Mã thiết bị", "Ghi chú", "X", "Y", "Tình trạng vận hành"])
    wss.append(["VT-01", "Cột gốc", 108.4500, 11.9400, "Vận hành"])
    wbs.save(f_seed)

    cs = sign_contract({
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{f_seed.name} :: Cột", "target_un_class": "StructureJunction", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "101", "asset_type": "1", "terminal_config": "", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{f_seed.name} :: Cột", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f_seed.name} :: Cột", "source_column": "Ghi chú", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{f_seed.name} :: Cột", "source_column": "X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f_seed.name} :: Cột", "source_column": "Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
        ],
        "domain_mappings": [],
    }, signer="qa_20yr")
    cs_path = tmp_path / "cs.xlsx"
    export_contract_xlsx(cs, cs_path, schema_catalog=audit["catalog"])
    dr0 = run_un_load(gdb_path, [f_seed], cs_path, mode="DRY_RUN", export_preview_gdb=False, out_dir=tmp_path / "dr0")
    run_un_load(gdb_path, [f_seed], cs_path, mode="COMMIT", export_preview_gdb=False, out_dir=tmp_path / "cm0", dry_run_receipt=dr0["dry_run_receipt"])

    # UpdateAttributesOnly DRY_RUN vs COMMIT parity: 1 existing updated + 1 new skipped
    f_upd = tmp_path / "upd.xlsx"
    wbu = openpyxl.Workbook()
    wsu = wbu.active
    wsu.title = "Cột"
    wsu.append(["Mã thiết bị", "Ghi chú", "X", "Y", "Tình trạng vận hành"])
    wsu.append(["VT-01", "Cột đã sửa", 108.4500, 11.9400, "Vận hành"])
    wsu.append(["VT-NEW", "Không được thêm", 108.4550, 11.9450, "Vận hành"])
    wbu.save(f_upd)

    cu = sign_contract({
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{f_upd.name} :: Cột", "target_un_class": "StructureJunction", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "101", "asset_type": "1", "terminal_config": "", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{f_upd.name} :: Cột", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f_upd.name} :: Cột", "source_column": "Ghi chú", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{f_upd.name} :: Cột", "source_column": "X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f_upd.name} :: Cột", "source_column": "Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
        ],
        "domain_mappings": [],
    }, signer="qa_20yr")
    cu_path = tmp_path / "cu.xlsx"
    export_contract_xlsx(cu, cu_path, schema_catalog=audit["catalog"])
    dr_u = run_un_load(gdb_path, [f_upd], cu_path, mode="DRY_RUN", update_attributes_only=True, export_preview_gdb=False, out_dir=tmp_path / "dru")
    cm_u = run_un_load(gdb_path, [f_upd], cu_path, mode="COMMIT", update_attributes_only=True, export_preview_gdb=False, out_dir=tmp_path / "cmu", dry_run_receipt=dr_u["dry_run_receipt"])
    assert dr_u["equation"]["inserted"] == cm_u["equation"]["inserted"] == 0
    assert dr_u["equation"]["updated"] == cm_u["equation"]["updated"] == 1
    assert dr_u["equation"]["skipped"] == cm_u["equation"]["skipped"] == 1

    # DELETE_RETIRED DRY_RUN predicts deletion of VT-01!
    f_ret = tmp_path / "ret.xlsx"
    wbr = openpyxl.Workbook()
    wsr = wbr.active
    wsr.title = "Cột"
    wsr.append(["Mã thiết bị", "Ghi chú", "X", "Y", "Tình trạng vận hành"])
    wsr.append(["VT-01", "Thanh lý", 108.4500, 11.9400, "Thanh lý"])
    wbr.save(f_ret)

    cr = sign_contract({
        "target_workspace": gdb_path,
        "sheet_routing": [
            {"source_sheet": f"{f_ret.name} :: Cột", "target_un_class": "StructureJunction", "coord_strategy": "Có X/Y trực tiếp", "asset_group": "101", "asset_type": "1", "terminal_config": "", "enabled": True},
        ],
        "field_mappings": [
            {"source_sheet": f"{f_ret.name} :: Cột", "source_column": "Mã thiết bị", "target_un_field": "PMIS_ID", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f_ret.name} :: Cột", "source_column": "Ghi chú", "target_un_field": "NOTES", "transform_or_domain": "", "confidence_pct": 95, "approved": True},
            {"source_sheet": f"{f_ret.name} :: Cột", "source_column": "X", "target_un_field": "SHAPE@X", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
            {"source_sheet": f"{f_ret.name} :: Cột", "source_column": "Y", "target_un_field": "SHAPE@Y", "transform_or_domain": "", "confidence_pct": 100, "approved": True},
        ],
        "domain_mappings": [],
    }, signer="qa_20yr")
    cr_path = tmp_path / "cr.xlsx"
    export_contract_xlsx(cr, cr_path, schema_catalog=audit["catalog"])
    dr_r = run_un_load(gdb_path, [f_ret], cr_path, mode="DRY_RUN", retire_mode="DELETE_RETIRED", export_preview_gdb=False, out_dir=tmp_path / "drr")
    assert dr_r["deleted_retired_count"] == 1

    # Verifier HTML report clearly shows split_extra term when split_extra > 0
    fake_audit = tmp_path / "audit_split.json"
    fake_audit.write_text(json.dumps({
        "batch_id": "SPLIT01",
        "equation": {"read_total": 10, "inserted": 12, "updated": 0, "split_extra_segments": 1, "split_extra_points": 1, "skipped": 0, "rejected": 0, "equation_ok": True},
        "per_class": {"ElectricLine": {"inserted": 2, "updated": 0, "skipped": 0}},
    }), encoding="utf-8")
    ver = verify_un_load(gdb_path, audit_json_path=str(fake_audit), run_topology=False, run_trace=False, out_dir=tmp_path / "ver")
    html_txt = Path(ver["report_html"]).read_text(encoding="utf-8")
    assert "Tách phần tử UN (2)" in html_txt
    assert "10 dòng gốc + 2 tách UN" in html_txt
    assert ver["equation_ok"] is True
    assert ver["passed"] is True


def test_v123_edge_cases_safe_int_dates_truncation_and_locked_rejected(tmp_path: Path):
    import datetime as _dt
    from svt_un.mapping_studio import load_and_verify_contract_xlsx
    from svt_un.pmis_profiler import write_rejected_rows_xlsx
    from svt_un.un_loader import _coerce_value, _safe_int

    # 1. _safe_int handles labeled subtype text & garbage safely
    assert _safe_int("201 - Trung the") == 201
    assert _safe_int("101.0") == 101
    assert _safe_int("abc", default=0) == 0

    # 2. Expanded Vietnamese date formats
    assert _coerce_value("15/06/2021 00:00:00", "Date") == _dt.datetime(2021, 6, 15, 0, 0)
    assert _coerce_value("15-06-2021", "Date") == _dt.datetime(2021, 6, 15, 0, 0)
    assert _coerce_value("2021/06/15", "Date") == _dt.datetime(2021, 6, 15, 0, 0)

    # 3. String clamping protects long concatenated notes
    long_note = "A" * 300
    assert len(_coerce_value(long_note, "String", length=255)) == 255

    # 4. write_rejected_rows_xlsx auto-falls back when Excel locks target file
    target_rej = tmp_path / "Rejected_Rows.xlsx"
    real_save = openpyxl.Workbook.save
    calls = {"n": 0}

    def _flaky_save(self, filename):
        calls["n"] += 1
        if calls["n"] == 1:
            raise PermissionError(13, "Locked by Excel", str(filename))
        return real_save(self, filename)

    with patch.object(openpyxl.Workbook, "save", _flaky_save):
        saved_path = Path(write_rejected_rows_xlsx([], target_rej, ledger_rows=[]))
    assert saved_path != target_rej
    assert saved_path.exists()
    assert saved_path.name.startswith("Rejected_Rows_")

    # 5. load_and_verify_contract_xlsx handles "95%" string in Confidence_Pct
    c_path = tmp_path / "pct_contract.xlsx"
    wb = openpyxl.Workbook()
    ws_m = wb.active
    ws_m.title = "_Metadata_Hash"
    ws_m.append(["Key", "Value"])
    ws_m.append(["Status", "DRAFT"])
    ws_f = wb.create_sheet("_Field_Mapping")
    ws_f.append(["Source_Sheet", "Source_Column", "Target_UN_Field", "Transform_Or_Domain", "Confidence_Pct", "Approved"])
    ws_f.append(["S1", "C1", "PMIS_ID", "", "95%", "YES"])
    ws_f.append(["S1", "C2", "NOTES", "", "invalid", "NO"])
    wb.save(c_path)
    loaded = load_and_verify_contract_xlsx(c_path)
    assert loaded["field_mappings"][0]["confidence_pct"] == 95
    assert loaded["field_mappings"][1]["confidence_pct"] == 0
