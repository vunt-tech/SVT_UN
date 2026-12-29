"""Phase 1 tests: sql_viewer, excel_viewer, schema_audit (read-only), pmis_profiler, and CLI JSON-Lines."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "python"
if str(PY_DIR) not in sys.path:
    sys.path.insert(0, str(PY_DIR))

from svt_un.excel_viewer import export_clean_excel, inspect_excel
from svt_un.pmis_profiler import profile_pmis
from svt_un.schema_audit import audit_un_schema, export_schema_report_xlsx
from svt_un.sql_viewer import export_sql_to_excel, inspect_sql

SQL_SAMPLE = Path(r"c:\GIS\TrungThe\insert_tuyen_471.sql")
CPC_VITRI = Path(r"c:\GIS\Data\CPC\PMIS-Thiet_Vi tri 22kV.xls")
CPC_DNPC = Path(r"c:\GIS\Data\CPC\1.3.19.DZ-CaoThe-DNPC-all.xls")
NPT_COT = Path(r"c:\GIS\Data\NPT\xxx\Vị trí - Cột điện.xlsx")
EUNDEMO_SDE = Path(r"c:\GIS\un_pilot\EUNDemo_uno.sde")
DEMO_UN_GDB = Path(r"c:\GIS\demo_un\EVN_UN_Demo.geodatabase")


def test_sql_viewer_inspect_and_3layer_export(tmp_path: Path):
    assert SQL_SAMPLE.exists()
    res = inspect_sql([SQL_SAMPLE], max_preview_rows=500)
    assert res["summary"]["file_count"] == 1
    assert res["summary"]["table_count"] > 0
    assert res["summary"]["row_count"] > 0
    assert any(t["bounds_count"] > 0 for t in res["tables"])

    out_xlsx = tmp_path / "sql_471.xlsx"
    exp = export_sql_to_excel([SQL_SAMPLE], out_xlsx)
    assert out_xlsx.exists() and out_xlsx.stat().st_size > 1000
    assert exp["verification"]["verified"] is True
    assert all(l["pass"] for l in exp["verification"]["layers"])


def test_excel_viewer_cpc_and_npt(tmp_path: Path):
    res = inspect_excel([CPC_VITRI, CPC_DNPC, NPT_COT], max_preview_rows=200)
    by_sheet = {(s["file_name"], s["sheet_name"]): s for s in res["sheets"]}

    cot = by_sheet[("PMIS-Thiet_Vi tri 22kV.xls", "Cột")]
    assert cot["header_row"] == 6
    assert cot["skipped_rows"] == 5
    assert cot["common_core_matched"] == 17
    assert cot["coord_strategy"] == "Có X/Y trực tiếp"

    mba = by_sheet[("PMIS-Thiet_Vi tri 22kV.xls", "MBA")]
    assert mba["header_row"] == 6
    assert "Auto-Join" in mba["coord_strategy"]

    dz = by_sheet[("PMIS-Thiet_Vi tri 22kV.xls", "DZ")]
    assert dz["coord_strategy"] == "Dựng Polyline Z từ Cột"

    # Clean export preserves header at row 1
    clean_out = tmp_path / "clean_vitri.xlsx"
    clean_res = export_clean_excel(CPC_VITRI, clean_out, sheet_names=["Cột", "MBA"])
    assert clean_out.exists()
    assert clean_res["sheet_count"] == 2


def test_schema_audit_demo_mobile_gdb_readonly(tmp_path: Path):
    assert DEMO_UN_GDB.exists()
    res = audit_un_schema(str(DEMO_UN_GDB))
    assert res["schema_ready"] is False
    assert res["commit_allowed"] is False
    assert "StructureJunction" in res["catalog"]["classes"]
    assert res["catalog"]["classes"]["StructureJunction"]["subtype_count"] == 2
    assert res["service_territory_bounds"] is not None

    out_xlsx = tmp_path / "schema_demo.xlsx"
    export_schema_report_xlsx(res, out_xlsx)
    assert out_xlsx.exists() and out_xlsx.stat().st_size > 1000


def test_schema_audit_eundemo_sde_readonly():
    import socket

    if not EUNDEMO_SDE.exists():
        pytest.skip("EUNDemo_uno.sde not present")
    try:
        with socket.create_connection(("192.168.3.68", 1433), timeout=1.5):
            pass
    except OSError:
        pytest.skip("SQL Server 192.168.3.68:1433 currently unreachable (LAN/VPN offline)")
    res = audit_un_schema(str(EUNDEMO_SDE))
    # Must NEVER unlock COMMIT on live EUNDemo while Subtypes/Domains/Tiers are incomplete
    assert res["schema_ready"] is False
    assert res["commit_allowed"] is False
    assert res["spatial_reference"]["wkid"] == 3857
    assert res["spatial_reference"]["has_z"] is True
    assert res["spatial_reference"]["has_m"] is True
    b = res["service_territory_bounds"]
    assert b is not None and 107.0 < b["min_lon"] < 108.0 and 11.0 < b["min_lat"] < 12.0
    assert any(c["status"] == "ERR-SCHEMA-01" for c in res["checks"])
    # Ensure every class remains untouched (count == 0)
    assert all(c["count"] == 0 for c in res["catalog"]["classes"].values())


def test_pmis_profiler_detects_join_swap_oob_and_missing_keys(tmp_path: Path):
    # Lâm Đồng bounds deliberately trigger ERR-GEO-01 on Đà Nẵng CPC coordinates
    ld_bounds = {"min_lon": 107.6688, "min_lat": 11.3618, "max_lon": 108.8640, "max_lat": 12.3263}
    rej_path = tmp_path / "Rejected_Rows.xlsx"
    res = profile_pmis([CPC_VITRI, CPC_DNPC, NPT_COT], service_territory_bounds=ld_bounds, rejected_xlsx_path=rej_path)
    assert res["summary"]["total_rows"] > 0
    assert res["summary"]["auto_join_rows"] > 0
    assert res["summary"]["line_rows"] > 0
    assert res["summary"]["out_of_bounds_count"] > 0 or res["summary"]["missing_key_count"] > 0
    if res["rejected_count"] > 0:
        assert rej_path.exists()


def test_cli_json_lines_roundtrip(tmp_path: Path):
    args_file = tmp_path / "args.json"
    args_file.write_text(json.dumps({"inputs": [str(SQL_SAMPLE)], "max_preview_rows": 5}), encoding="utf-8")
    proc = subprocess.run(
        [sys.executable, str(PY_DIR / "cli.py"), "sql-inspect", "--args-file", str(args_file)],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert proc.returncode == 0, proc.stderr
    objs = [json.loads(line) for line in proc.stdout.splitlines() if line.strip()]
    assert any(o["type"] == "progress" for o in objs)
    results = [o for o in objs if o["type"] == "result"]
    assert len(results) == 1
    assert results[0]["data"]["summary"]["row_count"] > 0
