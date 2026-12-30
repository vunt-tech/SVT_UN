"""Phase 4 E2E tests: Topology Verifier (ONLY_ERRORS & ENABLE_TOPO), HTML/Excel reports, and packaged .esriAddinX CLI check."""

from __future__ import annotations

import json
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "python"
if str(PY_DIR) not in sys.path:
    sys.path.insert(0, str(PY_DIR))

from svt_un.un_loader import run_un_load
from svt_un.un_verifier import verify_un_load
from test_phase3_geometry_and_loader import _build_staging_un_gdb, _write_sample_pmis_and_contract


def test_e2e_staging_verifier_reports(tmp_path: Path):
    gdb_path = _build_staging_un_gdb(tmp_path)
    excel_path, contract_path = _write_sample_pmis_and_contract(tmp_path, gdb_path)
    out_dir = tmp_path / "out"

    dry = run_un_load(gdb_path, [excel_path], contract_path, mode="DRY_RUN", out_dir=out_dir)
    c1 = run_un_load(gdb_path, [excel_path], contract_path, mode="COMMIT", out_dir=out_dir, dry_run_receipt=dry["dry_run_receipt"])

    # Run ONLY_ERRORS topology scan first (non-destructive pre-check)
    v_only = verify_un_load(
        gdb_path,
        audit_json_path=c1["audit_json"],
        run_topology=True,
        only_generate_errors=True,
        run_trace=False,
        out_dir=out_dir,
    )
    assert v_only["equation_ok"] is True
    assert Path(v_only["report_html"]).exists() and Path(v_only["report_html"]).stat().st_size > 500
    assert Path(v_only["report_xlsx"]).exists() and Path(v_only["report_xlsx"]).stat().st_size > 1000

    # Full Validate + Trace report
    v_full = verify_un_load(
        gdb_path,
        audit_json_path=c1["audit_json"],
        run_topology=True,
        only_generate_errors=False,
        run_trace=True,
        out_dir=out_dir,
    )
    assert v_full["equation_ok"] is True
    assert Path(v_full["report_html"]).exists()
    assert Path(v_full["report_xlsx"]).exists()


def test_packaged_addin_contains_and_runs_embedded_cli(tmp_path: Path):
    addin_path = ROOT / "dist" / "SVT_UN.esriAddinX"
    if not addin_path.exists():
        pytest.skip("Run build_addin.py first")

    extract_dir = tmp_path / "extracted_addin"
    with zipfile.ZipFile(addin_path, "r") as z:
        z.extractall(extract_dir)

    daml_text = (extract_dir / "Config.daml").read_text(encoding="utf-8")
    assert "SVT_UN_Tab" not in daml_text
    assert "SVT_UN_OpenPaneBtn" in daml_text and 'appearsOnAddInTab="true"' in daml_text
    assert "pack://application:,,,/SVT_UN;component/" not in daml_text
    import re

    icon_refs = sorted(set(re.findall(r'(Images/[^"<\s]+\.png)', daml_text)))
    assert len(icon_refs) >= 2, f"Expected >= 2 icon refs, found {len(icon_refs)}"
    for rel in icon_refs:
        fn = Path(rel).name
        for prefix in ("Images", "DarkImages", "Install/Images", "Install/DarkImages"):
            assert (extract_dir / prefix / fn).exists(), f"Missing {prefix}/{fn} in .esriAddinX"

    cli_py = extract_dir / "Install" / "python" / "cli.py"
    assert cli_py.exists()
    proc = subprocess.run([sys.executable, str(cli_py), "version"], capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == 0, proc.stderr
    last = [ln for ln in proc.stdout.splitlines() if ln.strip()][-1]
    obj = json.loads(last)
    assert obj["type"] == "result" and obj["data"]["version"] == "1.2.6"
