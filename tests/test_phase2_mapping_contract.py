"""Phase 2 tests: Mapping Studio fuzzy matcher (incl. NPT typo), Contract Excel dropdowns & SHA-256 tamper detection."""

from __future__ import annotations

import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "python"
if str(PY_DIR) not in sys.path:
    sys.path.insert(0, str(PY_DIR))

from svt_un.mapping_studio import (
    compute_contract_hash,
    export_contract_xlsx,
    load_and_verify_contract_xlsx,
    propose_mapping,
    sign_contract,
    suggest_field_mapping,
)


def test_fuzzy_matcher_handles_npt_typo_and_common_cols():
    tgt, conf, _ = suggest_field_mapping("Mã đườn dây")
    assert tgt == "PMIS_ID" and conf >= 95

    tgt2, conf2, _ = suggest_field_mapping("Vị trí lắp đặt")
    assert tgt2 == "JOIN_KEY:MA_VITRI" and conf2 >= 95

    tgt3, conf3, _ = suggest_field_mapping("Tọa độ X")
    assert tgt3 == "SHAPE@X" and conf3 == 100

    tgt4, conf4, _ = suggest_field_mapping("Công suất")
    assert tgt4 == "RATED_POWER_KVA" and conf4 >= 95

    tgt5, conf5, _ = suggest_field_mapping("STTPMIS")
    assert tgt5 == "SORT_KEY:STTPMIS" and conf5 >= 95


def test_sign_export_reload_and_tamper_invalidation(tmp_path: Path):
    fake_profile = {
        "sheets": [
            {
                "key": "PMIS.xls :: Cột",
                "sheet_name": "Cột",
                "coord_strategy": "Có X/Y trực tiếp",
                "headers": ["Mã đối tượng", "Tọa độ X", "Tọa độ Y", "Chiều cao", "Cột ghi chú lạ"],
            },
            {
                "key": "PMIS.xls :: MBA",
                "sheet_name": "MBA",
                "coord_strategy": "Auto-Join qua MA_VITRI",
                "headers": ["Mã đối tượng", "Vị trí lắp đặt", "Công suất", "Tổ đấu dây"],
            },
        ]
    }
    draft = propose_mapping(fake_profile)
    assert draft["contract_signed"] is False

    # Signing before approving active rows MUST fail
    with pytest.raises(ValueError):
        sign_contract(draft, signer="tester")

    # Quick-approve >= 95% (all standard cols pass except unknown)
    for fm in draft["field_mappings"]:
        if fm["confidence_pct"] >= 95:
            fm["approved"] = True
    signed = sign_contract(draft, signer="tester")
    assert signed["contract_signed"] is True
    assert len(signed["contract_hash"]) == 8

    xlsx_path = tmp_path / "PMIS_to_UN_Contract.xlsx"
    export_contract_xlsx(signed, xlsx_path)
    assert xlsx_path.exists()

    # Verify real Excel DataValidation dropdowns exist
    wb = openpyxl.load_workbook(xlsx_path)
    assert len(wb["_Sheet_Routing"].data_validations.dataValidation) >= 2
    assert len(wb["_Field_Mapping"].data_validations.dataValidation) >= 2
    wb.close()

    # Clean reload MUST validate hash & signature
    reloaded = load_and_verify_contract_xlsx(xlsx_path)
    assert reloaded["hash_valid"] is True
    assert reloaded["contract_signed"] is True
    assert reloaded["contract_hash"] == signed["contract_hash"]

    # Tamper 1 cell in _Field_Mapping -> hash MUST invalidate immediately!
    wb2 = openpyxl.load_workbook(xlsx_path)
    wb2["_Field_Mapping"]["C2"] = "NOTES"
    wb2.save(xlsx_path)
    wb2.close()

    tampered = load_and_verify_contract_xlsx(xlsx_path)
    assert tampered["hash_valid"] is False
    assert tampered["contract_signed"] is False
