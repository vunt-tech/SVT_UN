"""Single CLI entrypoint for SVT_UN C# Add-in <-> embedded Python engine (JSON-Lines protocol)."""

from __future__ import annotations

import argparse
import json
import sys
import traceback
from pathlib import Path

# Ensure sibling package svt_un is importable regardless of cwd
_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from svt_un import __version__
from svt_un.protocol import CancelledError, MESSAGE_SPECS, emit_error, emit_log, emit_result


def _load_args(args_file: str | None) -> dict:
    if not args_file:
        return {}
    p = Path(args_file)
    return json.loads(p.read_text(encoding="utf-8-sig"))


def dispatch(command: str, args: dict, cancel_file: str | None) -> dict:
    if command == "version":
        return {"version": __version__, "message_specs": MESSAGE_SPECS}

    if command == "sql-inspect":
        from svt_un.sql_viewer import inspect_sql

        return inspect_sql(
            inputs=args["inputs"],
            max_preview_rows=int(args.get("max_preview_rows", 5000)),
            exclude_patterns=args.get("exclude_patterns"),
            cancel_file=cancel_file,
        )

    if command == "sql-export-xlsx":
        from svt_un.sql_viewer import export_sql_to_excel

        return export_sql_to_excel(
            inputs=args["inputs"],
            output_xlsx=args["output_xlsx"],
            exclude_patterns=args.get("exclude_patterns"),
            cancel_file=cancel_file,
        )

    if command == "excel-inspect":
        from svt_un.excel_viewer import inspect_excel

        return inspect_excel(
            inputs=args["inputs"],
            max_preview_rows=int(args.get("max_preview_rows", 5000)),
            cancel_file=cancel_file,
        )

    if command == "excel-export-xlsx":
        from svt_un.excel_viewer import export_clean_excel

        exp_in = args.get("inputs") or [args["input_path"]]
        return export_clean_excel(
            input_path=exp_in,
            output_xlsx=args["output_xlsx"],
            sheet_names=args.get("sheet_names"),
        )

    if command == "schema-audit":
        from svt_un.schema_audit import audit_un_schema, export_schema_report_xlsx

        res = audit_un_schema(args["workspace"])
        out_xlsx = args.get("output_xlsx")
        if out_xlsx:
            res["report_xlsx"] = export_schema_report_xlsx(res, out_xlsx)
        return res

    if command == "pmis-profile":
        from svt_un.pmis_profiler import profile_pmis

        return profile_pmis(
            inputs=args["inputs"],
            service_territory_bounds=args.get("service_territory_bounds"),
            rejected_xlsx_path=args.get("rejected_xlsx_path"),
            cancel_file=cancel_file,
        )

    if command == "mapping-propose":
        from svt_un.mapping_studio import propose_mapping

        return propose_mapping(
            profile_result=args["profile_result"],
            schema_catalog=args.get("schema_catalog"),
        )

    if command == "mapping-export-contract":
        from svt_un.mapping_studio import export_contract_xlsx, sign_contract

        contract = args["contract"]
        if args.get("sign", False):
            contract = sign_contract(contract, signer=args.get("signer", "GIS_User"))
        out = export_contract_xlsx(
            contract_data=contract,
            output_xlsx=args["output_xlsx"],
            schema_catalog=args.get("schema_catalog"),
        )
        return {"output_xlsx": out, "contract": contract}

    if command == "mapping-verify-contract":
        from svt_un.mapping_studio import load_and_verify_contract_xlsx

        return load_and_verify_contract_xlsx(args["contract_xlsx"])

    if command == "un-load":
        from svt_un.un_loader import run_un_load

        return run_un_load(
            workspace=args["workspace"],
            excel_inputs=args["excel_inputs"],
            contract_path=args["contract_path"],
            mode=args.get("mode", "DRY_RUN"),
            snap_tolerance_m=float(args.get("snap_tolerance_m", 0.50)),
            update_attributes_only=bool(args.get("update_attributes_only", False)),
            anti_stacking_mode=args.get("anti_stacking_mode", "RADIAL_OFFSET"),
            offset_radius_m=float(args.get("offset_radius_m", 0.85)),
            auto_disable_topology=bool(args.get("auto_disable_topology", True)),
            retire_mode=args.get("retire_mode", "LOAD_WITH_STATUS"),
            export_preview_gdb=bool(args.get("export_preview_gdb", True)),
            subnetwork_controllers_csv=args.get("subnetwork_controllers_csv"),
            out_dir=args.get("out_dir"),
            cancel_file=cancel_file,
            dry_run_receipt=args.get("dry_run_receipt"),
            schema_audit_cache=args.get("schema_audit"),
        )

    if command == "un-verify":
        from svt_un.un_verifier import verify_un_load

        return verify_un_load(
            workspace=args["workspace"],
            audit_json_path=args.get("audit_json_path"),
            batch_id=args.get("batch_id"),
            run_topology=bool(args.get("run_topology", True)),
            only_generate_errors=bool(args.get("only_generate_errors", False)),
            run_trace=bool(args.get("run_trace", True)),
            out_dir=args.get("out_dir"),
        )

    raise ValueError(f"Lệnh không hỗ trợ: {command}")


def main(argv: list[str] | None = None) -> int:
    # Force UTF-8 stdout for Vietnamese characters inside ArcGIS Pro redirected pipes
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    parser = argparse.ArgumentParser(description="SVT_UN Embedded Python CLI")
    parser.add_argument("command", help="Command name")
    parser.add_argument("--args-file", default=None, help="UTF-8 JSON arguments file")
    parser.add_argument("--cancel-file", default=None, help="Cancel flag file path")
    parsed = parser.parse_args(argv)

    try:
        args = _load_args(parsed.args_file)
        data = dispatch(parsed.command, args, parsed.cancel_file)
        emit_result(data)
        return 0
    except CancelledError as exc:
        emit_log("WARN", "WARN-DOM-03", "Cancel", str(exc))
        emit_error("CANCELLED", str(exc))
        return 2
    except PermissionError as exc:
        fname = getattr(exc, "filename", "") or str(exc)
        msg = f"Không thể ghi đè file đang mở trong Microsoft Excel hoặc bị khóa quyền ghi: {fname}"
        emit_log("ERROR", "ERR-FILE-LOCK", "IO", msg)
        emit_error("ERR-FILE-LOCK", msg, traceback.format_exc())
        return 1
    except Exception as exc:
        emit_error("ERR-RUNTIME", str(exc), traceback.format_exc())
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
