"""Topology Verifier: Enable/Validate Network Topology (ONLY_ERRORS / ENABLE_TOPO), Dirty Areas with WGS84 Zoom, Connected Trace & HTML/Excel Reconciliation Reports."""

from __future__ import annotations

import datetime as _dt
import html
import json
import os
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .geometry_builder import get_projection_helper
from .protocol import emit_log, emit_progress
from .schema_audit import _short_name, audit_un_schema


def _collect_dirty_and_error_rows(
    arcpy_mod: Any,
    ds_path: str,
    ds_sr: Any,
    max_items: int = 200,
) -> list[dict[str, Any]]:
    _, project_back_4326, _ = get_projection_helper(arcpy_mod, ds_sr)
    old_ws = arcpy_mod.env.workspace
    items: list[dict[str, Any]] = []
    try:
        arcpy_mod.env.workspace = ds_path
        for fc in sorted(arcpy_mod.ListFeatureClasses() or []):
            short = _short_name(fc)
            sl = short.lower()
            if not any(k in sl for k in ("dirtyarea", "pointerror", "lineerror", "polygonerror")):
                continue
            full = os.path.join(ds_path, fc)
            fnames = [f.name for f in arcpy_mod.ListFields(full)]
            status_fld = next((n for n in fnames if n.upper() in ("STATUS", "ERRORMESSAGE", "ERRORTYPE")), None)
            read_cols = ["OID@", "SHAPE@"] + ([status_fld] if status_fld else [])
            with arcpy_mod.da.SearchCursor(full, read_cols) as cur:
                for row in cur:
                    if len(items) >= max_items:
                        break
                    oid, geom = row[0], row[1]
                    zoom = None
                    if geom is not None and geom.centroid is not None:
                        try:
                            lon, lat = project_back_4326(geom.centroid.X, geom.centroid.Y)
                            zoom = [round(lon, 6), round(lat, 6)]
                        except Exception:
                            zoom = None
                    st_val = str(row[2]) if status_fld and len(row) > 2 and row[2] is not None else short
                    items.append(
                        {
                            "layer": short,
                            "object_id": str(oid),
                            "status": "DIRTY" if "dirty" in sl else "ERROR",
                            "detail": st_val[:120],
                            "zoom": zoom,
                        }
                    )
    finally:
        arcpy_mod.env.workspace = old_ws
    return items


def _write_html_report(report_data: dict[str, Any], out_html: Path) -> str:
    eq = report_data["equation"]
    split_extra = int(eq.get("split_extra_segments", 0)) + int(eq.get("split_extra_points", 0))
    phys_loaded = int(eq["inserted"]) + int(eq["updated"])
    logical_loaded = phys_loaded - split_extra
    loaded_kpi_html = (
        f"{phys_loaded:,} <span style='font-size:12px;color:#475569;font-weight:500'>({logical_loaded:,} dòng gốc + {split_extra:,} tách UN)</span>"
        if split_extra > 0
        else f"{phys_loaded:,}"
    )
    split_eq_html = f" - Tách phần tử UN ({split_extra})" if split_extra > 0 else ""
    ok = report_data["passed"]
    badge_bg = "#DCFCE7" if ok else "#FEE2E2"
    badge_fg = "#166534" if ok else "#991B1B"
    badge_txt = "PASS-LOAD-01 · ĐỐI SOÁT KHỚP 100%" if ok else "ERR-TOPO-01 · CẦN RÀ SOÁT LỖI"

    class_rows_html = "".join(
        f"<tr><td>{html.escape(k)}</td><td>{v.get('inserted', 0)}</td><td>{v.get('updated', 0)}</td><td>{v.get('skipped', 0)}</td></tr>"
        for k, v in report_data.get("per_class", {}).items()
    )
    dirty_rows_html = "".join(
        f"<tr><td>{html.escape(d['layer'])}</td><td>{html.escape(d['object_id'])}</td><td>{html.escape(d['status'])}</td><td>{html.escape(d['detail'])}</td></tr>"
        for d in report_data.get("dirty_areas", [])
    ) or "<tr><td colspan='4' style='color:#64748b'>Không có Dirty Area hoặc Topology Error.</td></tr>"

    doc = f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8"/>
<title>SVT_UN · Báo cáo Nghiệm thu {html.escape(report_data.get('batch_id', ''))}</title>
<style>
  body {{ font-family: 'Segoe UI', system-ui, sans-serif; background:#f4f6f9; color:#0f172a; margin:0; padding:24px; }}
  .wrap {{ max-width:960px; margin:0 auto; }}
  .hdr {{ background:#0052cc; color:#fff; padding:18px 22px; border-radius:8px; display:flex; justify-content:space-between; align-items:center; }}
  .badge {{ background:{badge_bg}; color:{badge_fg}; padding:6px 12px; border-radius:99px; font-weight:700; font-size:12px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(4,1fr); gap:12px; margin:16px 0; }}
  .card {{ background:#fff; border:1px solid #cbd5e1; border-radius:8px; padding:14px; }}
  .kv {{ font-size:24px; font-weight:700; margin-top:4px; }}
  table {{ width:100%; border-collapse:collapse; background:#fff; border:1px solid #cbd5e1; }}
  th {{ background:#f1f5f9; text-align:left; padding:8px 10px; font-size:12px; border-bottom:1px solid #cbd5e1; }}
  td {{ padding:8px 10px; font-size:12.5px; border-bottom:1px solid #e2e8f0; }}
  h2 {{ font-size:15px; margin:18px 0 8px; color:#1e3a8a; }}
</style>
</head>
<body>
<div class="wrap">
  <div class="hdr">
    <div>
      <div style="font-size:19px;font-weight:700;">SVT_UN · Báo cáo Đối soát &amp; Nghiệm thu UN</div>
      <div style="font-size:12px;opacity:.9;">Batch: {html.escape(report_data.get('batch_id',''))} · Workspace: {html.escape(report_data.get('workspace',''))} · {html.escape(report_data.get('timestamp',''))}</div>
    </div>
    <span class="badge">{badge_txt}</span>
  </div>
  <div class="kpis">
    <div class="card"><div>Đọc PMIS</div><div class="kv">{eq['read_total']:,}</div></div>
    <div class="card"><div>Nạp thành công</div><div class="kv" style="color:#059669">{loaded_kpi_html}</div></div>
    <div class="card"><div>Bỏ qua</div><div class="kv" style="color:#d97706">{eq['skipped']:,}</div></div>
    <div class="card"><div>Cách ly lỗi</div><div class="kv" style="color:#dc2626">{eq['rejected']:,}</div></div>
  </div>
  <div class="card" style="margin-bottom:14px;">
    <strong>Phương trình bất biến 1-1:</strong> Đọc ({eq['read_total']}) == Thêm ({eq['inserted']}) + Cập nhật ({eq['updated']}){split_eq_html} + Bỏ qua ({eq['skipped']}) + Cách ly ({eq['rejected']}) ·
    <strong>Khớp:</strong> {'✅ ĐẠT' if report_data['equation_ok'] else '⚠ LỆCH (kiểm tra tách dây inline)'} ·
    <strong>Topology:</strong> {html.escape(report_data.get('topology_status',''))} ·
    <strong>Trace:</strong> {html.escape(report_data.get('trace_status',''))}
  </div>
  <h2>Chi tiết theo lớp Utility Network</h2>
  <table><thead><tr><th>Lớp UN</th><th>Thêm mới</th><th>Cập nhật</th><th>Bỏ qua</th></tr></thead><tbody>{class_rows_html}</tbody></table>
  <h2>Danh sách Dirty Areas &amp; Topology Errors</h2>
  <table><thead><tr><th>Lớp</th><th>OID</th><th>Trạng thái</th><th>Chi tiết</th></tr></thead><tbody>{dirty_rows_html}</tbody></table>
</div>
</body>
</html>"""
    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(doc, encoding="utf-8")
    return str(out_html)


def _write_excel_report(report_data: dict[str, Any], out_xlsx: Path) -> str:
    wb = openpyxl.Workbook()
    fill = PatternFill("solid", fgColor="0052CC")
    font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    ws = wb.active
    ws.title = "OVERVIEW"
    ws.append(["Hạng mục", "Giá trị"])
    for ci in (1, 2):
        ws.cell(1, ci).fill = fill
        ws.cell(1, ci).font = font
    eq = report_data["equation"]
    split_extra = int(eq.get("split_extra_segments", 0)) + int(eq.get("split_extra_points", 0))
    logical_loaded = int(eq["inserted"]) + int(eq["updated"]) - split_extra
    for k, v in [
        ("Batch ID", report_data.get("batch_id", "")),
        ("Workspace", report_data.get("workspace", "")),
        ("Timestamp", report_data.get("timestamp", "")),
        ("Read Total", eq["read_total"]),
        ("Inserted", eq["inserted"]),
        ("Updated", eq["updated"]),
        ("Split Extra UN Elements", split_extra),
        ("Logical PMIS Loaded", logical_loaded),
        ("Skipped", eq["skipped"]),
        ("Rejected", eq["rejected"]),
        ("Equation Match", report_data["equation_ok"]),
        ("Topology Status", report_data.get("topology_status", "")),
        ("Trace Status", report_data.get("trace_status", "")),
        ("Dirty/Error Count", len(report_data.get("dirty_areas", []))),
    ]:
        ws.append([k, v])
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 58

    ws_c = wb.create_sheet("CLASS_RECONCILIATION")
    ws_c.append(["UN_Class", "Inserted", "Updated", "Skipped"])
    for ci in range(1, 5):
        ws_c.cell(1, ci).fill = fill
        ws_c.cell(1, ci).font = font
    for k, v in report_data.get("per_class", {}).items():
        ws_c.append([k, v.get("inserted", 0), v.get("updated", 0), v.get("skipped", 0)])

    ws_d = wb.create_sheet("TOPOLOGY_DIRTYAREAS")
    ws_d.append(["Layer", "OID", "Status", "Detail", "Lon", "Lat"])
    for ci in range(1, 7):
        ws_d.cell(1, ci).fill = fill
        ws_d.cell(1, ci).font = font
    for d in report_data.get("dirty_areas", []):
        z = d.get("zoom")
        ws_d.append([d["layer"], d["object_id"], d["status"], d["detail"], z[0] if z else "", z[1] if z else ""])

    for wsh in (ws_c, ws_d):
        wsh.freeze_panes = "A2"
        for ci in range(1, wsh.max_column + 1):
            wsh.column_dimensions[get_column_letter(ci)].width = 24

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_xlsx)
    return str(out_xlsx)


def verify_un_load(
    workspace: str,
    audit_json_path: str | None = None,
    batch_id: str | None = None,
    run_topology: bool = True,
    only_generate_errors: bool = False,
    run_trace: bool = True,
    out_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Run Topology validation (with ONLY_ERRORS / ENABLE_TOPO), Connected Trace, 1-1 equation & HTML/Excel reports."""
    import arcpy

    emit_progress(10, "Verifier", "Đang đọc metadata phiên nạp & kiểm tra schema...")
    audit_file_data: dict[str, Any] = {}
    if audit_json_path and os.path.exists(audit_json_path):
        audit_file_data = json.loads(Path(audit_json_path).read_text(encoding="utf-8"))

    bid = batch_id or audit_file_data.get("batch_id") or f"VERIFY-{_dt.datetime.now().strftime('%Y%m%d-%H%M%S')}"
    out_base = Path(out_dir) if out_dir else Path(os.environ.get("LOCALAPPDATA", ".")) / "SVT_UN" / "output"
    out_base.mkdir(parents=True, exist_ok=True)

    schema = audit_un_schema(workspace)
    ds_path = schema.get("feature_dataset")
    un_path = schema.get("un_path")
    ds_sr = arcpy.Describe(ds_path).spatialReference if ds_path else None

    eq = audit_file_data.get(
        "equation",
        {"read_total": 0, "inserted": 0, "updated": 0, "skipped": 0, "rejected": 0},
    )
    per_class = audit_file_data.get("per_class", {})
    if not audit_file_data:
        # Standalone live count inspection
        live_total = 0
        for cname, cinfo in schema.get("catalog", {}).get("classes", {}).items():
            cnt = int(cinfo.get("count", 0))
            if cnt > 0:
                per_class[cname] = {"inserted": cnt, "updated": 0, "skipped": 0}
                live_total += cnt
        eq = {"read_total": live_total, "inserted": live_total, "updated": 0, "skipped": 0, "rejected": 0}

    eq_split = int(eq.get("split_extra_segments", 0)) + int(eq.get("split_extra_points", 0))
    eq_sum = int(eq["inserted"]) + int(eq["updated"]) - eq_split + int(eq["skipped"]) + int(eq["rejected"])
    equation_ok = (int(eq["read_total"]) == eq_sum)

    # Topology Enable / Validate
    topology_status = "SKIPPED"
    dirty_areas: list[dict[str, Any]] = []
    if run_topology and un_path:
        emit_progress(45, "Verifier", "Đang chạy Enable/Validate Network Topology...")
        mode_lit = "ONLY_ERRORS" if only_generate_errors else "ENABLE_TOPO"
        try:
            arcpy.un.EnableNetworkTopology(un_path, -1, mode_lit)
            if not only_generate_errors:
                arcpy.un.ValidateNetworkTopology(un_path)
            topology_status = f"OK ({mode_lit})"
        except Exception as exc:
            msg = str(exc)
            if "already enabled" in msg.lower():
                try:
                    arcpy.un.ValidateNetworkTopology(un_path)
                    topology_status = "OK (VALIDATED)"
                except Exception as exc2:
                    topology_status = f"WARN: {str(exc2)[:120]}"
            else:
                topology_status = f"WARN: {msg[:120]}"
        if ds_path and ds_sr:
            dirty_areas = _collect_dirty_and_error_rows(arcpy, ds_path, ds_sr)

    # Connected Trace check
    trace_status = "SKIPPED"
    trace_count = 0
    if run_trace and un_path and ds_path and topology_status.startswith("OK") and not only_generate_errors:
        emit_progress(75, "Verifier", "Đang chạy Connected Trace...")
        try:
            # Pick first existing ElectricDevice or StructureJunction feature
            start_fc = None
            for cand in ("ElectricDevice", "ElectricJunction", "StructureJunction"):
                cinfo = schema.get("catalog", {}).get("classes", {}).get(cand)
                if cinfo and cinfo.get("count", 0) > 0:
                    start_fc = cinfo["catalog_path"]
                    break
            if start_fc:
                start_pt = None
                with arcpy.da.SearchCursor(start_fc, ["SHAPE@"]) as cur:
                    for (g,) in cur:
                        if g is not None:
                            start_pt = g
                            break
                if start_pt is not None:
                    tmp_mem = r"memory\svt_trace_start"
                    if arcpy.Exists(tmp_mem):
                        arcpy.management.Delete(tmp_mem)
                    arcpy.management.CreateFeatureclass("memory", "svt_trace_start", "POINT", spatial_reference=ds_sr)
                    with arcpy.da.InsertCursor(tmp_mem, ["SHAPE@"]) as ic:
                        ic.insertRow([start_pt.centroid])
                    trace_json = out_base / f"trace_{bid}.json"
                    tr_res = arcpy.un.Trace(
                        in_utility_network=un_path,
                        trace_type="CONNECTED",
                        starting_points=tmp_mem,
                        result_types=["ELEMENTS"],
                        out_json_file=str(trace_json),
                    )
                    if trace_json.exists():
                        tdata = json.loads(trace_json.read_text(encoding="utf-8"))
                        trace_count = len(tdata.get("traceResults", {}).get("elements", []))
                    trace_status = f"OK (CONNECTED · elements={trace_count} · msg={tr_res.status})"
                else:
                    trace_status = "SKIPPED (no start geometry)"
            else:
                trace_status = "SKIPPED (empty UN)"
        except Exception as exc:
            trace_status = f"WARN: {str(exc)[:120]}"

    topo_failed = topology_status.startswith("WARN") or topology_status.startswith("ERROR")
    trace_failed = trace_status.startswith("WARN") or trace_status.startswith("ERROR")
    passed = equation_ok and len([d for d in dirty_areas if d["status"] == "ERROR"]) == 0 and (not topo_failed) and (not trace_failed)
    report_data = {
        "batch_id": bid,
        "workspace": workspace,
        "timestamp": _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "equation": eq,
        "equation_ok": equation_ok,
        "per_class": per_class,
        "topology_status": topology_status,
        "trace_status": trace_status,
        "trace_count": trace_count,
        "dirty_areas": dirty_areas,
        "passed": passed,
    }

    emit_progress(90, "Verifier", "Đang xuất báo cáo HTML & Excel nghiệm thu...")
    html_path = _write_html_report(report_data, out_base / f"SVT_UN_Report_{bid}.html")
    xlsx_path = _write_excel_report(report_data, out_base / f"SVT_UN_Report_{bid}.xlsx")
    report_data["report_html"] = html_path
    report_data["report_xlsx"] = xlsx_path
    report_data["summary_text"] = (
        f"Batch {bid} · Đối soát 1-1: {'PASS' if equation_ok else 'LỆCH'} · Topology: {topology_status} · "
        f"Trace: {trace_status} · Dirty/Errors: {len(dirty_areas)}"
    )

    emit_progress(100, "Verifier", "Hoàn tất nghiệm thu.")
    emit_log(
        "PASS" if passed else "ERROR",
        "PASS-LOAD-01" if passed else "ERR-TOPO-01",
        "Verifier",
        report_data["summary_text"],
    )
    return report_data
