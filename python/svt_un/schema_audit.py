"""Read-only ArcGIS Utility Network schema auditor (SDE & Mobile/File GDB) + Excel comparison exporter."""

from __future__ import annotations

import datetime as _dt
import os
import re
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .protocol import emit_log, emit_progress

CORE_UN_CLASSES = (
    "StructureJunction",
    "StructureLine",
    "StructureBoundary",
    "ElectricAssembly",
    "ElectricLine",
    "ElectricDevice",
    "ElectricJunction",
)

NON_SPATIAL_UN_TABLES = (
    "StructureJunctionObject",
    "StructureEdgeObject",
    "ElectricJunctionObject",
    "ElectricEdgeObject",
)

SYSTEM_DOMAIN_TOKENS = (
    "_FeatureSourceID",
    "_IsContentVisible",
    "_TierTopologyType",
    "_IsDirty",
    "_IsDeleted",
    "_AssociationStatus",
    "_UnknownAssetType",
    "_FlowDirection",
    "_IsSubnetworkController",
    "_IsConnected",
    "_TierName",
    "_TerminalNames",
)


def _short_name(full_name: str) -> str:
    return full_name.split(".")[-1] if full_name else full_name


def _is_system_domain(domain_name: str) -> bool:
    return any(tok.lower() in domain_name.lower() for tok in SYSTEM_DOMAIN_TOKENS)


def _extract_un_numeric_id(domains_map: dict[str, Any]) -> str | None:
    """Extract numeric Utility Network ID (e.g. '406') from '<UnName>_<id>_AssociationStatus' domain in O(1)."""
    for dname in domains_map:
        m = re.search(r"_(\d+)_AssociationStatus$", str(dname), re.I)
        if m:
            return m.group(1)
    return None


def _make_check(item: str, actual: str, status: str) -> dict[str, str]:
    if status == "PASS":
        bg, fg = "#DCFCE7", "#166534"
    elif status == "WARN":
        bg, fg = "#FEF3C7", "#92400E"
    else:
        bg, fg = "#FEE2E2", "#991B1B"
    return {"item": item, "actual": actual, "status": status, "badge_bg": bg, "badge_fg": fg}


def _extent_to_wgs84_bounds(arcpy_mod: Any, fc_path: str) -> dict[str, Any] | None:
    sr_4326 = arcpy_mod.SpatialReference(4326)
    minx = miny = maxx = maxy = None
    count = 0
    with arcpy_mod.da.SearchCursor(fc_path, ["SHAPE@"]) as cur:
        for (geom,) in cur:
            if geom is None:
                continue
            count += 1
            try:
                transforms = arcpy_mod.ListTransformations(geom.spatialReference, sr_4326)
                g4326 = geom.projectAs(sr_4326, transforms[0] if transforms else "")
            except Exception:
                g4326 = geom.projectAs(sr_4326)
            ext = g4326.extent
            if ext is None:
                continue
            minx = ext.XMin if minx is None else min(minx, ext.XMin)
            miny = ext.YMin if miny is None else min(miny, ext.YMin)
            maxx = ext.XMax if maxx is None else max(maxx, ext.XMax)
            maxy = ext.YMax if maxy is None else max(maxy, ext.YMax)
    if minx is None:
        return None
    return {
        "count": count,
        "min_lon": round(float(minx), 6),
        "min_lat": round(float(miny), 6),
        "max_lon": round(float(maxx), 6),
        "max_lat": round(float(maxy), 6),
    }


def _fast_row_count(arcpy_mod: Any, dataset_path: str) -> int:
    """Fast row count over remote SDE (avoids slow ~2.7s GetCount GP overhead)."""
    try:
        with arcpy_mod.da.SearchCursor(dataset_path, ["OID@"]) as cur:
            return sum(1 for _ in cur)
    except Exception:
        return int(arcpy_mod.management.GetCount(dataset_path)[0])


def _detect_un_dataset(arcpy_mod: Any, workspace_path: str) -> tuple[str | None, str | None, str | None, list[str], Any]:
    """Return (feature_dataset_path, un_dataset_path, service_territory_path, dataset_fcs, ds_spatial_ref).

    Uses arcpy.Describe(ds_path).children instead of slow recursive arcpy.da.Describe on remote SDE.
    """
    old_ws = arcpy_mod.env.workspace
    try:
        arcpy_mod.env.workspace = workspace_path
        datasets = arcpy_mod.ListDatasets(feature_type="Feature") or []
        for ds in datasets:
            ds_path = os.path.join(workspace_path, ds)
            un_path = None
            st_path = None
            ds_fcs: list[str] = []
            ds_sr = None
            try:
                d_fast = arcpy_mod.Describe(ds_path)
                ds_sr = getattr(d_fast, "spatialReference", None)
                for ch in getattr(d_fast, "children", None) or []:
                    dtype = str(getattr(ch, "dataType", ""))
                    cname = str(getattr(ch, "name", ""))
                    cpath = getattr(ch, "catalogPath", None) or os.path.join(ds_path, cname)
                    if dtype == "UtilityNetwork":
                        un_path = cpath
                    elif dtype == "FeatureClass":
                        ds_fcs.append(cname)
                        if _short_name(cname).lower() == "serviceterritory":
                            st_path = cpath
            except Exception:
                pass
            if not ds_fcs:
                arcpy_mod.env.workspace = ds_path
                ds_fcs = sorted(arcpy_mod.ListFeatureClasses() or [])
            else:
                ds_fcs = sorted(ds_fcs)
            if not st_path:
                for fc in ds_fcs:
                    if _short_name(fc).lower() == "serviceterritory":
                        st_path = os.path.join(ds_path, fc)
                        break
            if not un_path:
                arcpy_mod.env.workspace = ds_path
                for cand in arcpy_mod.ListDatasets(wild_card="*", feature_type="UtilityNetwork") or []:
                    un_path = os.path.join(ds_path, cand)
                    break
            if not un_path:
                arcpy_mod.env.workspace = workspace_path
                for cand in arcpy_mod.ListDatasets(wild_card="*", feature_type="") or []:
                    if "utilitynetwork" in cand.lower():
                        un_path = os.path.join(workspace_path, cand)
                        break
            if un_path or st_path:
                return ds_path, un_path, st_path, ds_fcs, ds_sr
        return None, None, None, [], None
    finally:
        arcpy_mod.env.workspace = old_ws


def audit_un_schema(workspace_path: str) -> dict[str, Any]:
    """100% read-only Utility Network schema audit with ERR-SCHEMA-01 gate & ASSETTYPE <= 1023 check."""
    import arcpy

    emit_progress(10, "Schema Audit", f"Đang kết nối chỉ-đọc: {workspace_path}")
    if not os.path.exists(workspace_path):
        raise FileNotFoundError(f"Không tìm thấy workspace/connection: {workspace_path}")

    ws_desc = arcpy.Describe(workspace_path)
    ws_type = getattr(ws_desc, "workspaceType", "Unknown")
    ds_path, un_path, st_path, ds_fcs, ds_sr = _detect_un_dataset(arcpy, workspace_path)

    if not ds_path:
        emit_log("ERROR", "ERR-SCHEMA-01", "Schema", f"Không tìm thấy Feature Dataset Utility Network trong {workspace_path}.")
        return {
            "workspace": workspace_path,
            "workspace_type": ws_type,
            "schema_ready": False,
            "commit_allowed": False,
            "checks": [_make_check("Utility Network Dataset", "Không tìm thấy UN trong workspace", "ERR-SCHEMA-01")],
            "catalog": {"classes": {}, "domains": {}, "tiers": [], "domain_networks": []},
            "service_territory_bounds": None,
        }

    sr = ds_sr if ds_sr is not None else arcpy.Describe(ds_path).spatialReference
    sr_name = getattr(sr, "name", "Unknown")
    sr_wkid = int(getattr(sr, "factoryCode", 0) or 0)

    emit_progress(30, "Schema Audit", "Đang đọc Domains (Split Policy, ASSETTYPE <= 1023)...")
    domains_map: dict[str, dict[str, Any]] = {}
    evn_domains: list[str] = []
    for d in arcpy.da.ListDomains(workspace_path):
        dname = d.name
        dtype = getattr(d, "type", "")
        ddtype = getattr(d, "domainType", "")
        split_pol = getattr(d, "splitPolicy", "")
        merge_pol = getattr(d, "mergePolicy", "")
        coded_vals: dict[str, str] = {}
        if ddtype == "CodedValue":
            for code, lbl in (d.codedValues or {}).items():
                coded_vals[str(code)] = str(lbl)
        domains_map[dname] = {
            "name": dname,
            "type": str(dtype),
            "domain_type": str(ddtype),
            "split_policy": str(split_pol),
            "merge_policy": str(merge_pol),
            "coded_values": coded_vals,
            "is_system": _is_system_domain(dname),
        }
        if not _is_system_domain(dname):
            evn_domains.append(dname)

    un_numeric_id = _extract_un_numeric_id(domains_map)

    emit_progress(50, "Schema Audit", "Đang đọc các lớp UN, Fields, Subtypes và Counts...")
    old_ws = arcpy.env.workspace
    classes_info: dict[str, dict[str, Any]] = {}
    has_z = False
    has_m = False
    is_versioned = False
    assettype_violations: list[str] = []
    split_policy_warnings: list[str] = []
    try:
        arcpy.env.workspace = ds_path
        fcs = ds_fcs if ds_fcs else sorted(arcpy.ListFeatureClasses() or [])
        for fc in fcs:
            short = _short_name(fc)
            fc_path = os.path.join(ds_path, fc)
            if short not in CORE_UN_CLASSES:
                continue
            d_fc = arcpy.da.Describe(fc_path)
            fc_has_z = bool(d_fc.get("hasZ", False))
            fc_has_m = bool(d_fc.get("hasM", False))
            has_z = has_z or fc_has_z
            has_m = has_m or fc_has_m
            is_versioned = is_versioned or bool(d_fc.get("isVersioned", False))
            cnt = _fast_row_count(arcpy, fc_path)

            fields_list: list[dict[str, Any]] = []
            for f in d_fc.get("fields", []) or []:
                if f.required or f.type in ("Geometry", "OID", "Blob", "Raster"):
                    continue
                fields_list.append(
                    {
                        "name": f.name,
                        "alias": f.aliasName or f.name,
                        "type": f.type,
                        "length": int(f.length or 0),
                        "nullable": bool(f.isNullable),
                        "domain": f.domain or "",
                    }
                )

            subtypes_raw = (arcpy.da.ListSubtypes(fc_path) or {}) if d_fc.get("subtypeFieldName") else {}
            subtypes_out: dict[str, dict[str, Any]] = {}
            for st_code, st_info in subtypes_raw.items():
                st_name = str(st_info.get("Name", ""))
                fld_vals = st_info.get("FieldValues", {}) or {}
                at_domain_name = ""
                for fname, tup in fld_vals.items():
                    if fname.upper() == "ASSETTYPE" and len(tup) >= 2 and tup[1] is not None:
                        dom_obj = tup[1]
                        at_domain_name = getattr(dom_obj, "name", str(dom_obj))
                        dom_meta = domains_map.get(at_domain_name)
                        if dom_meta:
                            for code_str in dom_meta["coded_values"]:
                                try:
                                    c_int = int(float(code_str))
                                    if c_int > 1023 or c_int < 0:
                                        assettype_violations.append(f"{short}[AG={st_code}]: {at_domain_name}={code_str}")
                                except ValueError:
                                    pass
                            sp = dom_meta.get("split_policy", "")
                            if sp and sp.lower() != "duplicate" and short == "ElectricLine":
                                split_policy_warnings.append(f"{short}.{at_domain_name} SplitPolicy={sp}")
                subtypes_out[str(st_code)] = {"code": int(st_code), "name": st_name, "assettype_domain": at_domain_name}

            classes_info[short] = {
                "full_name": fc,
                "catalog_path": fc_path,
                "is_spatial": True,
                "count": cnt,
                "has_z": fc_has_z,
                "has_m": fc_has_m,
                "is_versioned": bool(d_fc.get("isVersioned", False)),
                "non_sys_field_count": len(fields_list),
                "fields": fields_list,
                "subtype_count": len(subtypes_out),
                "subtypes": subtypes_out,
            }

        # Inspect 4 Non-Spatial UN Object tables at workspace root
        non_spatial_info: dict[str, dict[str, Any]] = {}
        arcpy.env.workspace = workspace_path
        for tbl in sorted(arcpy.ListTables() or []):
            tshort = _short_name(tbl)
            if tshort not in NON_SPATIAL_UN_TABLES:
                continue
            tpath = os.path.join(workspace_path, tbl)
            d_tbl = arcpy.da.Describe(tpath)
            tcnt = _fast_row_count(arcpy, tpath)
            tfields: list[dict[str, Any]] = []
            for f in d_tbl.get("fields", []) or []:
                if f.required or f.type in ("Geometry", "OID", "Blob", "Raster"):
                    continue
                tfields.append({
                    "name": f.name, "alias": f.aliasName or f.name, "type": f.type,
                    "length": int(f.length or 0), "nullable": bool(f.isNullable), "domain": f.domain or "",
                })
            tsub_raw = (arcpy.da.ListSubtypes(tpath) or {}) if d_tbl.get("subtypeFieldName") else {}
            tsubs = {str(sc): {"code": int(sc), "name": str(si.get("Name", ""))} for sc, si in tsub_raw.items()}
            tmeta = {
                "full_name": tbl, "catalog_path": tpath, "is_spatial": False,
                "count": tcnt, "has_z": False, "has_m": False, "is_versioned": False,
                "non_sys_field_count": len(tfields), "fields": tfields,
                "subtype_count": len(tsubs), "subtypes": tsubs,
            }
            non_spatial_info[tshort] = tmeta
            classes_info[tshort] = tmeta
    finally:
        arcpy.env.workspace = old_ws

    emit_progress(72, "Schema Audit", "Đang đọc Tiers, Terminals & Network Rules...")
    dn_out: list[dict[str, Any]] = []
    all_tiers: list[str] = []
    terminal_configs_out: list[dict[str, Any]] = []
    rules_summary: dict[str, Any] = {"total_rules": 0, "by_type": {}, "covered_ag_at": []}
    schema_gen = None
    pro_ver = None
    if un_path:
        try:
            u_desc = arcpy.Describe(un_path)
            schema_gen = getattr(u_desc, "schemaGeneration", None)
            pro_ver = getattr(u_desc, "proVersion", None)
            for dn in getattr(u_desc, "domainNetworks", []) or []:
                dname = getattr(dn, "domainNetworkName", "")
                tiers = [getattr(t, "name", "") for t in (getattr(dn, "tiers", []) or [])]
                all_tiers.extend(tiers)
                dn_out.append({"name": dname, "tiers": tiers})
            for tc in getattr(u_desc, "terminalConfigurations", []) or []:
                terms = []
                up_id = down_id = None
                for t in getattr(tc, "terminals", []) or []:
                    tid = int(getattr(t, "terminalId", 0))
                    tname = str(getattr(t, "terminalName", ""))
                    is_up = bool(getattr(t, "isUpstreamTerminal", False))
                    terms.append({"id": tid, "name": tname, "is_upstream": is_up})
                    if is_up and up_id is None:
                        up_id = tid
                    elif not is_up and down_id is None:
                        down_id = tid
                terminal_configs_out.append({
                    "name": str(getattr(tc, "terminalConfigurationName", "")),
                    "id": int(getattr(tc, "terminalConfigurationId", 0)),
                    "upstream_id": up_id if up_id is not None else (terms[0]["id"] if terms else 1),
                    "downstream_id": down_id if down_id is not None else (terms[-1]["id"] if terms else 2),
                    "terminals": terms,
                })
        except Exception as exc:
            emit_log("WARN", "WARN-DOM-03", "Schema", f"Không đọc đủ metadata UN Tiers/Terminals: {exc}")

        # Export rules read-only to check AG/AT coverage
        import csv as _csv
        import tempfile as _tf
        tmp_csv = os.path.join(_tf.gettempdir(), f"svt_rules_{os.getpid()}.csv")
        try:
            if os.path.exists(tmp_csv):
                os.remove(tmp_csv)
            arcpy.un.ExportRules(un_path, "ALL", tmp_csv)
            if os.path.exists(tmp_csv):
                by_type: dict[str, int] = {}
                covered: set[tuple[str, str, str]] = set()
                with open(tmp_csv, "r", encoding="utf-8-sig") as rf:
                    for row in _csv.DictReader(rf):
                        rt = str(row.get("RULETYPE", "")).strip()
                        if rt:
                            by_type[rt] = by_type.get(rt, 0) + 1
                        for pref in ("FROM", "TO", "VIA"):
                            fc_n = _short_name(str(row.get(f"{pref}FEATURECLASS", "")).strip())
                            ag_n = str(row.get(f"{pref}ASSETGROUP", "")).strip()
                            at_n = str(row.get(f"{pref}ASSETTYPE", "")).strip()
                            if fc_n and ag_n:
                                covered.add((fc_n, ag_n, at_n))
                rules_summary = {
                    "total_rules": sum(by_type.values()),
                    "by_type": by_type,
                    "covered_ag_at": [list(x) for x in sorted(covered)],
                }
        except Exception as exc:
            err_txt = str(exc)
            if "002144" in err_txt:
                emit_log(
                    "INFO",
                    "INF-INIT-00",
                    "Schema",
                    "ExportRules yêu cầu đăng nhập tài khoản Portal UN Owner (ERROR 002144) — chuyển sang đếm trực tiếp bảng UN Rules (chỉ-đọc).",
                )
                if un_numeric_id:
                    ds_base = os.path.basename(ds_path)
                    pref = ds_base.split(".", 1)[0] + "." if "." in ds_base else ""
                    for pfx in (pref, ""):
                        cand = os.path.join(workspace_path, f"{pfx}UN_{un_numeric_id}_Rules")
                        try:
                            if arcpy.Exists(cand):
                                rcnt = _fast_row_count(arcpy, cand)
                                rules_summary["total_rules"] = rcnt
                                rules_summary["note"] = "Counted read-only from UN_<id>_Rules (ExportRules requires Portal UN Owner)"
                                break
                        except Exception:
                            continue
            else:
                emit_log("WARN", "WARN-DOM-03", "Schema", f"Không xuất được Network Rules read-only: {err_txt}")
        finally:
            try:
                if os.path.exists(tmp_csv):
                    os.remove(tmp_csv)
            except Exception:
                pass

    emit_progress(85, "Schema Audit", "Đang tính biên ServiceTerritory (WGS84)...")
    st_bounds = None
    if st_path and arcpy.Exists(st_path):
        st_bounds = _extent_to_wgs84_bounds(arcpy, st_path)

    # Evaluate checks & Gate 1 (ERR-SCHEMA-01)
    checks: list[dict[str, str]] = []
    checks.append(_make_check("Kết nối EGDB / UN", f"{os.path.basename(workspace_path)} ({ws_type})", "PASS"))
    checks.append(
        _make_check(
            "Hệ tọa độ & Z/M",
            f"EPSG:{sr_wkid} ({sr_name}) · Z={has_z} · M={has_m}",
            "PASS" if sr_wkid > 0 and has_z else "WARN",
        )
    )
    if st_bounds:
        checks.append(
            _make_check(
                "Biên ServiceTerritory",
                f"Lon {st_bounds['min_lon']:.4f}–{st_bounds['max_lon']:.4f} · Lat {st_bounds['min_lat']:.4f}–{st_bounds['max_lat']:.4f} ({st_bounds['count']} vùng)",
                "PASS",
            )
        )
    else:
        checks.append(_make_check("Biên ServiceTerritory", "Không có polygon ServiceTerritory", "WARN"))

    # Business fields check
    total_biz_fields = sum(c["non_sys_field_count"] for c in classes_info.values())
    key_fields_present = any(
        any(f["name"].upper() == "PMIS_ID" for f in c["fields"])
        for c in classes_info.values()
    )
    checks.append(
        _make_check(
            "Cột nghiệp vụ (Lớp UN)",
            f"{len(classes_info)} lớp · {total_biz_fields} cột · PMIS_ID={'Có' if key_fields_present else 'Thiếu'}",
            "PASS" if key_fields_present else "WARN",
        )
    )

    # Subtypes (AssetGroup)
    classes_with_subtypes = [k for k, v in classes_info.items() if v["subtype_count"] > 1]
    subtype_ok = len(classes_with_subtypes) > 0
    checks.append(
        _make_check(
            "Subtypes (AssetGroup)",
            (
                f"{len(classes_with_subtypes)}/{len(classes_info)} lớp có AssetGroup ({', '.join(classes_with_subtypes[:4])})"
                if subtype_ok
                else "Mỗi lớp mới có 1 subtype (0: Unknown)"
            ),
            "PASS" if subtype_ok else "WARN",
        )
    )

    # Domains
    dom_ok = len(evn_domains) > 0
    checks.append(
        _make_check(
            "Coded Value Domains",
            (
                f"{len(evn_domains)} domain nghiệp vụ / {len(domains_map)} tổng"
                if dom_ok
                else f"Chỉ có {len(domains_map)} domain hệ thống, thiếu domain EVN"
            ),
            "PASS" if dom_ok else "WARN",
        )
    )

    # ASSETTYPE <= 1023 & Split Policy
    if assettype_violations:
        checks.append(_make_check("Ràng buộc ASSETTYPE ≤ 1023", f"Vi phạm: {', '.join(assettype_violations[:3])}", "ERR-SCHEMA-01"))
    else:
        sp_note = f" · Cảnh báo SplitPolicy: {len(split_policy_warnings)}" if split_policy_warnings else " · SplitPolicy OK"
        checks.append(_make_check("Ràng buộc ASSETTYPE ≤ 1023", f"Tất cả mã ASSETTYPE ≤ 1023{sp_note}", "WARN" if split_policy_warnings else "PASS"))

    # Tiers & Rules + Non-Spatial Objects
    tiers_ok = len(all_tiers) > 0
    schema_ready = subtype_ok and dom_ok and tiers_ok and not assettype_violations
    tier_detail = f"Tiers={all_tiers} · BranchVersioned={is_versioned}" if tiers_ok else f"Tiers=[] · BranchVersioned={is_versioned}"
    checks.append(_make_check("Tiers & Branch Versioning", tier_detail, "PASS" if tiers_ok else "ERR-SCHEMA-01"))
    checks.append(_make_check(
        "Network Rules & Non-Spatial",
        f"Rules={rules_summary['total_rules']} · Terminals={len(terminal_configs_out)} · ObjectTables={len(non_spatial_info)}",
        "PASS" if rules_summary["total_rules"] > 0 else "WARN",
    ))

    emit_progress(100, "Schema Audit", "Hoàn tất kiểm định Schema UN.")
    if schema_ready:
        emit_log("PASS", "PASS-CRS-01", "Schema", f"Schema UN sẵn sàng ({sr_name}, {len(evn_domains)} domain, Tiers={all_tiers}).")
    else:
        emit_log(
            "ERROR",
            "ERR-SCHEMA-01",
            "Schema",
            f"UN chưa đủ Subtype/Domain/Tiers (AG lớp={len(classes_with_subtypes)}, EVN domain={len(evn_domains)}, Tiers={len(all_tiers)}). Đã khóa COMMIT.",
            zoom=[st_bounds["min_lon"], st_bounds["min_lat"], st_bounds["max_lon"], st_bounds["max_lat"]] if st_bounds else None,
        )

    return {
        "workspace": workspace_path,
        "workspace_type": ws_type,
        "feature_dataset": ds_path,
        "un_path": un_path,
        "service_territory_path": st_path,
        "spatial_reference": {"name": sr_name, "wkid": sr_wkid, "has_z": has_z, "has_m": has_m},
        "is_versioned": is_versioned,
        "schema_generation": schema_gen,
        "pro_version": pro_ver,
        "service_territory_bounds": st_bounds,
        "schema_ready": schema_ready,
        "commit_allowed": schema_ready,
        "assettype_violations": assettype_violations,
        "split_policy_warnings": split_policy_warnings,
        "checks": checks,
        "catalog": {
            "classes": classes_info,
            "non_spatial_objects": non_spatial_info,
            "domains": domains_map,
            "evn_domain_count": len(evn_domains),
            "tiers": all_tiers,
            "domain_networks": dn_out,
            "terminal_configs": terminal_configs_out,
            "rules_summary": rules_summary,
            "un_numeric_id": un_numeric_id,
        },
    }


def export_schema_report_xlsx(audit_result: dict[str, Any], output_xlsx: str | Path) -> str:
    wb = openpyxl.Workbook()
    fill = PatternFill("solid", fgColor="0369A1")
    font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    ws_sum = wb.active
    ws_sum.title = "TONG_QUAN"
    ws_sum.append(["Hạng mục kiểm tra", "Giá trị thực tế", "Trạng thái"])
    for ci in range(1, 4):
        c = ws_sum.cell(row=1, column=ci)
        c.fill = fill
        c.font = font
    for chk in audit_result.get("checks", []):
        ws_sum.append([chk["item"], chk["actual"], chk["status"]])
    ws_sum.column_dimensions["A"].width = 30
    ws_sum.column_dimensions["B"].width = 62
    ws_sum.column_dimensions["C"].width = 18

    ws_f = wb.create_sheet("CLASSES_FIELDS")
    ws_f.append(["Class", "Field", "Alias", "Type", "Length", "Nullable", "Domain"])
    for ci in range(1, 8):
        c = ws_f.cell(row=1, column=ci)
        c.fill = fill
        c.font = font
    for cname, cinfo in audit_result.get("catalog", {}).get("classes", {}).items():
        for f in cinfo.get("fields", []):
            ws_f.append([cname, f["name"], f["alias"], f["type"], f["length"], f["nullable"], f["domain"]])

    ws_st = wb.create_sheet("SUBTYPES")
    ws_st.append(["Class", "AssetGroup_Code", "AssetGroup_Name", "AssetType_Domain"])
    for ci in range(1, 5):
        c = ws_st.cell(row=1, column=ci)
        c.fill = fill
        c.font = font
    for cname, cinfo in audit_result.get("catalog", {}).get("classes", {}).items():
        for sc, si in cinfo.get("subtypes", {}).items():
            ws_st.append([cname, int(sc), si["name"], si.get("assettype_domain", "")])

    ws_d = wb.create_sheet("DOMAINS")
    ws_d.append(["Domain_Name", "Type", "Domain_Type", "Split_Policy", "Is_System", "Code", "Label"])
    for ci in range(1, 8):
        c = ws_d.cell(row=1, column=ci)
        c.fill = fill
        c.font = font
    for dname, dinfo in audit_result.get("catalog", {}).get("domains", {}).items():
        cvals = dinfo.get("coded_values", {})
        if not cvals:
            ws_d.append([dname, dinfo["type"], dinfo["domain_type"], dinfo.get("split_policy", ""), dinfo["is_system"], "", ""])
        else:
            for code, lbl in cvals.items():
                ws_d.append([dname, dinfo["type"], dinfo["domain_type"], dinfo.get("split_policy", ""), dinfo["is_system"], code, lbl])

    for ws in (ws_f, ws_st, ws_d):
        ws.freeze_panes = "A2"
        for ci in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 24

    out_path = Path(output_xlsx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    emit_log("PASS", "PASS-LOAD-01", "Schema", f"Đã xuất báo cáo đối chiếu Schema: {out_path}")
    return str(out_path)
