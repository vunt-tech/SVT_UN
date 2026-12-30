"""Geometry synthesis v1.2.6: VN Lat/Lon swap, CPC backslash path cleaner, scrap warehouse detector,
Multi-Hop Parent Coordinate Index (1..6 hops w/ root-cause diagnosis & cycle guard), Trụ điện -> Vị trí merge,
STTPMIS/Tree + Tap-Connected 1-pole/N-pole Polyline Z, Phase bitmask, Snapping/Splitting & dynamic SR + Datum transform."""

from __future__ import annotations

import math
import re
from collections import defaultdict
from typing import Any

from .excel_viewer import parse_vn_coord_pair
from .protocol import haversine_m, norm_key

_NAT_NUM_RE = re.compile(r"(\d+)")
_SCRAP_KEYWORDS = (
    "kho thu hoi",
    "kho thiet bi nhap sai",
    "nhap sai xoa",
    "kho new",
    "thanh ly",
)


def parse_xy_pair(x_raw: Any = None, y_raw: Any = None, combined_raw: Any = None) -> tuple[float, float, bool] | None:
    return parse_vn_coord_pair(x_raw, y_raw, combined_raw)


def clean_cpc_path(path_str: str) -> list[str]:
    """Split CPC backslash hierarchy path and strip whitespace on every segment."""
    if not path_str or "\\" not in str(path_str):
        return []
    return [seg.strip() for seg in str(path_str).split("\\") if seg.strip()]


def is_warehouse_scrap_path(text: str) -> bool:
    nk = norm_key(text)
    if not nk:
        return False
    return any(k in nk for k in _SCRAP_KEYWORDS)


def parse_phase_bitmask(raw: Any) -> int | None:
    """Convert phase text ('ABC', '3 pha', 'AB', 'A', '1 pha') to Esri UN integer bitmask (A=4, B=2, C=1)."""
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    su = s.upper().replace(" ", "")
    if su in ("ABC", "3PHA", "3P", "BA PHA", "BAPHA"):
        return 7
    if su in ("1PHA", "1P"):
        return 4
    mask = 0
    if "A" in su:
        mask |= 4
    if "B" in su:
        mask |= 2
    if "C" in su:
        mask |= 1
    return mask if mask > 0 else None


def check_within_bounds(lon: float, lat: float, bounds: dict[str, Any] | None) -> tuple[bool, float]:
    if not bounds or "min_lon" not in bounds:
        return True, 0.0
    clon = min(max(lon, float(bounds["min_lon"])), float(bounds["max_lon"]))
    clat = min(max(lat, float(bounds["min_lat"])), float(bounds["max_lat"]))
    if clon == lon and clat == lat:
        return True, 0.0
    return False, haversine_m(lon, lat, clon, clat)


class MultiHopSpatialIndex:
    """Recursive multi-hop coordinate resolver supporting EVN-ICT IDs, Mã tìm kiếm thiết bị aliases & CPC backslash paths."""

    def __init__(self) -> None:
        self.nodes: dict[str, dict[str, Any]] = {}          # primary_key_norm -> node dict
        self.search_alias: dict[str, str] = {}              # search_id_norm -> primary_key_norm
        self.path_to_node: dict[str, str] = {}              # normalized full CPC path -> primary_key_norm
        self.seg_to_pole: dict[str, str] = {}               # normalized final pole segment name -> primary_key_norm

    def register_node(
        self,
        node_id: str,
        lon: float | None = None,
        lat: float | None = None,
        parent_id: str = "",
        search_id: str = "",
        parent_search_id: str = "",
        cpc_path: str = "",
        name: str = "",
        is_pole: bool = False,
        sheet_name: str = "",
    ) -> None:
        pk = norm_key(node_id)
        if not pk:
            return
        existing = self.nodes.get(pk)
        has_xy = lon is not None and lat is not None
        node = {
            "id": str(node_id).strip(),
            "lon": float(lon) if has_xy else (existing["lon"] if existing else None),
            "lat": float(lat) if has_xy else (existing["lat"] if existing else None),
            "parent_id": str(parent_id or "").strip(),
            "parent_search_id": str(parent_search_id or "").strip(),
            "cpc_path": str(cpc_path or "").strip(),
            "name": str(name or "").strip(),
            "is_pole": bool(is_pole or (existing and existing.get("is_pole"))),
            "sheet_name": sheet_name,
        }
        self.nodes[pk] = node
        if search_id:
            sk = norm_key(search_id)
            if sk:
                self.search_alias[sk] = pk
        if is_pole and has_xy:
            if name:
                nk = norm_key(name)
                if nk and nk not in self.seg_to_pole:
                    self.seg_to_pole[nk] = pk
            if cpc_path:
                segs = clean_cpc_path(cpc_path)
                if segs:
                    full_norm = "\\".join(norm_key(s) for s in segs)
                    self.path_to_node[full_norm] = pk
                    last_norm = norm_key(segs[-1])
                    if last_norm and last_norm not in self.seg_to_pole:
                        self.seg_to_pole[last_norm] = pk

    def _lookup_node_key(self, raw_ref: str) -> str | None:
        nk = norm_key(raw_ref)
        if not nk:
            return None
        if nk in self.nodes:
            return nk
        if nk in self.search_alias:
            return self.search_alias[nk]
        if nk in self.seg_to_pole:
            return self.seg_to_pole[nk]
        return None

    def resolve_coord_detailed(
        self,
        node_id: str = "",
        parent_id: str = "",
        parent_search_id: str = "",
        cpc_path: str = "",
        max_hops: int = 6,
    ) -> dict[str, Any]:
        """Trace coordinates across 1..max_hops parents and diagnose MISSING_ROOT_XY vs BROKEN_PARENT_LINK."""
        start_key = self._lookup_node_key(node_id)
        immediate_parent = str(parent_id or parent_search_id or "").strip()
        last_missing_pole: tuple[str, str, int] | None = None
        first_unresolved_ref = ""

        # Hop 0: node itself
        if start_key:
            n0 = self.nodes[start_key]
            if n0["lon"] is not None and n0["lat"] is not None:
                return {
                    "status": "OK",
                    "lon": n0["lon"],
                    "lat": n0["lat"],
                    "root_pole_id": n0["id"],
                    "immediate_parent_id": "",
                    "hops": 0,
                }
            if n0.get("is_pole"):
                last_missing_pole = (n0["id"], n0.get("name", ""), 0)

        # Walk explicit parent pointers up to max_hops
        visited: set[str] = set()
        if start_key:
            visited.add(start_key)
            n0 = self.nodes[start_key]
            cur_refs = [parent_id or n0.get("parent_id", ""), parent_search_id or n0.get("parent_search_id", "")]
        else:
            cur_refs = [parent_id, parent_search_id]

        hops = 1
        while hops <= max_hops:
            next_key = None
            for rf in cur_refs:
                if rf and str(rf).strip():
                    cand = self._lookup_node_key(rf)
                    if cand and cand not in visited:
                        next_key = cand
                        break
                    if not cand and not first_unresolved_ref:
                        first_unresolved_ref = str(rf).strip()
            if not next_key:
                break
            visited.add(next_key)
            nd = self.nodes[next_key]
            if nd["lon"] is not None and nd["lat"] is not None:
                return {
                    "status": "OK",
                    "lon": nd["lon"],
                    "lat": nd["lat"],
                    "root_pole_id": nd["id"],
                    "immediate_parent_id": str(immediate_parent or nd["id"]).strip(),
                    "hops": hops,
                }
            if nd.get("is_pole"):
                last_missing_pole = (nd["id"], nd.get("name", ""), hops)
            cur_refs = [nd.get("parent_id", ""), nd.get("parent_search_id", "")]
            hops += 1

        # Fallback: CPC backslash hierarchy path ancestor prefixes
        if cpc_path and "\\" in cpc_path:
            segs = clean_cpc_path(cpc_path)
            for trim in range(len(segs), 0, -1):
                sub = segs[:trim]
                p_norm = "\\".join(norm_key(s) for s in sub)
                if p_norm in self.path_to_node:
                    pk = self.path_to_node[p_norm]
                    nd = self.nodes[pk]
                    if nd["lon"] is not None and nd["lat"] is not None:
                        return {
                            "status": "OK",
                            "lon": nd["lon"],
                            "lat": nd["lat"],
                            "root_pole_id": nd["id"],
                            "immediate_parent_id": sub[-1],
                            "hops": max(1, len(segs) - trim),
                        }
                seg_k = norm_key(sub[-1])
                if seg_k in self.seg_to_pole:
                    pk = self.seg_to_pole[seg_k]
                    nd = self.nodes[pk]
                    if nd["lon"] is not None and nd["lat"] is not None:
                        return {
                            "status": "OK",
                            "lon": nd["lon"],
                            "lat": nd["lat"],
                            "root_pole_id": nd["id"],
                            "immediate_parent_id": sub[-1],
                            "hops": max(1, len(segs) - trim),
                        }

        if last_missing_pole is not None:
            rpid, rname, rhops = last_missing_pole
            return {
                "status": "MISSING_ROOT_XY",
                "root_pole_id": rpid,
                "root_pole_name": rname,
                "hops": rhops,
                "missing_ref": "",
            }
        return {
            "status": "BROKEN_PARENT_LINK",
            "root_pole_id": "",
            "root_pole_name": "",
            "hops": hops,
            "missing_ref": first_unresolved_ref or immediate_parent,
        }

    def resolve_coord(
        self,
        node_id: str = "",
        parent_id: str = "",
        parent_search_id: str = "",
        cpc_path: str = "",
        max_hops: int = 6,
    ) -> tuple[float, float, str, str, int] | None:
        """Return (lon, lat, root_pole_id, immediate_parent_id, hop_count) or None."""
        det = self.resolve_coord_detailed(
            node_id=node_id,
            parent_id=parent_id,
            parent_search_id=parent_search_id,
            cpc_path=cpc_path,
            max_hops=max_hops,
        )
        if det["status"] == "OK":
            return (det["lon"], det["lat"], det["root_pole_id"], det["immediate_parent_id"], det["hops"])
        return None


def build_pole_index(pole_records: list[dict[str, Any]]) -> dict[str, tuple[float, float, str]]:
    """Backward-compatible O(1) pole index."""
    idx: dict[str, tuple[float, float, str]] = {}
    for p in pole_records:
        lon, lat = p.get("lon"), p.get("lat")
        if lon is None or lat is None:
            continue
        pid = str(p.get("pmis_id", "") or "")
        entry = (float(lon), float(lat), pid)
        for key_name in ("pmis_id", "join_key", "pole_number", "name", "search_id"):
            nk = norm_key(p.get(key_name))
            if nk and nk not in idx:
                idx[nk] = entry
        cpc = str(p.get("join_key") or p.get("cpc_path") or "")
        if "\\" in cpc:
            segs = clean_cpc_path(cpc)
            if segs:
                fk = "\\".join(norm_key(s) for s in segs)
                if fk not in idx:
                    idx[fk] = entry
                lk = norm_key(segs[-1])
                if lk and lk not in idx:
                    idx[lk] = entry
    return idx


def auto_join_equipment_coords(
    equip_records: list[dict[str, Any]],
    pole_index: dict[str, tuple[float, float, str]] | MultiHopSpatialIndex,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], int]:
    """Attach (lon, lat) via either MultiHopSpatialIndex (1..6 hops) or simple dict index."""
    resolved: list[dict[str, Any]] = []
    unmatched: list[dict[str, Any]] = []
    joined_count = 0

    for rec in equip_records:
        if rec.get("lon") is not None and rec.get("lat") is not None:
            resolved.append(rec)
            continue

        if isinstance(pole_index, MultiHopSpatialIndex):
            hit = pole_index.resolve_coord(
                node_id=str(rec.get("pmis_id", "")),
                parent_id=str(rec.get("join_key", "")),
                parent_search_id=str(rec.get("parent_search_id", "")),
                cpc_path=str(rec.get("join_key", "")) if "\\" in str(rec.get("join_key", "")) else "",
            )
            if hit:
                lon, lat, root_pole_id, imm_parent, hops = hit
                rc = dict(rec)
                rc["lon"] = lon
                rc["lat"] = lat
                rc["joined_from_pole"] = root_pole_id
                rc["immediate_parent_id"] = imm_parent
                rc["join_hops"] = hops
                rc["auto_joined"] = True
                joined_count += 1
                resolved.append(rc)
                continue
        else:
            jkey = norm_key(rec.get("join_key") or rec.get("name"))
            if jkey and jkey in pole_index:
                lon, lat, parent_pid = pole_index[jkey]
                rc = dict(rec)
                rc["lon"] = lon
                rc["lat"] = lat
                rc["joined_from_pole"] = parent_pid
                rc["join_hops"] = 1
                rc["auto_joined"] = True
                joined_count += 1
                resolved.append(rc)
                continue

        unmatched.append(rec)
    return resolved, unmatched, joined_count


def merge_pole_attributes_into_positions(
    position_records: list[dict[str, Any]],
    pole_body_records: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], int]:
    """Merge SPC Raw 'Trụ điện 22kV' technical attributes (HEIGHT, POLE_USE, etc.) into parent 'Vị trí 22kV'.

    Returns (updated_positions, merged_count).
    """
    by_key: dict[str, dict[str, Any]] = {}
    for p in position_records:
        for kfield in ("pmis_id", "search_id", "name"):
            nk = norm_key(p.get(kfield))
            if nk and nk not in by_key:
                by_key[nk] = p

    merged_count = 0
    for body in pole_body_records:
        parent_pos = None
        for ref_field in ("join_key", "parent_search_id"):
            rk = norm_key(body.get(ref_field))
            if rk and rk in by_key:
                parent_pos = by_key[rk]
                break
        if parent_pos is None:
            continue
        b_attrs = body.get("attrs", {})
        p_attrs = parent_pos.setdefault("attrs", {})
        for ak, av in b_attrs.items():
            if av is None or str(av).strip() == "":
                continue
            if ak.upper() == "PMIS_ID":
                continue
            if ak.upper() == "NOTES":
                prev = str(p_attrs.get("NOTES", "") or "").strip()
                extra = str(av).strip()
                if extra and extra not in prev:
                    p_attrs["NOTES"] = f"{prev} | Trụ: {extra}".strip(" |")
            elif ak not in p_attrs or p_attrs[ak] in (None, ""):
                p_attrs[ak] = av
        parent_pos["merged_pole_count"] = int(parent_pos.get("merged_pole_count", 0)) + 1
        merged_count += 1
    return position_records, merged_count


def _natural_key(s: str) -> list[Any]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in _NAT_NUM_RE.split(s or "")]


def _nearest_neighbor_chain(poles: list[dict[str, Any]], start_hint: str = "") -> list[dict[str, Any]]:
    if len(poles) <= 2:
        return list(poles)
    remaining = list(poles)
    start_idx = 0
    if start_hint:
        nh = norm_key(start_hint)
        for i, p in enumerate(remaining):
            if norm_key(p.get("pmis_id")) == nh or norm_key(p.get("name")) == nh or norm_key(p.get("join_key")) == nh:
                start_idx = i
                break
    ordered = [remaining.pop(start_idx)]
    while remaining:
        cur = ordered[-1]
        best_i = min(
            range(len(remaining)),
            key=lambda i: haversine_m(cur["lon"], cur["lat"], remaining[i]["lon"], remaining[i]["lat"]),
        )
        ordered.append(remaining.pop(best_i))
    return ordered


_ZERO_PAD_RE = re.compile(r"\b0+(\d+)\b")


def _strip_leading_zeros(nk: str) -> str:
    return _ZERO_PAD_RE.sub(r"\1", nk)


def _pole_name_variants(raw: str, strip_slash_prefixes: bool = True) -> list[str]:
    """Generate ordered lookup variants for EVN pole codes (e.g. '471/E5/85/08' -> ['471 e5 85 08', '471 e5 85 8', 'e5 85 8', ...])."""
    nk = norm_key(raw)
    if not nk:
        return []
    out: list[str] = []

    def _add(val: str) -> None:
        if val and val not in out:
            out.append(val)
        z = _strip_leading_zeros(val)
        if z and z not in out:
            out.append(z)

    _add(nk)
    for pref in ("tru ", "cot ", "vt ", "vi tri "):
        if nk.startswith(pref):
            rest = nk[len(pref):].strip()
            if rest:
                _add(rest)

    if strip_slash_prefixes:
        if "/" in str(raw):
            parts = [p.strip() for p in str(raw).split("/") if p.strip()]
            for i in range(1, len(parts)):
                sub_nk = norm_key("/".join(parts[i:]))
                if len(sub_nk) >= 2:
                    _add(sub_nk)
        toks = nk.split()
        if len(toks) >= 2 and toks[0].isdigit():
            _add(" ".join(toks[1:]))
    return out


def _find_tap_pole(
    ln: dict[str, Any],
    anchor_pole: dict[str, Any],
    own_pole_ids: set[str],
    by_feeder: dict[str, list[dict[str, Any]]],
    poles_by_feeder_variant: dict[str, dict[str, list[dict[str, Any]]]],
    poles_by_variant_global: dict[str, list[dict[str, Any]]],
) -> tuple[dict[str, Any] | None, str]:
    """Locate the parent trunk tap-off pole for a 1-pole lateral or child multi-pole branch."""
    lid_norm = norm_key(ln.get("pmis_id") or ln.get("name"))
    sid_norm = norm_key(ln.get("search_id") or "")
    parent_keys: list[str] = []
    for raw_pk in (ln.get("join_key"), ln.get("parent_search_id")):
        pk = norm_key(raw_pk or "")
        if pk and pk not in (lid_norm, sid_norm) and pk not in parent_keys:
            parent_keys.append(pk)

    raw_hints = ln.get("line_from_candidates") or ([ln.get("line_from")] if ln.get("line_from") else [])
    tap_hints: list[str] = []
    for h in raw_hints:
        hs = str(h or "").strip()
        if hs and hs not in tap_hints:
            tap_hints.append(hs)

    ax, ay = float(anchor_pole["lon"]), float(anchor_pole["lat"])

    def _pick_nearest(pool: list[dict[str, Any]], max_m: float) -> dict[str, Any] | None:
        best_p = None
        best_d = max_m
        for p in pool:
            pid = str(p.get("pmis_id", ""))
            if pid in own_pole_ids:
                continue
            d = haversine_m(ax, ay, float(p["lon"]), float(p["lat"]))
            if 0.05 <= d <= best_d:
                best_d = d
                best_p = p
        return best_p

    # Priority 1: Exact/normalized tap-off pole name scoped within parent feeder
    if parent_keys and tap_hints:
        for hint in tap_hints:
            for var in _pole_name_variants(hint, strip_slash_prefixes=True):
                for pk in parent_keys:
                    hit = _pick_nearest(poles_by_feeder_variant.get(pk, {}).get(var, []), 2500.0)
                    if hit is not None:
                        return hit, "TAP_NAME_PARENT"

    # Priority 2: Exact/normalized tap-off pole name anywhere (handles cross-branch cascades)
    if tap_hints:
        for hint in tap_hints:
            for var in _pole_name_variants(hint, strip_slash_prefixes=True):
                hit = _pick_nearest(poles_by_variant_global.get(var, []), 2500.0)
                if hit is not None:
                    return hit, "TAP_NAME_GLOBAL"

    # Priority 3: Nearest pole on parent feeder (e.g. generic Trạm cấp điện like 'Trạm 110kV Đà Lạt 1')
    if parent_keys:
        parent_pool: list[dict[str, Any]] = []
        seen_pids: set[str] = set()
        for pk in parent_keys:
            for p in by_feeder.get(pk, []):
                pid = str(p.get("pmis_id", ""))
                if pid not in seen_pids:
                    seen_pids.add(pid)
                    parent_pool.append(p)
        hit = _pick_nearest(parent_pool, 1500.0)
        if hit is not None:
            return hit, "TAP_NEAREST_PARENT"

    return None, ""


def build_tree_ordered_polylines(
    line_records: list[dict[str, Any]],
    pole_records: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Synthesize ordered Polyline Z from poles using STTPMIS/nearest-chain + parent tap-off connection."""
    valid_poles = [p for p in pole_records if p.get("lon") is not None and p.get("lat") is not None]
    by_feeder: dict[str, list[dict[str, Any]]] = defaultdict(list)
    poles_by_variant_global: dict[str, list[dict[str, Any]]] = defaultdict(list)
    poles_by_feeder_variant: dict[str, dict[str, list[dict[str, Any]]]] = defaultdict(lambda: defaultdict(list))

    for p in valid_poles:
        keys = {
            norm_key(p.get("feeder") or ""),
            norm_key(p.get("line_id") or ""),
            norm_key(p.get("join_key") or ""),
            norm_key(p.get("parent_search_id") or ""),
        }
        p_vars: set[str] = set()
        for nm_fld in ("name", "pmis_id", "pole_number", "search_id"):
            val = p.get(nm_fld)
            if val:
                for v in _pole_name_variants(str(val), strip_slash_prefixes=False):
                    p_vars.add(v)
        for v in p_vars:
            poles_by_variant_global[v].append(p)
        for k in keys:
            if k:
                by_feeder[k].append(p)
                for v in p_vars:
                    poles_by_feeder_variant[k][v].append(p)

    resolved: list[dict[str, Any]] = []
    unresolved: list[dict[str, Any]] = []

    for ln in line_records:
        if ln.get("coords_wgs84") and len(ln["coords_wgs84"]) >= 2:
            resolved.append(ln)
            continue

        lid_norm = norm_key(ln.get("pmis_id") or ln.get("name"))
        sid_norm = norm_key(ln.get("search_id") or "")
        candidates_map: dict[str, dict[str, Any]] = {}
        for key_look in (lid_norm, sid_norm):
            if key_look:
                for p in by_feeder.get(key_look, []):
                    candidates_map[str(p.get("pmis_id"))] = p
        candidates = list(candidates_map.values())

        if not candidates and lid_norm:
            candidates = [
                p for p in valid_poles
                if lid_norm in norm_key(p.get("name", "")) or lid_norm in norm_key(p.get("pmis_id", ""))
            ]
        if not candidates and len(line_records) == 1 and len(valid_poles) >= 2:
            candidates = list(valid_poles)

        if not candidates:
            unresolved.append(ln)
            continue

        own_ids = {str(p.get("pmis_id", "")) for p in candidates}
        tap_connected = False
        tap_method = ""
        tap_pole_id = ""

        if len(candidates) == 1:
            tap_pole, tap_method = _find_tap_pole(
                ln, candidates[0], own_ids, by_feeder, poles_by_feeder_variant, poles_by_variant_global
            )
            if tap_pole is None:
                unresolved.append(ln)
                continue
            ordered = [tap_pole, candidates[0]]
            tap_connected = True
            tap_pole_id = str(tap_pole.get("pmis_id", ""))
        else:
            sort_vals = [
                str(p["sort_key"]).strip()
                for p in candidates
                if p.get("sort_key") is not None and str(p.get("sort_key")).strip() != ""
            ]
            # Use explicit STTPMIS ordering ONLY when every pole has a non-empty, unique STT
            if len(sort_vals) == len(candidates) and len(set(sort_vals)) == len(candidates):
                try:
                    ordered = sorted(
                        candidates,
                        key=lambda p: (float(str(p["sort_key"]).strip()), _natural_key(str(p.get("pmis_id", "")))),
                    )
                except ValueError:
                    ordered = sorted(candidates, key=lambda p: _natural_key(str(p.get("sort_key", ""))))
            else:
                ordered = _nearest_neighbor_chain(candidates, start_hint=str(ln.get("line_from") or ""))

            # Connect multi-pole child branch to its parent feeder tap-off pole when available
            parent_has_poles = any(
                k and k not in (lid_norm, sid_norm) and k in by_feeder
                for k in (norm_key(ln.get("join_key") or ""), norm_key(ln.get("parent_search_id") or ""))
            )
            if parent_has_poles:
                tap_pole, tap_method = _find_tap_pole(
                    ln, ordered[0], own_ids, by_feeder, poles_by_feeder_variant, poles_by_variant_global
                )
                if tap_pole is None:
                    tap_pole, tap_method = _find_tap_pole(
                        ln, ordered[-1], own_ids, by_feeder, poles_by_feeder_variant, poles_by_variant_global
                    )
                if tap_pole is not None:
                    tx, ty = float(tap_pole["lon"]), float(tap_pole["lat"])
                    d_start = haversine_m(tx, ty, float(ordered[0]["lon"]), float(ordered[0]["lat"]))
                    d_end = haversine_m(tx, ty, float(ordered[-1]["lon"]), float(ordered[-1]["lat"]))
                    if d_end < d_start * 0.5:
                        ordered = list(reversed(ordered))
                        d_start = d_end
                    if 0.05 <= d_start <= 2000.0:
                        ordered = [tap_pole] + ordered
                        tap_connected = True
                        tap_pole_id = str(tap_pole.get("pmis_id", ""))

        deduped: list[tuple[float, float]] = []
        for p in ordered:
            pt = (float(p["lon"]), float(p["lat"]))
            if not deduped or (abs(pt[0] - deduped[-1][0]) > 1e-9 or abs(pt[1] - deduped[-1][1]) > 1e-9):
                deduped.append(pt)
        if len(deduped) < 2:
            unresolved.append(ln)
            continue

        geom_len_m = round(
            sum(haversine_m(deduped[i][0], deduped[i][1], deduped[i + 1][0], deduped[i + 1][1]) for i in range(len(deduped) - 1)),
            1,
        )
        ref_len = ln.get("attrs", {}).get("LINE_LENGTH_M")
        jump_line = False
        if isinstance(ref_len, (int, float)) and ref_len > 0 and geom_len_m > ref_len * 3.5 and geom_len_m > 500:
            jump_line = True

        lcopy = dict(ln)
        lcopy["coords_wgs84"] = deduped
        lcopy["ordered_pole_ids"] = [str(p.get("pmis_id", "")) for p in ordered]
        lcopy["geom_length_m"] = geom_len_m
        lcopy["jump_line"] = jump_line
        lcopy["tap_connected"] = tap_connected
        lcopy["tap_method"] = tap_method
        lcopy["tap_pole_id"] = tap_pole_id
        resolved.append(lcopy)

    return resolved, unresolved


def _point_to_segment_projection(
    px: float, py: float, ax: float, ay: float, bx: float, by: float
) -> tuple[float, float, float, float]:
    dx, dy = bx - ax, by - ay
    denom = dx * dx + dy * dy
    if denom <= 1e-12:
        return ax, ay, 0.0, math.hypot(px - ax, py - ay)
    t = max(0.0, min(1.0, ((px - ax) * dx + (py - ay) * dy) / denom))
    qx, qy = ax + t * dx, ay + t * dy
    return qx, qy, t, math.hypot(px - qx, py - qy)


def controlled_snap_and_split(
    projected_points: list[dict[str, Any]],
    projected_lines: list[dict[str, Any]],
    tolerance_m: float = 0.50,
    split_inline: bool = True,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    snap_warnings: list[dict[str, Any]] = []
    snap_rejections: list[dict[str, Any]] = []
    out_lines: list[dict[str, Any]] = [dict(ln, coords_xy=list(ln["coords_xy"])) for ln in projected_lines]
    out_points: list[dict[str, Any]] = [dict(pt) for pt in projected_points]
    splits_by_line: dict[int, list[tuple[int, float, float, float, str]]] = defaultdict(list)

    for pt in out_points:
        if pt.get("x") is None or pt.get("y") is None:
            continue
        is_device = pt.get("target_class") == "ElectricDevice"
        is_inline = is_device and str(pt.get("terminal_config", "")).upper() == "CBD"
        if not is_device:
            continue
        px, py = float(pt["x"]), float(pt["y"])
        best = None
        for li, ln in enumerate(out_lines):
            coords = ln["coords_xy"]
            for si in range(len(coords) - 1):
                ax, ay = coords[si]
                bx, by = coords[si + 1]
                qx, qy, t, dist = _point_to_segment_projection(px, py, ax, ay, bx, by)
                if best is None or dist < best[0]:
                    best = (dist, li, si, t, qx, qy)
        if best is None:
            continue
        dist, li, si, t, qx, qy = best
        if dist <= 0.01:
            if split_inline and is_inline and 0.01 < t < 0.99:
                splits_by_line[li].append((si, t, qx, qy, str(pt.get("pmis_id", ""))))
        elif dist <= tolerance_m:
            pt["x"], pt["y"] = qx, qy
            pt["snapped_m"] = round(dist, 3)
            snap_warnings.append(
                {
                    "code": "WARN-SNAP-02",
                    "pmis_id": pt.get("pmis_id", ""),
                    "gap_m": round(dist, 3),
                    "detail": f"Tự bắt dính thiết bị {pt.get('pmis_id', '')} lệch {dist:.2f}m (≤ {tolerance_m:.2f}m).",
                }
            )
            if split_inline and is_inline and 0.01 < t < 0.99:
                splits_by_line[li].append((si, t, qx, qy, str(pt.get("pmis_id", ""))))
        elif is_inline:
            snap_rejections.append(
                {
                    "code": "ERR-GEO-01",
                    "pmis_id": pt.get("pmis_id", ""),
                    "gap_m": round(dist, 2),
                    "detail": f"Thiết bị đóng cắt {pt.get('pmis_id', '')} lệch dây {dist:.2f}m (> {tolerance_m:.2f}m) — không kéo méo tuyến.",
                }
            )

    final_lines: list[dict[str, Any]] = []
    for li, ln in enumerate(out_lines):
        cuts = splits_by_line.get(li)
        if not cuts:
            final_lines.append(ln)
            continue
        cuts_sorted = sorted(cuts, key=lambda c: (c[0], c[1]))
        coords = ln["coords_xy"]
        segments: list[list[tuple[float, float]]] = []
        cur_seg: list[tuple[float, float]] = [coords[0]]
        cut_ptr = 0
        for si in range(len(coords) - 1):
            while cut_ptr < len(cuts_sorted) and cuts_sorted[cut_ptr][0] == si:
                _, _, qx, qy, _ = cuts_sorted[cut_ptr]
                cur_seg.append((qx, qy))
                if len(cur_seg) >= 2:
                    segments.append(cur_seg)
                cur_seg = [(qx, qy)]
                cut_ptr += 1
            cur_seg.append(coords[si + 1])
        if len(cur_seg) >= 2:
            segments.append(cur_seg)

        for part_idx, seg_coords in enumerate(segments, 1):
            part = dict(ln)
            part["coords_xy"] = seg_coords
            part["split_part"] = part_idx
            if len(segments) > 1:
                part["pmis_id"] = f"{ln.get('pmis_id', '')}_P{part_idx}"
                part["parent_pmis_id"] = ln.get("pmis_id", "")
            final_lines.append(part)

    return out_points, final_lines, snap_warnings, snap_rejections


def apply_anti_stacking_offset(
    projected_points: list[dict[str, Any]],
    radius_m: float = 0.85,
    mode: str = "RADIAL_OFFSET",
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], int]:
    """Resolve stacked UN points sharing identical (X, Y) via deterministic radial offset + connectivity links.

    Returns (updated_points, offset_links, offset_count).
    """
    if (mode or "NONE").upper() != "RADIAL_OFFSET" or radius_m <= 0:
        return [dict(pt) for pt in projected_points], [], 0

    out_points = [dict(pt) for pt in projected_points]
    buckets: dict[tuple[float, float], list[int]] = defaultdict(list)
    for idx, pt in enumerate(out_points):
        if pt.get("x") is None or pt.get("y") is None:
            continue
        cell = (round(float(pt["x"]), 2), round(float(pt["y"]), 2))
        buckets[cell].append(idx)

    offset_links: list[dict[str, Any]] = []
    offset_count = 0

    for _, indices in buckets.items():
        if len(indices) < 2:
            continue
        # Keep StructureJunction anchored at (x0, y0)
        non_pole = [i for i in indices if out_points[i].get("target_class") != "StructureJunction"]
        if len(non_pole) < 2:
            continue

        # Keep at most 1 inline CBD device (or internal _BUS junction) at (x0, y0) so line vertices stay coincident!
        anchor_idx = next(
            (i for i in non_pole if str(out_points[i].get("terminal_config", "")).upper() == "CBD"),
            None,
        )
        if anchor_idx is None:
            anchor_idx = next((i for i in non_pole if out_points[i].get("is_split_child")), None)
        if anchor_idx is None:
            anchor_idx = non_pole[0]

        anchor_pt = out_points[anchor_idx]
        x0, y0 = float(anchor_pt["x"]), float(anchor_pt["y"])
        anchor_id = str(anchor_pt.get("pmis_id", ""))
        movers = [i for i in non_pole if i != anchor_idx]
        m = len(movers)
        for k, mi in enumerate(movers):
            angle = (2.0 * math.pi * k) / max(1, m)
            nx = x0 + radius_m * math.cos(angle)
            ny = y0 + radius_m * math.sin(angle)
            mp = out_points[mi]
            mp["x"] = nx
            mp["y"] = ny
            mp["offset_m"] = round(radius_m, 3)
            mp["anchor_xy"] = (x0, y0)
            mp["anchor_junction_id"] = anchor_id
            offset_links.append({
                "pmis_id": str(mp.get("pmis_id", "")),
                "anchor_id": anchor_id,
                "from_xy": (x0, y0),
                "to_xy": (nx, ny),
            })
            offset_count += 1

    return out_points, offset_links, offset_count


def _lookup_terminal_ids(tc_name: str, terminal_configs: list[dict[str, Any]] | None) -> tuple[int, int]:
    """Return (upstream_id, downstream_id) integer pair for a terminal configuration."""
    if terminal_configs and tc_name:
        tn = norm_key(tc_name)
        for tc in terminal_configs:
            if norm_key(tc.get("name", "")) == tn or tn in norm_key(tc.get("name", "")):
                return (int(tc.get("upstream_id", 1)), int(tc.get("downstream_id", 2)))
    return (1, 2)


def assign_line_endpoint_terminals(
    projected_lines: list[dict[str, Any]],
    projected_points: list[dict[str, Any]],
    terminal_configs: list[dict[str, Any]] | None = None,
    snap_eps_m: float = 0.08,
) -> tuple[list[dict[str, Any]], int]:
    """Assign integer FROMDEVICETERMINAL / TODEVICETERMINAL IDs to ElectricLine endpoints touching multi-terminal devices."""
    devices = [
        pt for pt in projected_points
        if pt.get("target_class") == "ElectricDevice"
        and pt.get("x") is not None and pt.get("y") is not None
        and str(pt.get("terminal_config", "")).strip() != ""
    ]
    if not devices:
        return projected_lines, 0

    assigned = 0
    out_lines: list[dict[str, Any]] = []
    for ln in projected_lines:
        lc = dict(ln)
        coords = lc.get("coords_xy") or []
        if len(coords) >= 2:
            volt_raw = str(lc.get("attrs", {}).get("NOMINALVOLTAGE", "") or "") + " " + str(lc.get("source_sheet", "") or "")
            vn = norm_key(volt_raw)
            is_lv = any(tok in vn for tok in ("0 4", "400v", "ha the", "0 22", "lv"))
            sx, sy = coords[0]
            ex, ey = coords[-1]
            for d in devices:
                dx, dy = float(d["x"]), float(d["y"])
                tc = str(d.get("terminal_config", "")).upper()
                up_id, down_id = _lookup_terminal_ids(tc, terminal_configs)
                # Start vertex touching device (device -> line)
                if math.hypot(sx - dx, sy - dy) <= snap_eps_m:
                    if "XFR" in tc or "MBA" in tc:
                        lc["from_terminal_id"] = down_id if is_lv else up_id
                    else:
                        lc["from_terminal_id"] = down_id  # CBD load side leaving switch
                    assigned += 1
                # End vertex touching device (line -> device)
                if math.hypot(ex - dx, ey - dy) <= snap_eps_m:
                    if "XFR" in tc or "MBA" in tc:
                        lc["to_terminal_id"] = down_id if is_lv else up_id
                    else:
                        lc["to_terminal_id"] = up_id  # CBD source side entering switch
                    assigned += 1
        out_lines.append(lc)
    return out_lines, assigned


def get_projection_helper(arcpy_mod: Any, target_sr: Any):
    sr_4326 = arcpy_mod.SpatialReference(4326)
    transforms = []
    try:
        transforms = arcpy_mod.ListTransformations(sr_4326, target_sr) or []
    except Exception:
        transforms = []
    datum_tx = transforms[0] if transforms else ""

    def project_xy(lon: float, lat: float) -> tuple[float, float]:
        pt_geom = arcpy_mod.PointGeometry(arcpy_mod.Point(float(lon), float(lat)), sr_4326)
        proj = pt_geom.projectAs(target_sr, datum_tx) if datum_tx else pt_geom.projectAs(target_sr)
        return (float(proj.firstPoint.X), float(proj.firstPoint.Y))

    def project_back_4326(x: float, y: float) -> tuple[float, float]:
        rev_tx = ""
        try:
            rev = arcpy_mod.ListTransformations(target_sr, sr_4326) or []
            rev_tx = rev[0] if rev else ""
        except Exception:
            pass
        pg = arcpy_mod.PointGeometry(arcpy_mod.Point(float(x), float(y)), target_sr)
        p4 = pg.projectAs(sr_4326, rev_tx) if rev_tx else pg.projectAs(sr_4326)
        return (float(p4.firstPoint.X), float(p4.firstPoint.Y))

    return project_xy, project_back_4326, datum_tx
