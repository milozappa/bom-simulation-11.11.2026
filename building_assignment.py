"""
Building assignment layer — Production_group → building only.

NO FALLBACKS. Every BOM row must resolve to a declared building, or
the caller gets an exception. If you see a KeyError below, it means
your BOM contains a Production_group that isn't declared in
building_assignment.json's product_group_to_building map. Add the
missing group to the map, then re-run.
"""

import json
import os
from datetime import datetime

import numpy as np
import pandas as pd

BUILDING_ASSIGNMENT_FILENAME = "building_assignment.json"


class BuildingAssignmentError(Exception):
    """Raised when a BOM row cannot be resolved to a declared building."""


def _path():
    v = None
    try:
        import streamlit as st
        _raw = st.session_state.get("_active_zone_version")
        # Only accept a plain string — reject Streamlit's session-state
        # proxy object, which is truthy but not a real version name.
        if isinstance(_raw, str) and _raw.strip():
            v = _raw.strip()
    except Exception:
        pass
    if v:
        folder = os.path.join("sessions", v)
        os.makedirs(folder, exist_ok=True)
        return os.path.join(folder, BUILDING_ASSIGNMENT_FILENAME)
    return BUILDING_ASSIGNMENT_FILENAME
def load():
    path = _path()
    if not os.path.exists(path):
        raise BuildingAssignmentError(
            f"building_assignment.json not found at {os.path.abspath(path)}. "
            f"Create it with at least the 'buildings' and "
            f"'product_group_to_building' keys. "
            f"(No fallback: the versioned path is authoritative.)"
        )
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception as e:
        raise BuildingAssignmentError(
            f"Could not read {path}: {type(e).__name__}: {e}"
        )
    

    # Structural validation — no silent defaults.
    if (
        "buildings" not in data
        or not isinstance(data["buildings"], list)
        or not data["buildings"]
    ):
        raise BuildingAssignmentError(f"{path}: 'buildings' must be a non-empty list.")
    for b in data["buildings"]:
        if not isinstance(b, dict) or "id" not in b or "name" not in b:
            raise BuildingAssignmentError(
                f"{path}: every buildings entry needs 'id' and 'name'. "
                f"Bad entry: {b!r}"
            )

    if "product_group_to_building" not in data or not isinstance(
        data["product_group_to_building"], dict
    ):
        raise BuildingAssignmentError(
            f"{path}: 'product_group_to_building' must be a dict."
        )

    # Every value must be a declared building id.
    declared_ids = {b["id"] for b in data["buildings"]}
    bad_targets = {
        k: v
        for k, v in data["product_group_to_building"].items()
        if v not in declared_ids
    }
    if bad_targets:
        raise BuildingAssignmentError(
            f"{path}: these Production_groups are mapped to undeclared "
            f"building ids: {bad_targets}. "
            f"Declared ids: {sorted(declared_ids)}"
        )
    # Optional: tt_repacking_to_building. If present, must be a dict
    # whose every value is a declared building id. null is a schema
    # violation, not a silent default — fail loudly.
    _tr_map = data.get("tt_repacking_to_building", {})
    if _tr_map is None:
        raise BuildingAssignmentError(
            f"{path}: 'tt_repacking_to_building' is null. "
            f"Either remove the key entirely, or set it to a dict "
            f"(use {{}} for no overrides)."
        )
    if not isinstance(_tr_map, dict):
        raise BuildingAssignmentError(
            f"{path}: 'tt_repacking_to_building' must be a dict (or omitted)."
        )
    _bad_tr = {k: v for k, v in _tr_map.items() if v not in declared_ids}
    if _bad_tr:
        raise BuildingAssignmentError(
            f"{path}: these TT_repacking values are mapped to undeclared "
            f"building ids: {_bad_tr}. Declared ids: {sorted(declared_ids)}"
        )
        
    return data


def save(assignment_map):
    assignment_map.setdefault("_meta", {})
    assignment_map["_meta"]["updated"] = datetime.now().isoformat()
    try:
        with open(_path(), "w", encoding="utf-8") as f:
            json.dump(assignment_map, f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False


def resolve_building(row, assignment_map):
    """
    Resolve one BOM row → building id. Production_group only.

    Raises BuildingAssignmentError if:
      * Production_group is missing / blank / NaN
      * Production_group is not in the map
    """
    pg = row.get("Production_group", None)

    if pg is None:
        raise BuildingAssignmentError(
            f"Row has no 'Production_group' at all. "
            f"Part_nr = {row.get('Part_nr', '?')!r}. "
            f"Every BOM row must carry a Production_group."
        )

    pg_str = str(pg).strip()
    if not pg_str or pg_str.lower() in ("nan", "none", "null"):
        raise BuildingAssignmentError(
            f"Row has a blank Production_group. "
            f"Part_nr = {row.get('Part_nr', '?')!r}. "
            f"Fill it in the BOM&Inbound sheet."
        )

    pg_map = assignment_map.get("product_group_to_building", {})
    if pg_str not in pg_map:
        raise BuildingAssignmentError(
            f"Production_group {pg_str!r} is not declared in "
            f"product_group_to_building. Declared groups: "
            f"{sorted(pg_map.keys())}. Add an entry for {pg_str!r}."
        )

    return pg_map[pg_str]


def building_masks(bom_df, assignment_map):
    """
    Return {building_id: np.ndarray[bool]}.

    If bom_df lacks a 'Production_group' column, look it up from
    session_state['bom_inbound'] by Part_nr. Callers that pass a
    filtered / column-subset frame (BOM Overview, Inbound Logistics,
    scenario runners) therefore still get the correct masks.

    NO FALLBACKS:
      * blank / NaN Production_group   → raise
      * Production_group not in map    → raise
      * Part_nr not in canonical frame → raise
    """
    if bom_df is None or bom_df.empty:
        return {}

    df = bom_df

    # ---- Ensure Production_group is present ----------------------
    if "Production_group" not in df.columns:
        import streamlit as _st

        _canonical = _st.session_state.get("bom_inbound")
        if (
            _canonical is None
            or _canonical.empty
            or "Production_group" not in _canonical.columns
        ):
            raise BuildingAssignmentError(
                "Caller frame has no 'Production_group' column, and "
                "session_state['bom_inbound'] doesn't either. "
                "Add 'Production_group' to BOM&Inbound and rebuild the DB."
            )
        if "Part_nr" not in df.columns:
            raise BuildingAssignmentError(
                "Caller frame has neither 'Production_group' nor "
                "'Part_nr'. Cannot resolve a building for these rows."
            )
        _pg_lookup = (
            _canonical[["Part_nr", "Production_group"]]
            .drop_duplicates("Part_nr", keep="first")
            .set_index("Part_nr")["Production_group"]
        )
        df = df.copy()
        df["Production_group"] = df["Part_nr"].astype(str).str.strip().map(_pg_lookup)

    n = len(df)
    building_ids = [b["id"] for b in assignment_map["buildings"]]
    pg_map = assignment_map.get("product_group_to_building", {})

    pg_values = df["Production_group"].astype(str).str.strip().values
    
    # ---- Optional TT_repacking override -------------------------
    _tr_map = assignment_map.get("tt_repacking_to_building", {}) or {}
    _tr_resolved = None
    if _tr_map and "TT_repacking" in df.columns:
        _tr_raw = df["TT_repacking"].astype(str).str.strip()
        _tr_lower_map = {str(k).strip().lower(): v for k, v in _tr_map.items()}
        _tr_resolved = _tr_raw.str.lower().map(_tr_lower_map)

    # ---- Detect blanks / unmapped groups -------------------------
    unmapped = {}
    blanks = 0
    blank_parts = []
    for i in range(n):
        v = pg_values[i]
        if not isinstance(v, str) or not v or v.lower() in ("nan", "none", "null"):
            blanks += 1
            if len(blank_parts) < 5 and "Part_nr" in df.columns:
                blank_parts.append(str(df.iloc[i].get("Part_nr", "?")))
            continue
        if v not in pg_map:
            unmapped.setdefault(v, 0)
            unmapped[v] += 1

    if blanks:
        _parts_msg = (
            f" Example Part_nr: {', '.join(blank_parts)}." if blank_parts else ""
        )
        raise BuildingAssignmentError(
            f"{blanks} row(s) have a blank or missing Production_group — "
            f"their Part_nr is not in session_state['bom_inbound'], "
            f"or the Excel value is empty.{_parts_msg}"
        )
    if unmapped:
        lines = "\n".join(
            f"  - {g!r}: {count} row(s)" for g, count in sorted(unmapped.items())
        )
        raise BuildingAssignmentError(
            f"{len(unmapped)} Production_group(s) not declared in "
            f"product_group_to_building:\n{lines}\n\n"
            f"Add them to building_assignment.json:\n"
            f'  "product_group_to_building": {{\n'
            + "".join(f'    {g!r}: "main",\n' for g in sorted(unmapped.keys()))
            + "  }"
        )

    # ---- Build masks positionally --------------------------------
    resolved = np.empty(n, dtype=object)
    _tr_vals = _tr_resolved.values if _tr_resolved is not None else None
    for i in range(n):
        _tr_val = None
        if _tr_vals is not None:
            _v = _tr_vals[i]
            if _v is not None and not (isinstance(_v, float) and pd.isna(_v)):
                _tr_val = _v
        resolved[i] = _tr_val if _tr_val else pg_map[pg_values[i]]

    return {
        bid: np.array([x == bid for x in resolved], dtype=bool)
        for bid in building_ids
    }