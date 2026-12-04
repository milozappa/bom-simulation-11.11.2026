"""
scenario_runner_v2.py
Single source of truth for scenario computation and rendering.

Entry point:  render_page(compute_zero_fn, compute_base_fn, other_logistics_df)
"""

from __future__ import annotations

import inspect
import json
import os
import sys
from datetime import datetime

import pandas as pd
import streamlit as st

SCENARIO_SAVES_DIR = "scenario_saves"
# Zone row labels that are flat floor storage — area only, no racks,
# no rack-based bins. Preserved across every scenario.
_FLAT_ZONE_LABELS = {"groma"}


# ---------------------------------------------------------------------------
# Rack catalogue hand-off
# ---------------------------------------------------------------------------
def _ensure_rack_catalogue(other_logistics_df=None):
    """
    Guarantee `st.session_state["other_logistics"]` and
    `st.session_state["other_logistics_data"]` are populated.

    Priority:
      1. `other_logistics_df` argument passed by the caller
      2. `st.session_state["other_logistics"]`
      3. `st.session_state["other_logistics_data"]`

    Returns the DataFrame actually in play (possibly empty).
    """
    _ol = other_logistics_df

    if _ol is None or (isinstance(_ol, pd.DataFrame) and _ol.empty):
        _ol = st.session_state.get("other_logistics")
    if _ol is None or (isinstance(_ol, pd.DataFrame) and _ol.empty):
        _ol = st.session_state.get("other_logistics_data")

    if isinstance(_ol, pd.DataFrame) and not _ol.empty:
        st.session_state["other_logistics"] = _ol
        st.session_state["other_logistics_data"] = _ol
        return _ol

    if not st.session_state.get("_rack_catalogue_warned", False):
        st.warning(
            "\u26a0\ufe0f Rack catalogue (`other_logistics`) is empty. "
            "Results will use the default 0.96 m\u00b2 rack footprint "
            "and 1 bin per rack. Check that `other_logistics_data` "
            "is populated in the SQLite DB."
        )
        st.session_state["_rack_catalogue_warned"] = True

    return pd.DataFrame()


# ---------------------------------------------------------------------------
# Scenario catalog
# ---------------------------------------------------------------------------
SCENARIOS = [
    ("S0", "Scenario 0", "s0", {}),
    ("Base", "Base", "base", {}),
    ("IB_Baseline", "Inbound Baseline (snapshot)", "inbound_baseline", {}),
    ("B10", "B +10 %", "base", {"volume_mult": 1.10}),
    ("Base_01234", "Base - scenario_01234", "saved_json", {"name": "scenario_01234"}),
    ("B15", "B +15 %", "base", {"volume_mult": 1.15}),
    ("B20", "B +20 %", "base", {"volume_mult": 1.20}),
    (
        "D_ax",
        "D Ax to Rad",
        "base",
        {"ifao_delta": {"IFAO1502": -500, "IFAO1509": +500}},
    ),
    (
        "D_rad",
        "D Rad to Ax",
        "base",
        {"ifao_delta": {"IFAO1509": -500, "IFAO1502": +500}},
    ),
    (
        "G",
        "G dwell 15/5",
        "base",
        {"slow_share_pct": 15, "slow_dwell_days": 5, "normal_dwell_days": 0},
    ),
    (
        "J",
        "J SS 2/3/5",
        "base",
        {"safety_stock_days_a": 2, "safety_stock_days_b": 3, "safety_stock_days_c": 5},
    ),
    (
        "K1",
        "K1 SS 10/10/10",
        "base",
        {
            "safety_stock_days_a": 10,
            "safety_stock_days_b": 10,
            "safety_stock_days_c": 10,
        },
    ),
    (
        "K2_75",
        "K2 SS 7.5/7.5/7.5",
        "base",
        {
            "safety_stock_days_a": 7.5,
            "safety_stock_days_b": 7.5,
            "safety_stock_days_c": 7.5,
        },
    ),
    ("L", "L shift 14 h", "base", {"shift_hours": 14}),
    ("Umzug", "Umzug IFAO15", "base", {"fg_filter_prefixes": ["IFAO15"]}),
    # Per-region safety-stock scenarios.
    # region_ss_multipliers scales only the buy-stream ss_days of parts
    # whose split-rule origin matches the key.
    (
        "S_region_1",
        "S region 1 (CN fix, US +50%)",
        "base",
        {"region_ss_multipliers": {"US": 1.5}},
    ),
    (
        "S_region_2",
        "S region 2 (US fix, CN -50%)",
        "base",
        {"region_ss_multipliers": {"CN": 0.5}},
    ),
    ("Best Base", "Best Base (reference)", "best_base", {}),
    (
        "S_region_3",
        "S region 3 — country-driven SS (DE/CN = 10 d, US = 5 d)",
        "base",
        {
            "region_ss_by_country": {
                "DE": 5,
                "EU": 5,
                "GERMANY": 5,
                "CN": 10,
                "CHINA": 10,
                "US": 5,
                "USA": 5,
                "UNITED STATES": 5,
            },
        },
    ),
]


# ---------------------------------------------------------------------------
# Loaders / helpers
# ---------------------------------------------------------------------------
def _load_best_base():
    """Load scenario_saves/best_base.json if present, else None."""
    path = os.path.join(SCENARIO_SAVES_DIR, "best_base.json")
    if not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8-sig") as f:
            d = json.load(f)
    except json.JSONDecodeError as e:
        st.error(f"\u274c `{path}` is not valid JSON: {e}. Fix or delete the file.")
        return None
    except Exception as e:
        st.error(f"\u274c Could not read `{path}`: {type(e).__name__}: {e}")
        return None

    if not isinstance(d, dict) or "required_zone_m2" not in d:
        st.error(f"\u274c `{path}` is missing the required `required_zone_m2` key.")
        return None

    return d


def _load_named_save(name):
    """
    Load scenario_saves/<name>.json (no extension). Returns dict or None.

    Uses utf-8-sig so a file saved with a UTF-8 BOM still parses.
    Reports malformed files clearly instead of silently returning None.
    """
    if not name:
        return None
    path = os.path.join(SCENARIO_SAVES_DIR, f"{name}.json")
    if not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8-sig") as f:
            d = json.load(f)
    except json.JSONDecodeError as e:
        st.error(f"\u274c `{path}` is not valid JSON: {e}")
        return None
    except Exception as e:
        st.error(f"\u274c Could not read `{path}`: {type(e).__name__}: {e}")
        return None
    return d if isinstance(d, dict) else None


def _load_inbound_baseline():
    """
    Load the Inbound-page baseline snapshot and reshape it into the
    payload the Scenario Runner understands.

    Search order:
      1. Projects/<active>/baseline_snapshot.json   (per-project)
      2. ./baseline_snapshot.json                    (cwd fallback)

    Returns a dict with:
      source                = "inbound_baseline"
      required_zone_m2      = {} (per-zone split is not in the snapshot)
      racks_needed          = sum of racks from inbound + outbound
      inbound_hu_day        = main + jtekt
      outbound_hu_day       = main out
      inbound_m2            = main + jtekt gross (or net × 1.4)
      outbound_m2           = main out gross (or net × 1.4)
      hu_on_hand_total      = main + jtekt + out
      in_bins_main / _jtekt = per-building bins
      buildings             = { main_in, jtekt_in, main_out } snapshots
      rack_details          = concatenated from both inbound buildings
      gates                 = {} (baseline_snapshot doesn't store them)
      timestamp             = the snapshot's original timestamp

    Returns None if the file is missing or unreadable.
    """
    import json as _json
    import os as _os

    # --- resolve candidate paths -------------------------------------
    candidates = []
    _proj = st.session_state.get("_active_project") or {}
    _folder = _proj.get("folder") if isinstance(_proj, dict) else None
    if _folder:
        candidates.append(_os.path.join(_folder, "baseline_snapshot.json"))
    candidates.append("baseline_snapshot.json")

    _path = next((p for p in candidates if _os.path.exists(p)), None)
    if _path is None:
        return None

    try:
        with open(_path, "r", encoding="utf-8-sig") as f:
            snap = _json.load(f)
    except Exception as e:
        st.error(f"\u274c Could not read `{_path}`: {type(e).__name__}: {e}")
        return None

    if not isinstance(snap, dict):
        return None

    _inb = snap.get("inbound") or {}
    _out = snap.get("outbound") or {}

    _main_in = _inb.get("main") or {}
    _jtekt_in = _inb.get("jtekt") or {}
    _main_out = _out.get("main") or {}

    def _f(d, key, default=0.0):
        try:
            v = d.get(key, default) if d else default
            return float(v or default)
        except (TypeError, ValueError):
            return default

    def _gross(d):
        """Gross if present, otherwise net × 1.4 (same fallback Designer uses)."""
        g = _f(d, "gross_warehouse_m2", 0.0)
        if g > 0:
            return g
        return _f(d, "net_storage_m2", 0.0) * 1.4

    def _bldg_snap(d, label):
        if not d:
            return None
        _abc = d.get("hu_by_abc") or {}
        return {
            "building": label,
            "racks": int(_f(d, "total_racks_needed", 0) or _f(d, "racks_needed", 0)),
            "total_bins": int(_f(d, "total_bins_capacity", 0)),
            "hu_day": _f(d, "total_hu_day", 0) or _f(d, "hu_per_day", 0),
            "hu_on_hand": _f(d, "total_hu_on_hand", 0) or _f(d, "hu_on_hand", 0),
            "hu_safety": _f(d, "total_safety_stock_hu", 0),
            "hu_cycle": _f(d, "total_cycle_stock_hu", 0),
            "hu_a": _f(_abc, "A", 0),
            "hu_b": _f(_abc, "B", 0),
            "hu_c": _f(_abc, "C", 0),
            "net_m2": _f(d, "net_storage_m2", 0),
            "rack_m2": _f(d, "rack_area_m2", 0),
            "aisle_m2": _f(d, "aisle_area_m2", 0),
            "gap_m2": _f(d, "gap_area_m2", 0),
            "fifo_m2": _f(d, "fifo_area_m2", 0),
            "supermarket_m2": _f(d, "supermarket_area_m2", 0),
            "buffer_m2": _f(d, "packaging_buffer_m2", 0),
            "occupied_m2": _f(d, "occupied_area_m2", 0),
            "walking_m2": _f(d, "walking_area_m2", 0),
            "office_m2": _f(d, "office_area_m2", 0),
            "gross_m2": _gross(d),
            "avg_m2_per_hu": _f(d, "avg_m2_per_hu", 0),
            "layers_per_rack": int(_f(d, "layers_per_rack", 0)),
            "bins_per_rack": int(_f(d, "bins_per_rack", 0)),
            "rack_type": str(d.get("rack_type", "") or ""),
            "rack_details": list(d.get("rack_details") or []),
        }

    _buildings = {
        "main_in": _bldg_snap(_main_in, "Main IN"),
        "jtekt_in": _bldg_snap(_jtekt_in, "JTEKT IN"),
        "main_out": _bldg_snap(_main_out, "Main OUT"),
    }
    _buildings = {k: v for k, v in _buildings.items() if v is not None}

    # --- flat aggregate fields the runner reads ----------------------
    _in_racks = int(
        (_buildings.get("main_in", {}).get("racks", 0) or 0)
        + (_buildings.get("jtekt_in", {}).get("racks", 0) or 0)
    )
    _out_racks = int(_buildings.get("main_out", {}).get("racks", 0) or 0)
    _racks_total = _in_racks + _out_racks

    _in_hu_day = (_buildings.get("main_in", {}).get("hu_day", 0) or 0) + (
        _buildings.get("jtekt_in", {}).get("hu_day", 0) or 0
    )
    _out_hu_day = _buildings.get("main_out", {}).get("hu_day", 0) or 0

    _in_m2 = (_buildings.get("main_in", {}).get("gross_m2", 0) or 0) + (
        _buildings.get("jtekt_in", {}).get("gross_m2", 0) or 0
    )
    _out_m2 = _buildings.get("main_out", {}).get("gross_m2", 0) or 0

    _hu_oh = sum(
        (_buildings.get(b, {}).get("hu_on_hand", 0) or 0)
        for b in ("main_in", "jtekt_in", "main_out")
    )

    _in_bins_main = int(_buildings.get("main_in", {}).get("total_bins", 0) or 0)
    _in_bins_jtekt = int(_buildings.get("jtekt_in", {}).get("total_bins", 0) or 0)

    # --- concatenated rack_details -----------------------------------
    _rd_all = []
    for _bk in ("main_in", "jtekt_in"):
        _b = _buildings.get(_bk) or {}
        _rd_all.extend(_b.get("rack_details") or [])

    return {
        "source": "inbound_baseline",
        "timestamp": snap.get("timestamp", ""),
        "required_zone_m2": {},  # not stored in the snapshot
        "racks_needed": _racks_total,
        "in_racks": _in_racks,
        "out_racks": _out_racks,
        "in_racks_main": int(_buildings.get("main_in", {}).get("racks", 0) or 0),
        "in_racks_jtekt": int(_buildings.get("jtekt_in", {}).get("racks", 0) or 0),
        "in_bins_main": _in_bins_main,
        "in_bins_jtekt": _in_bins_jtekt,
        "inbound_hu_day": _in_hu_day,
        "outbound_hu_day": _out_hu_day,
        "inbound_m2": _in_m2,
        "outbound_m2": _out_m2,
        "hu_on_hand_total": _hu_oh,
        "buildings": _buildings,
        "rack_details": _rd_all,
        # Baseline snapshot has no gate or transfer data → zeros so the
        # gate tiles show "—" / 0 deltas rather than crashing.
        "inbound_gates_main": 0,
        "inbound_gates_jtekt": 0,
        "transfer_gates": 0,
        "outbound_gates_main": 0,
        "transfer_trucks_day": 0,
    }


def _filter_kwargs(fn, kwargs):
    try:
        sig = inspect.signature(fn)
    except (TypeError, ValueError):
        return dict(kwargs)
    # If the function accepts **kwargs, pass everything through.
    if any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values()):
        return dict(kwargs)
    accepted = set(sig.parameters)
    return {k: v for k, v in kwargs.items() if k in accepted}


def run_one(sid, compute_zero_fn=None, compute_base_fn=None):
    row = next((r for r in SCENARIOS if r[0] == sid), None)
    if row is None:
        return None
    _sid, _label, kind, kwargs = row

    try:
        if kind == "best_base":
            payload = _load_best_base()
            if payload is None:
                return {
                    "error": "best_base.json not found in scenario_saves/",
                    "_scenario_label": sid,
                    "_scenario_kind": kind,
                }
        elif kind == "inbound_baseline":
            payload = _load_inbound_baseline()
            if payload is None:
                return {
                    "error": "baseline_snapshot.json not found or empty",
                    "_scenario_label": sid,
                    "_scenario_kind": kind,
                }
        elif kind == "saved_json":
            _name = str(kwargs.get("name", "")).strip()
            payload = _load_named_save(_name)
            if payload is None:
                return {
                    "error": f"saved scenario '{_name}' not found",
                    "_scenario_label": sid,
                    "_scenario_kind": kind,
                }

        else:
            fn = compute_zero_fn if kind == "s0" else compute_base_fn
            if fn is None:
                return {
                    "error": f"{kind} compute function not provided",
                    "_scenario_label": sid,
                    "_scenario_kind": kind,
                }
            payload = fn(**_filter_kwargs(fn, kwargs))
    except Exception as e:
        import traceback

        return {
            "error": f"{type(e).__name__}: {e}",
            "_traceback": traceback.format_exc(),
            "_scenario_label": sid,
            "_scenario_kind": kind,
        }

    if not isinstance(payload, dict) or "error" in payload:
        return payload

    payload["_scenario_label"] = sid
    payload["_scenario_kind"] = kind
    payload["_scenario_kwargs"] = dict(kwargs)
    payload["_scenario_ran_at"] = datetime.now().isoformat()
    return payload


def run_all(compute_zero_fn=None, compute_base_fn=None):
    return {
        row[0]: run_one(row[0], compute_zero_fn, compute_base_fn) for row in SCENARIOS
    }


def _path(name):
    os.makedirs(SCENARIO_SAVES_DIR, exist_ok=True)
    return os.path.join(SCENARIO_SAVES_DIR, f"{name}.json")


def save_one(sid, payload):
    if not isinstance(payload, dict) or "error" in payload:
        return None
    fn = f"scenario_{sid.lower()}"
    try:
        with open(_path(fn), "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2, ensure_ascii=False, default=str)
        return fn
    except Exception:
        return None


def save_all(results):
    ok, failed = 0, []
    for sid, payload in results.items():
        if save_one(sid, payload):
            ok += 1
        else:
            failed.append(sid)
    return ok, failed


# ---------------------------------------------------------------------------
# Zone → row label mapping
# ---------------------------------------------------------------------------
ZONE_ROW_MAP = [
    ("metal storage jtekt", lambda n, t: t.upper() == "STORAGE METALL"),
    ("lager jtekt", lambda n, t: t.upper() == "STORAGE JTEKT"),
    (
        "supermarket jtekt",
        lambda n, t: "JTEKT" in n.upper() and "SUPERMARKT" in t.upper(),
    ),
    ("groma", lambda n, t: t.upper() == "STORAGE GROMA"),
    ("from building 4", lambda n, t: t.upper() == "STORAGE COMING FROM JTEKT"),
    (
        "supermarket",
        lambda n, t: t.upper() == "STORAGE SUPERMARKT" and "JTEKT" not in n.upper(),
    ),
    (
        "storage",
        lambda n, t: t.upper()
        in (
            "STORAGE MAIN",
            "STORAGE INCOMING",
            "STORAGE OUTGOING",
        ),
    ),
    ("jtekt", lambda n, t: "JTEKT" in n.upper()),
    ("main", lambda n, t: True),
]


def _is_logistics(zone_type):
    main = sys.modules.get("__main__")
    if main and hasattr(main, "_is_logistics_zone_type"):
        return main._is_logistics_zone_type(zone_type)
    t = str(zone_type or "").strip().upper()
    return (
        t.startswith("STORAGE")
        or t.startswith("SUPERMARKT")
        or t
        in {
            "PACKAGING",
            "INCOMING",
            "SHIPPING",
            "OUTBOUND STORAGE",
            "OUTBOUND DISPATCH",
            "GROMA",
            "LOADING ZONES",
        }
    )


def _row_for_zone(zname, ztype):
    for lbl, matcher in ZONE_ROW_MAP:
        try:
            if matcher(zname, ztype):
                return lbl
        except Exception:
            continue
    return None


def _footprint_and_bins():
    # Cached: first successful lookup wins for the whole session.
    cached = st.session_state.get("_ref_footprint_cache")
    if cached:
        return tuple(cached)

    main = sys.modules.get("__main__")
    if not main or not hasattr(main, "_reference_rack_footprint"):
        return 0.96, 1

    store = st.session_state.get("inbound_requirements", {}) or {}
    try:
        ref = main._reference_rack_footprint(
            store.get("main")
        ) or main._reference_rack_footprint(store.get("jtekt"))
        if ref:
            val = (
                float(ref.get("footprint_m2", 0.96) or 0.96),
                int(ref.get("bins_per_rack", 1) or 1),
            )
            st.session_state["_ref_footprint_cache"] = val
            return val
    except Exception:
        pass
    return 0.96, 1


def _bins_from_rack_details(payload):
    """
    Sum (Racks Needed × Bins/Rack) across every rack_details row in the
    payload, per building. This is the physically correct bin count —
    each SKU group contributes its own per-LU bin count.

    Falls back to the aggregate `in_bins_main` / `in_bins_jtekt` fields
    when rack_details is absent.
    """
    if not payload:
        return {"main": 0, "jtekt": 0, "out": 0}

    out = {"main": 0, "jtekt": 0, "out": 0}

    def _num(d, k, default=0.0):
        try:
            return float(d.get(k, default) or default)
        except (TypeError, ValueError):
            return default

    buildings = payload.get("buildings") or {}

    for _bk, _out_key in (
        ("main_in", "main"),
        ("jtekt_in", "jtekt"),
        ("main_out", "out"),
    ):
        _b = buildings.get(_bk) or {}
        _rd = _b.get("rack_details") or []
        if _rd:
            _tot = 0.0
            for _e in _rd:
                _tot += _num(_e, "Racks Needed") * _num(_e, "Bins/Rack")
            out[_out_key] = int(round(_tot))
        else:
            out[_out_key] = int(_num(_b, "total_bins", 0))

    if out["main"] == 0 and out["jtekt"] == 0:
        out["main"] = int(_num(payload, "in_bins_main", 0))
        out["jtekt"] = int(_num(payload, "in_bins_jtekt", 0))

    return out


def _rows_from_payload(payload, zones):
    if not payload or "error" in payload:
        return {}
    fp, bpr = _footprint_and_bins()
    req = payload.get("required_zone_m2") or {}
    have_zones = bool(req)

    out = {
        lbl: {"area": 0.0, "required_m2": 0.0, "racks": 0, "bins": 0}
        for lbl, _ in ZONE_ROW_MAP
    }

    # Best Base: required_zone_m2 keys are row labels, not real zone names.
    if payload.get("source") == "best_base":
        _bb_req = payload.get("required_zone_m2") or {}
        _buildings = payload.get("buildings") or {}
        _total_bins_bb = int(
            (_buildings.get("main_in", {}).get("bins", 0) or 0)
            + (_buildings.get("jtekt_in", {}).get("bins", 0) or 0)
        )
        _tot_m2 = sum(float(v or 0) for v in _bb_req.values())
        for lbl, v in out.items():
            m2 = float(_bb_req.get(lbl, 0) or 0)
            v["area"] = m2
            v["required_m2"] = m2
            v["racks"] = int(round(m2 / fp)) if fp > 0 else 0
            v["bins"] = (
                int(round(_total_bins_bb * (m2 / _tot_m2))) if _tot_m2 > 0 else 0
            )
        return out

    # Area per group (zone footprint)
    for z in zones:
        zname = str(z.get("name", ""))
        ztype = str(z.get("type", ""))
        if not _is_logistics(ztype):
            continue
        row = _row_for_zone(zname, ztype)
        if row is None:
            continue
        try:
            zarea = float(z.get("length_m", 0) or 0) * float(z.get("width_m", 0) or 0)
        except (TypeError, ValueError):
            zarea = 0.0
        out[row]["area"] += zarea

    # Real bins total from rack_details (per-building sum)
    _bins_map = _bins_from_rack_details(payload)
    _bins_total = _bins_map["main"] + _bins_map["jtekt"]

    # --- Distribute PHYSICAL racks_needed across rows ---------------
    # The payload's `racks_needed` is the physical count produced by
    # calculate_warehouse_with_parameters(). Do NOT divide by footprint
    # here — that would produce a different (routing-derived) number
    # that can never reconcile with the Inbound summary tile.
    # Instead, split racks_needed proportionally to required_zone_m2
    # so that Σ(rows.racks) == payload["racks_needed"] exactly.
    _total_racks_phys = int(payload.get("racks_needed", 0) or 0)

    if have_zones:
        _sum_req = sum(float(req.get(_lbl, 0) or 0) for _lbl in out) or 1.0
        for _lbl in out:
            _req_m2 = float(req.get(_lbl, 0) or 0)
            out[_lbl]["required_m2"] = _req_m2
            _share = _req_m2 / _sum_req
            out[_lbl]["racks"] = int(round(_total_racks_phys * _share))
    else:
        # No routing data → fall back to distributing by physical area.
        _sum_area = sum(v["area"] for v in out.values()) or 1.0
        for _lbl, v in out.items():
            _share = v["area"] / _sum_area
            v["racks"] = int(round(_total_racks_phys * _share))
            v["required_m2"] = round(v["racks"] * fp, 1)

    # --- Zero out flat zones (Groma etc.) — no racks, no rack-bins ---
    # Flat zones keep their footprint (`area`) and routing requirement
    # (`required_m2`) but carry no physical racks or bins.
    for _lbl in _FLAT_ZONE_LABELS:
        if _lbl in out:
            out[_lbl]["racks"] = 0
            out[_lbl]["bins"] = 0

    # --- Distribute PHYSICAL bins across non-flat rows --------------
    # _bins_total came from _bins_from_rack_details(payload), which sums
    # Σ(racks × bins_per_rack) across every rack_details entry — i.e.
    # the exact same value as payload["in_bins_main"] + in_bins_jtekt,
    # which is the same value as the Inbound summary tile. Distribute
    # it proportionally to required_zone_m2 across the non-flat rows,
    # then reconcile any integer rounding drift onto the largest row.
    _non_flat_rows = [l for l in out if l not in _FLAT_ZONE_LABELS]
    if _non_flat_rows and _bins_total > 0 and have_zones:
        _nf_sum_req = sum(float(req.get(l, 0) or 0) for l in _non_flat_rows) or 1.0
        _bins_alloc = {}
        _bins_acc = 0
        for _lbl in _non_flat_rows:
            _share = float(req.get(_lbl, 0) or 0) / _nf_sum_req
            _b = int(round(_bins_total * _share))
            _bins_alloc[_lbl] = _b
            _bins_acc += _b
        # Reconcile rounding drift onto the largest-requirement row
        _drift = int(_bins_total) - _bins_acc
        if _drift != 0 and _non_flat_rows:
            _largest = max(
                _non_flat_rows,
                key=lambda l: float(req.get(l, 0) or 0),
            )
            _bins_alloc[_largest] = max(0, _bins_alloc[_largest] + _drift)
        for _lbl in _non_flat_rows:
            out[_lbl]["bins"] = _bins_alloc[_lbl]
    elif _non_flat_rows and _bins_total > 0:
        # Fallback (no routing data): proportional to rack share
        _non_flat_racks = sum(out[l]["racks"] for l in _non_flat_rows) or 1
        for _lbl in _non_flat_rows:
            out[_lbl]["bins"] = int(
                round(_bins_total * out[_lbl]["racks"] / _non_flat_racks)
            )

    return out


# ---------------------------------------------------------------------------
# Rack-type summary
# ---------------------------------------------------------------------------
def _rack_summary_by_type(payload, top_n=3):
    """
    Return a DataFrame with one row per rack type for a scenario payload.

    Columns:
        Rack type | Racks | Compartments/rack | Bins/rack |
        Total compartments | Total bins | % of racks

    Data sources (in priority order):
      1. payload["buildings"]["*"]["rack_details"]
         — written by calculate_warehouse_with_parameters().
         Each entry carries: Rack Type, Racks Needed, Layers, Bins/Rack.
      2. payload["rack_details"]
         — the S0 shape, same fields at the top level.
      3. Derived from `racks_needed` + reference rack footprint
         — only used as a last resort so the table never comes back
         empty when the calculation did run.

    "Compartments/rack" is `Layers` from rack_details. Under Reading B2
    the layers already represent repetitions × compartments, so it is
    the physically correct compartment count per rack.

    If more than `top_n` rack types exist, the smallest are folded into
    an "Other" row so the table always fits a glance.
    """
    collected = []

    # --- 1. Per-building rack_details ---
    buildings = (payload or {}).get("buildings") or {}
    for _bldg_key, _bldg in buildings.items():
        for _d in (_bldg or {}).get("rack_details") or []:
            _d = dict(_d)
            _d["_building"] = _bldg.get("building", _bldg_key)
            collected.append(_d)

    # --- 2. S0-style top-level rack_details ---
    for _d in (payload or {}).get("rack_details") or []:
        _d = dict(_d)
        _d.setdefault("_building", "S0")
        collected.append(_d)

    # --- 3. Aggregate by rack type ---
    agg = {}
    for _d in collected:
        _rt = str(_d.get("Rack Type", "") or "").strip()
        if not _rt:
            continue

        def _num(k, default=0.0):
            try:
                v = _d.get(k, default)
                if v is None:
                    return default
                return float(v)
            except (TypeError, ValueError):
                return default

        _racks = _num("Racks Needed", 0)
        _layers = _num("Layers", 0)
        _bins_rack = _num("Bins/Rack", 0)

        _entry = agg.setdefault(
            _rt,
            {
                "Rack type": _rt,
                "Racks": 0.0,
                "Total compartments": 0.0,
                "Total bins": 0.0,
                "_racks_for_avg": 0.0,
                "_layer_w": 0.0,
                "_bin_w": 0.0,
            },
        )

        _entry["Racks"] += _racks
        _entry["Total compartments"] += _racks * _layers
        _entry["Total bins"] += _racks * _bins_rack
        if _racks > 0:
            _entry["_layer_w"] += _layers * _racks
            _entry["_bin_w"] += _bins_rack * _racks
            _entry["_racks_for_avg"] += _racks

    # --- 4. No fallback: if the payload carried no rack_details,
    # return an empty table. Callers render "No rack detail available".
    if not agg:
        return pd.DataFrame(
            columns=[
                "Rack type",
                "Racks",
                "Compartments/rack",
                "Bins/rack",
                "Total compartments",
                "Total bins",
                "% of racks",
            ]
        )

    # --- 5. Finalise per-rack averages ---
    _total_racks_all = sum(e["Racks"] for e in agg.values()) or 1.0

    final_rows = []
    for _e in agg.values():
        _den = _e["_racks_for_avg"] or 1.0
        final_rows.append(
            {
                "Rack type": _e["Rack type"],
                "Racks": int(round(_e["Racks"])),
                "Compartments/rack": round(_e["_layer_w"] / _den, 1),
                "Bins/rack": round(_e["_bin_w"] / _den, 1),
                "Total compartments": int(round(_e["Total compartments"])),
                "Total bins": int(round(_e["Total bins"])),
                "% of racks": round(_e["Racks"] / _total_racks_all * 100.0, 1),
            }
        )

    df = pd.DataFrame(final_rows).sort_values("Racks", ascending=False)

    # --- 6. Fold tail into "Other" ---
    if len(df) > top_n:
        head = df.head(top_n - 1).copy()
        tail = df.iloc[top_n - 1 :]
        other = {
            "Rack type": f"Other ({len(tail)} types)",
            "Racks": int(tail["Racks"].sum()),
            "Compartments/rack": round(
                (tail["Compartments/rack"] * tail["Racks"]).sum()
                / max(1, tail["Racks"].sum()),
                1,
            ),
            "Bins/rack": round(
                (tail["Bins/rack"] * tail["Racks"]).sum() / max(1, tail["Racks"].sum()),
                1,
            ),
            "Total compartments": int(tail["Total compartments"].sum()),
            "Total bins": int(tail["Total bins"].sum()),
            "% of racks": round(tail["% of racks"].sum(), 1),
        }
        df = pd.concat([head, pd.DataFrame([other])], ignore_index=True)

    # --- 7. TOTAL row ---
    df.loc[len(df)] = {
        "Rack type": "TOTAL",
        "Racks": int(df["Racks"].sum()),
        "Compartments/rack": None,
        "Bins/rack": None,
        "Total compartments": int(df["Total compartments"].sum()),
        "Total bins": int(df["Total bins"].sum()),
        "% of racks": round(df["% of racks"].sum(), 1),
    }
    return df.reset_index(drop=True)


# ---------------------------------------------------------------------------
# Gate summary
# ---------------------------------------------------------------------------
def _gates_from_payload(payload):
    if not payload:
        return {"main_in": 0, "jtekt_in": 0, "transfer": 0, "main_out": 0, "total": 0}
    m = int(payload.get("inbound_gates_main", 0) or 0)
    j = int(payload.get("inbound_gates_jtekt", 0) or 0)
    t = int(payload.get("transfer_gates", 0) or 0)
    o = int(payload.get("outbound_gates_main", 0) or 0)
    return {
        "main_in": m,
        "jtekt_in": j,
        "transfer": t,
        "main_out": o,
        "total": m + j + t + o,
    }


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
def render_page(compute_zero_fn=None, compute_base_fn=None, other_logistics_df=None):
    """
    Scenario Runner entry point.

    Parameters
    ----------
    compute_zero_fn, compute_base_fn : callables
        The two calculation functions from the main app.
    other_logistics_df : pd.DataFrame, optional
        The rack catalogue read from Other_Logistics_Data.
    """
    _ol = _ensure_rack_catalogue(other_logistics_df)

    st.header("Scenario Runner")
    st.caption(
        "Every scenario calls compute_scenario_zero() or "
        "compute_base_scenario() directly — same functions the "
        "Scenario 0 page uses. Single writer, no JSON round-trip."
    )

    zones = (
        st.session_state.get("zones_config", {}).get("zones", [])
        if "zones_config" in st.session_state
        else []
    )
    if not zones:
        st.warning("No zones configured. Load zone_config.json first.")
        return

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        run_btn = st.button(
            "Run all", type="primary", width="stretch", key="scn_v2_run"
        )
    with c2:
        save_btn = st.button("Save all", width="stretch", key="scn_v2_save")
    with c3:
        clear_btn = st.button("Clear", width="stretch", key="scn_v2_clear")
    with c4:
        ref_sid = st.selectbox(
            "Reference",
            [r[0] for r in SCENARIOS],
            index=1,
            key="scn_v2_ref",
        )

    last = st.session_state.get("_scn_v2_last")
    if last:
        st.caption(f"Last run: **{last[:19]}**")

    if run_btn:
        prog = st.progress(0.0)
        status = st.empty()
        results = {}
        for i, (sid, label, _k, _kw) in enumerate(SCENARIOS):
            status.write(f"Running {label} ({i+1}/{len(SCENARIOS)})")
            results[sid] = run_one(sid, compute_zero_fn, compute_base_fn)
            prog.progress((i + 1) / len(SCENARIOS))
        prog.empty()
        status.empty()
        st.session_state["_scn_v2_results"] = results
        st.session_state["_scn_v2_last"] = datetime.now().isoformat()
        failed = [s for s, p in results.items() if not p or "error" in (p or {})]
        if failed:
            st.warning(f"Failed: {', '.join(failed)}")
        else:
            st.success(f"Ran {len(results)} scenarios.")
        st.rerun()

    if save_btn:
        results = st.session_state.get("_scn_v2_results", {}) or {}
        ok, failed = save_all(results)
        if failed:
            st.warning(f"Saved {ok}, failed: {', '.join(failed)}")
        else:
            st.success(f"Saved {ok} files to {SCENARIO_SAVES_DIR}/")

    if clear_btn:
        st.session_state.pop("_scn_v2_results", None)
        st.session_state.pop("_scn_v2_last", None)
        st.session_state.pop("_scen_refbase_memo_v2", None)
        st.session_state.pop("_scen_refbase_memo_v1", None)
        st.session_state.pop("_ref_footprint_cache", None)
        st.rerun()

    st.markdown("---")
    _render_comparison(ref_sid)

    # ------------------------------------------------------------------
    # Excel export
    # ------------------------------------------------------------------
    _res_for_export = st.session_state.get("_scn_v2_results", {}) or {}
    if _res_for_export:
        import io as _io
        import pandas as _pd

        _rows = []
        for _sid, _p in _res_for_export.items():
            if not isinstance(_p, dict):
                continue
            _rows.append(
                {
                    "Scenario": _sid,
                    "Label": _p.get("_scenario_label", _sid),
                    "Status": "error" if "error" in _p else "ok",
                    "Error": _p.get("error", ""),
                    "Timestamp": _p.get("_scenario_ran_at", "")[:19],
                    "Racks needed": _p.get("racks_needed"),
                    "Inbound HU/day": _p.get("inbound_hu_day"),
                    "Outbound HU/day": _p.get("outbound_hu_day"),
                    "Inbound m²": _p.get("inbound_m2"),
                    "Outbound m²": _p.get("outbound_m2"),
                    "Total m²": (
                        (_p.get("inbound_m2") or 0) + (_p.get("outbound_m2") or 0)
                    ),
                    "Bins main": _p.get("in_bins_main"),
                    "Bins JTEKT": _p.get("in_bins_jtekt"),
                    "HU on hand": _p.get("hu_on_hand_total"),
                    "Gates main in": _p.get("inbound_gates_main"),
                    "Gates JTEKT in": _p.get("inbound_gates_jtekt"),
                    "Gates transfer": _p.get("transfer_gates"),
                    "Gates main out": _p.get("outbound_gates_main"),
                    "Gates total": (
                        (_p.get("inbound_gates_main") or 0)
                        + (_p.get("inbound_gates_jtekt") or 0)
                        + (_p.get("transfer_gates") or 0)
                        + (_p.get("outbound_gates_main") or 0)
                    ),
                    "In racks": _p.get("in_racks"),
                    "Out racks": _p.get("out_racks"),
                    "In racks main": _p.get("in_racks_main"),
                    "In racks JTEKT": _p.get("in_racks_jtekt"),
                }
            )

        _df_headline = _pd.DataFrame(_rows)

        _zone_rows = []
        for _sid, _p in _res_for_export.items():
            if not isinstance(_p, dict) or "error" in _p:
                continue
            _req = _p.get("required_zone_m2") or {}
            for _zone, _m2 in _req.items():
                _zone_rows.append(
                    {
                        "Scenario": _sid,
                        "Zone": _zone,
                        "Required m²": round(float(_m2 or 0), 2),
                    }
                )
        _df_zones = _pd.DataFrame(_zone_rows)

        if not _df_zones.empty:
            _df_pivot = _df_zones.pivot_table(
                index="Zone",
                columns="Scenario",
                values="Required m²",
                aggfunc="sum",
            ).round(1)
        else:
            _df_pivot = _pd.DataFrame()

        # Per-scenario rack-type tables, one sheet each
        _rack_sheets = {}
        for _sid, _p in _res_for_export.items():
            if not isinstance(_p, dict) or "error" in _p:
                continue
            _rs = _rack_summary_by_type(_p, top_n=3)
            if not _rs.empty:
                _rack_sheets[_sid] = _rs

        _buf = _io.BytesIO()
        with _pd.ExcelWriter(_buf, engine="openpyxl") as _w:
            _df_headline.to_excel(_w, sheet_name="Scenarios", index=False)
            if not _df_zones.empty:
                _df_zones.to_excel(_w, sheet_name="Per-zone (long)", index=False)
            if not _df_pivot.empty:
                _df_pivot.to_excel(_w, sheet_name="Per-zone (pivot)")
            for _sid, _rs in list(_rack_sheets.items())[:12]:
                _sheet = f"Rack types {_sid}"[:31]
                _rs.to_excel(_w, sheet_name=_sheet, index=False)
        _buf.seek(0)

        _ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        st.download_button(
            "📥 Download scenario results (Excel)",
            _buf.getvalue(),
            f"scenario_results_{_ts}.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="scn_v2_excel_download",
            width="stretch",
        )
    else:
        st.info("No scenario results yet. Press **Run all** to populate the export.")


def _audit_block(
    sid, ref_rows, scen_rows, zones, payload, ref_gates, scen_gates, ref_payload=None
):
    """Read-only audit of the comparison table for one scenario."""
    with st.expander(f"🔍 Audit - {sid}", expanded=False):
        st.caption(
            "Each cell is re-derived independently and compared to the "
            "value shown above. ✅ = match, ⚠️ = mismatch."
        )

        fp, bpr = _footprint_and_bins()

        _ref_req = (ref_payload or {}).get("required_zone_m2") or {}
        _scen_req = (payload or {}).get("required_zone_m2") or {}

        rows_out = []
        for lbl, _ in ZONE_ROW_MAP:
            b = ref_rows.get(lbl, {}) or {}
            s = scen_rows.get(lbl, {}) or {}

            area_base_derived = float(_ref_req.get(lbl, 0) or 0)
            area_scen_derived = float(_scen_req.get(lbl, 0) or 0)

            area_footprint = 0.0
            for z in zones:
                zn = str(z.get("name", ""))
                zt = str(z.get("type", ""))
                if not _is_logistics(zt):
                    continue
                if _row_for_zone(zn, zt) != lbl:
                    continue
                try:
                    area_footprint += float(z.get("length_m", 0) or 0) * float(
                        z.get("width_m", 0) or 0
                    )
                except (TypeError, ValueError):
                    pass

            # racks chk must mirror _rows_from_payload's allocation:
            # proportional share of payload["racks_needed"] across
            # rows, distributed by required_zone_m2.
            def _racks_chk(payload_ref, label):
                _pl = payload_ref or {}
                _r = _pl.get("required_zone_m2") or {}
                _tot_racks = int(_pl.get("racks_needed", 0) or 0)
                _sum_req = sum(float(v or 0) for v in _r.values()) or 1.0
                _lbl_req = float(_r.get(label, 0) or 0)
                return int(round(_tot_racks * (_lbl_req / _sum_req)))

            racks_base_actual = int(b.get("racks", 0) or 0)
            racks_base_chk = _racks_chk(ref_payload, lbl)
            racks_scen_actual = int(s.get("racks", 0) or 0)
            racks_scen_chk = _racks_chk(payload, lbl)

            rows_out.append(
                {
                    "row": lbl,
                    "req base (m²)": round(area_base_derived, 1),
                    "racks base": racks_base_actual,
                    "racks base chk": racks_base_chk,
                    "ok base": "✅" if racks_base_actual == racks_base_chk else "⚠️",
                    "req scena (m²)": round(area_scen_derived, 1),
                    "racks scena": racks_scen_actual,
                    "racks scena chk": racks_scen_chk,
                    "ok scena": "✅" if racks_scen_actual == racks_scen_chk else "⚠️",
                    "bins base": int(b.get("bins", 0) or 0),
                    "bins scena": int(s.get("bins", 0) or 0),
                    "footprint (m²)": round(area_footprint, 1),
                }
            )

        audit_df = pd.DataFrame(rows_out).set_index("row")
        st.dataframe(audit_df, width="stretch")

        st.caption(
            f"Reference rack: footprint {fp:.3f} m², "
            f"bins_per_rack {bpr}. "
            f"Gates: main_in {scen_gates['main_in']} "
            f"(base {ref_gates['main_in']}), "
            f"jtekt_in {scen_gates['jtekt_in']} "
            f"(base {ref_gates['jtekt_in']}), "
            f"transfer {scen_gates['transfer']} "
            f"(base {ref_gates['transfer']}), "
            f"main_out {scen_gates['main_out']} "
            f"(base {ref_gates['main_out']})."
        )


def _render_comparison(reference_sid):
    results = st.session_state.get("_scn_v2_results", {}) or {}
    if not results:
        st.info("Press Run all to build the table.")
        return

    _bb = _load_best_base()
    if _bb is not None:
        ref = _bb
        reference_sid = "Best Base"
    else:
        ref = results.get(reference_sid)
        if not ref or "error" in (ref or {}):
            st.error(
                f"Reference {reference_sid} failed: "
                f"{(ref or {}).get('error', 'unknown')}"
            )
            return

    zones = (
        st.session_state.get("zones_config", {}).get("zones", [])
        if "zones_config" in st.session_state
        else []
    )
    ref_rows = _rows_from_payload(ref, zones)
    ref_gates = _gates_from_payload(ref)

    st.markdown(f"### Reference: **{reference_sid}**")
    ref_df = pd.DataFrame(
        [
            {
                "row": lbl,
                "m2 base": round(ref_rows[lbl].get("required_m2", 0), 1),
                "racks base": ref_rows[lbl]["racks"],
                "bins base": ref_rows[lbl]["bins"],
            }
            for lbl, _ in ZONE_ROW_MAP
        ]
    ).set_index("row")
    ref_df.loc["TOTAL"] = ref_df.sum(numeric_only=True)
    st.dataframe(ref_df, width="stretch")

    g = ref_gates
    gc = st.columns(5)
    gc[0].metric("Main in", g["main_in"])
    gc[1].metric("JTEKT in", g["jtekt_in"])
    gc[2].metric("Transfer", g["transfer"])
    gc[3].metric("Main out", g["main_out"])
    gc[4].metric("Total gates", g["total"])

    st.markdown(f"#### 🧱 Rack types — {reference_sid}")
    st.caption(
        "One row per rack type. **Compartments/rack** is the effective "
        "layers (repetitions × compartments) under the B2 vertical "
        "model. **Total bins** = racks × bins/rack."
    )
    _rack_df_ref = _rack_summary_by_type(ref, top_n=3)
    if _rack_df_ref.empty:
        st.info("No rack detail available for this scenario.")
    else:
        st.dataframe(_rack_df_ref, width="stretch", hide_index=True)
        _tot_racks = int(_rack_df_ref.iloc[-1]["Racks"])
        _tot_bins = int(_rack_df_ref.iloc[-1]["Total bins"])
        st.caption(
            f"Total racks: **{_tot_racks}**  ·  " f"total bins: **{_tot_bins:,}**"
        )
    st.markdown("---")

    for sid, label, kind, _kw in SCENARIOS:
        if sid == reference_sid:
            continue
        payload = results.get(sid)
        if not payload:
            continue
        if "error" in (payload or {}):
            st.error(f"### {sid} - {label}\n**Failed:** {payload['error']}")
            st.markdown("---")
            continue

        rows = _rows_from_payload(payload, zones)
        gates = _gates_from_payload(payload)

        st.markdown(f"### {sid} - {label}")

        _base_payload = results.get("Base") or {}
        _base_m2 = float(_base_payload.get("inbound_m2", 0) or 0)
        _scen_m2 = float(payload.get("inbound_m2", 0) or 0)
        _bb_scale = (_scen_m2 / _base_m2) if (_bb and _base_m2 > 0) else None

        table = []
        for lbl, _ in ZONE_ROW_MAP:
            b = ref_rows.get(lbl, {})
            s = rows.get(lbl, {})
            _bb_zone = ((_bb or {}).get("required_zone_m2") or {}).get(lbl, 0)
            _expected = (
                round(float(_bb_zone) * _bb_scale, 1) if _bb_scale is not None else None
            )
            table.append(
                {
                    "": lbl,
                    "m2 base": round(b.get("required_m2", 0), 1),
                    "racks base": b.get("racks", 0),
                    "bins base": b.get("bins", 0),
                    "m2 scena": round(s.get("required_m2", 0), 1),
                    "racks scena": s.get("racks", 0),
                    "bins scena": s.get("bins", 0),
                    "delta m2": round(
                        s.get("required_m2", 0) - b.get("required_m2", 0), 1
                    ),
                    "delta racks": s.get("racks", 0) - b.get("racks", 0),
                    "delta bins": s.get("bins", 0) - b.get("bins", 0),
                    "expected m2": _expected,
                    "gates in-main": gates["main_in"],
                    "gates in-jtekt": gates["jtekt_in"],
                    "gates transfer": gates["transfer"],
                    "gates out-main": gates["main_out"],
                    "gates total": gates["total"],
                }
            )
        df = pd.DataFrame(table).set_index("")
        df.loc["TOTAL"] = df.sum(numeric_only=True)
        st.dataframe(df, width="stretch")

        st.markdown(f"##### 🧱 Rack types — {sid}")
        _rack_df_s = _rack_summary_by_type(payload, top_n=3)
        if _rack_df_s.empty:
            st.caption("No rack detail available for this scenario.")
        else:
            st.dataframe(_rack_df_s, width="stretch", hide_index=True)

        _audit_block(
            sid, ref_rows, rows, zones, payload, ref_gates, gates, ref_payload=ref
        )

        c = st.columns(5)
        c[0].metric(
            "Main in", gates["main_in"], delta=gates["main_in"] - ref_gates["main_in"]
        )
        c[1].metric(
            "JTEKT in",
            gates["jtekt_in"],
            delta=gates["jtekt_in"] - ref_gates["jtekt_in"],
        )
        c[2].metric(
            "Transfer",
            gates["transfer"],
            delta=gates["transfer"] - ref_gates["transfer"],
        )
        c[3].metric(
            "Main out",
            gates["main_out"],
            delta=gates["main_out"] - ref_gates["main_out"],
        )
        c[4].metric(
            "Total gates", gates["total"], delta=gates["total"] - ref_gates["total"]
        )

        ts = str(payload.get("_scenario_ran_at", ""))[:19]
        st.caption(f"Ran at {ts}  -  kind = {kind}")
        st.markdown("---")
