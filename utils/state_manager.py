"""
utils/state_manager.py
Unified Multi-Agreement State Management, ISO Timestamp Tracking,
Smart Merge & Replace-All JSON Backup/Restore, and Persistent Browser
LocalStorage Synchronization via `streamlit-local-storage`.
"""

from __future__ import annotations

import copy
import datetime
import json
import os
import re
from typing import Any, Dict, Iterable, List, Optional, Tuple

import streamlit as st
from streamlit_local_storage import LocalStorage

from utils.agreement_parser import clean_cell_str, clean_float


SCHEMA_VERSION = 2
LOCAL_STORAGE_KEY = "agr_wo_multi_state_v2"
LS_INIT_KEY = "agr_ls_init_component"


# ═════════════════════════════════════════════════════════════════════════════
# ISO Timestamps & Formatting
# ═════════════════════════════════════════════════════════════════════════════

def utc_now_iso() -> str:
    """Return current UTC timestamp in ISO-8601 format with millisecond precision."""
    return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="milliseconds")


def parse_iso_timestamp(ts: Any) -> datetime.datetime:
    """
    Parse ISO-8601 or legacy 'YYYY-MM-DD HH:MM:SS' timestamp into UTC-aware datetime.
    Returns datetime.min (UTC) when missing or invalid so newer timestamps always win.
    """
    min_dt = datetime.datetime.min.replace(tzinfo=datetime.timezone.utc)
    if isinstance(ts, datetime.datetime):
        if ts.tzinfo is None:
            return ts.replace(tzinfo=datetime.timezone.utc)
        return ts.astimezone(datetime.timezone.utc)
    raw = str(ts or "").strip()
    if not raw:
        return min_dt
    try:
        candidate = raw[:-1] + "+00:00" if raw.endswith("Z") else raw
        dt = datetime.datetime.fromisoformat(candidate)
        if dt.tzinfo is None:
            return dt.replace(tzinfo=datetime.timezone.utc)
        return dt.astimezone(datetime.timezone.utc)
    except Exception:
        pass
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            dt = datetime.datetime.strptime(raw, fmt)
            return dt.replace(tzinfo=datetime.timezone.utc)
        except Exception:
            continue
    return min_dt


def format_display_timestamp(ts: Any) -> str:
    """Format an ISO timestamp into a concise local-time string for display."""
    dt = parse_iso_timestamp(ts)
    if dt == datetime.datetime.min.replace(tzinfo=datetime.timezone.utc):
        return "—"
    try:
        local_dt = dt.astimezone()
        return local_dt.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return dt.strftime("%Y-%m-%d %H:%M:%S")


# ═════════════════════════════════════════════════════════════════════════════
# State Schema, Normalization & CRUD
# ═════════════════════════════════════════════════════════════════════════════

def create_empty_state() -> Dict[str, Any]:
    """Create a fresh empty Multi-Agreement application state."""
    return {
        "schema_version": SCHEMA_VERSION,
        "active_agreement_id": "",
        "updated_at": utc_now_iso(),
        "agreements": {},
    }


def _normalize_wo_item(raw_item: Any) -> Optional[Dict[str, Any]]:
    if not isinstance(raw_item, dict):
        return None
    qty = round(clean_float(raw_item.get("W.O Qty", raw_item.get("qty", 0.0)), 0.0), 2)
    unit_price = round(clean_float(raw_item.get("Unit_Price", 0.0), 0.0), 2)
    total_price = round(qty * unit_price, 2)
    item_code = clean_cell_str(raw_item.get("Item_Code", ""))
    row_key = clean_cell_str(raw_item.get("row_key", "")) or item_code
    return {
        "row_key": row_key,
        "Item_Code": item_code,
        "Description": clean_cell_str(raw_item.get("Description", "")),
        "Unit": clean_cell_str(raw_item.get("Unit", "")),
        "Rate_Type": clean_cell_str(raw_item.get("Rate_Type", "")) or "—",
        "W.O Qty": qty,
        "Unit_Price": unit_price,
        "Total_Price": total_price,
    }


def normalize_work_order(raw_wo: Any, fallback_no: str = "") -> Optional[Dict[str, Any]]:
    """Normalize a single Work Order dictionary and guarantee ISO timestamps."""
    if not isinstance(raw_wo, dict):
        return None
    wo_number = clean_cell_str(raw_wo.get("wo_number", "")) or clean_cell_str(fallback_no)
    if not wo_number:
        return None

    raw_items = raw_wo.get("items") or []
    items: List[Dict[str, Any]] = []
    if isinstance(raw_items, list):
        for it in raw_items:
            norm_it = _normalize_wo_item(it)
            if norm_it is not None:
                items.append(norm_it)

    grand_total = round(sum(float(it.get("Total_Price", 0.0)) for it in items), 2) if items else round(
        clean_float(raw_wo.get("grand_total", 0.0), 0.0), 2
    )
    items_count = len(items) if items else int(clean_float(raw_wo.get("items_count", 0), 0))

    now_iso = utc_now_iso()
    created_raw = raw_wo.get("created_at") or raw_wo.get("updated_at") or now_iso
    updated_raw = raw_wo.get("updated_at") or created_raw

    created_dt = parse_iso_timestamp(created_raw)
    updated_dt = parse_iso_timestamp(updated_raw)
    min_dt = datetime.datetime.min.replace(tzinfo=datetime.timezone.utc)

    created_iso = created_dt.isoformat(timespec="milliseconds") if created_dt != min_dt else now_iso
    updated_iso = updated_dt.isoformat(timespec="milliseconds") if updated_dt != min_dt else created_iso

    return {
        "wo_number": wo_number,
        "issue_date": clean_cell_str(raw_wo.get("issue_date", "")) or datetime.date.today().isoformat(),
        "project_site": clean_cell_str(raw_wo.get("project_site", "")),
        "contractor": clean_cell_str(raw_wo.get("contractor", "")),
        "duration": clean_cell_str(raw_wo.get("duration", "")),
        "work_description": str(raw_wo.get("work_description") or "").strip(),
        "notes": str(raw_wo.get("notes") or "").strip(),
        "items_count": items_count,
        "grand_total": grand_total,
        "created_at": created_iso,
        "updated_at": updated_iso,
        "items": items,
    }


def normalize_agreement(raw_agr: Any, fallback_id: str = "") -> Optional[Dict[str, Any]]:
    """Normalize a single Agreement dictionary and all nested Work Orders."""
    if not isinstance(raw_agr, dict):
        return None
    agr_id = clean_cell_str(raw_agr.get("id", "")) or clean_cell_str(raw_agr.get("name", "")) or clean_cell_str(fallback_id)
    agr_name = clean_cell_str(raw_agr.get("name", "")) or agr_id
    if not agr_id:
        return None

    columns = [str(c) for c in (raw_agr.get("columns") or []) if str(c).strip()]
    raw_rows = raw_agr.get("rows") or []
    rows: List[Dict[str, Any]] = []
    if isinstance(raw_rows, list):
        for r in raw_rows:
            if isinstance(r, dict):
                rows.append(dict(r))

    raw_wos = raw_agr.get("work_orders") or {}
    work_orders: Dict[str, Dict[str, Any]] = {}
    if isinstance(raw_wos, dict):
        for k, v in raw_wos.items():
            norm_wo = normalize_work_order(v, fallback_no=str(k))
            if norm_wo:
                work_orders[norm_wo["wo_number"]] = norm_wo
    elif isinstance(raw_wos, list):
        for v in raw_wos:
            norm_wo = normalize_work_order(v)
            if norm_wo:
                work_orders[norm_wo["wo_number"]] = norm_wo

    now_iso = utc_now_iso()
    created_raw = raw_agr.get("created_at") or raw_agr.get("updated_at") or now_iso
    updated_raw = raw_agr.get("updated_at") or created_raw
    min_dt = datetime.datetime.min.replace(tzinfo=datetime.timezone.utc)
    created_dt = parse_iso_timestamp(created_raw)
    updated_dt = parse_iso_timestamp(updated_raw)

    created_iso = created_dt.isoformat(timespec="milliseconds") if created_dt != min_dt else now_iso
    updated_iso = updated_dt.isoformat(timespec="milliseconds") if updated_dt != min_dt else created_iso

    return {
        "id": agr_id,
        "name": agr_name,
        "source_filename": clean_cell_str(raw_agr.get("source_filename", "")) or f"{agr_name}.xlsx",
        "sheet_name": clean_cell_str(raw_agr.get("sheet_name", "")),
        "columns": columns,
        "rows": rows,
        "created_at": created_iso,
        "updated_at": updated_iso,
        "work_orders": work_orders,
    }


def normalize_state(raw: Any) -> Dict[str, Any]:
    """Normalize an entire Multi-Agreement state dictionary into the canonical schema."""
    if not isinstance(raw, dict):
        return create_empty_state()

    raw_agrs = raw.get("agreements") or {}
    agreements: Dict[str, Dict[str, Any]] = {}
    if isinstance(raw_agrs, dict):
        for k, v in raw_agrs.items():
            norm_agr = normalize_agreement(v, fallback_id=str(k))
            if norm_agr:
                agreements[norm_agr["id"]] = norm_agr
    elif isinstance(raw_agrs, list):
        for v in raw_agrs:
            norm_agr = normalize_agreement(v)
            if norm_agr:
                agreements[norm_agr["id"]] = norm_agr

    active_id = clean_cell_str(raw.get("active_agreement_id", ""))
    if active_id not in agreements:
        active_id = next(iter(agreements), "")

    now_iso = utc_now_iso()
    min_dt = datetime.datetime.min.replace(tzinfo=datetime.timezone.utc)
    upd_dt = parse_iso_timestamp(raw.get("updated_at") or now_iso)
    updated_iso = upd_dt.isoformat(timespec="milliseconds") if upd_dt != min_dt else now_iso

    return {
        "schema_version": SCHEMA_VERSION,
        "active_agreement_id": active_id,
        "updated_at": updated_iso,
        "agreements": agreements,
    }


def derive_agreement_name(
    filename: str,
    custom_name: str = "",
    existing_names: Iterable[str] = (),
) -> str:
    """
    Derive a clean, unique agreement name (e.g. 'F1', 'F2') from custom input or Excel filename.
    Never overwrites previously loaded agreements on name collision.
    """
    base = str(custom_name or "").strip()
    if not base:
        stem = os.path.splitext(os.path.basename(str(filename or "")))[0].strip()
        base = stem or "Agreement"

    existing_lower = {str(x).strip().lower() for x in existing_names if str(x).strip()}
    if base.lower() not in existing_lower:
        return base

    idx = 2
    while True:
        candidate = f"{base} ({idx})"
        if candidate.lower() not in existing_lower:
            return candidate
        idx += 1


def add_agreement(
    state: Dict[str, Any],
    name: str,
    source_filename: str,
    sheet_name: str,
    columns: List[str],
    rows: List[Dict[str, Any]],
) -> Tuple[Dict[str, Any], str]:
    """Add a new agreement to state without erasing any existing agreements."""
    new_state = copy.deepcopy(normalize_state(state))
    agreements = new_state["agreements"]
    unique_name = derive_agreement_name(source_filename, name, agreements.keys())
    now_iso = utc_now_iso()
    agreements[unique_name] = {
        "id": unique_name,
        "name": unique_name,
        "source_filename": str(source_filename or f"{unique_name}.xlsx"),
        "sheet_name": str(sheet_name or ""),
        "columns": list(columns),
        "rows": copy.deepcopy(rows),
        "created_at": now_iso,
        "updated_at": now_iso,
        "work_orders": {},
    }
    new_state["active_agreement_id"] = unique_name
    new_state["updated_at"] = now_iso
    return new_state, unique_name


def delete_agreement(state: Dict[str, Any], agreement_id: str) -> Dict[str, Any]:
    """Delete an agreement by ID and update active_agreement_id cleanly."""
    new_state = copy.deepcopy(normalize_state(state))
    new_state["agreements"].pop(agreement_id, None)
    if new_state["active_agreement_id"] not in new_state["agreements"]:
        new_state["active_agreement_id"] = next(iter(new_state["agreements"]), "")
    new_state["updated_at"] = utc_now_iso()
    return new_state


def upsert_work_order(
    state: Dict[str, Any],
    agreement_id: str,
    wo_record: Dict[str, Any],
    original_wo_number: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Create or update a Work Order inside the specified agreement.
    Automatically updates ISO `updated_at` on the Work Order, Agreement, and Root State.
    """
    new_state = copy.deepcopy(normalize_state(state))
    agr = new_state["agreements"].get(agreement_id)
    if not agr:
        raise KeyError(f"Agreement '{agreement_id}' not found.")

    wos: Dict[str, Dict[str, Any]] = agr.setdefault("work_orders", {})
    new_wo_no = clean_cell_str(wo_record.get("wo_number", ""))
    if not new_wo_no:
        raise ValueError("Work Order number cannot be empty.")

    now_iso = utc_now_iso()

    # Preserve created_at if updating an existing Work Order
    existing_created = ""
    lookup_candidates = [c for c in (original_wo_number, new_wo_no) if c]
    for cand in lookup_candidates:
        cand_low = cand.strip().lower()
        for k in list(wos.keys()):
            if k.strip().lower() == cand_low:
                existing_created = str(wos[k].get("created_at") or "")
                if k != new_wo_no:
                    wos.pop(k, None)
                break
        if existing_created:
            break

    norm_wo = normalize_work_order(
        {
            **wo_record,
            "wo_number": new_wo_no,
            "created_at": existing_created or wo_record.get("created_at") or now_iso,
            "updated_at": now_iso,
        },
        fallback_no=new_wo_no,
    )
    assert norm_wo is not None
    norm_wo["updated_at"] = now_iso

    wos[new_wo_no] = norm_wo
    agr["updated_at"] = now_iso
    new_state["updated_at"] = now_iso
    return new_state


def delete_work_order(state: Dict[str, Any], agreement_id: str, wo_number: str) -> Dict[str, Any]:
    """Delete a Work Order from the specified agreement."""
    new_state = copy.deepcopy(normalize_state(state))
    agr = new_state["agreements"].get(agreement_id)
    if agr and isinstance(agr.get("work_orders"), dict):
        agr["work_orders"].pop(wo_number, None)
        now_iso = utc_now_iso()
        agr["updated_at"] = now_iso
        new_state["updated_at"] = now_iso
    return new_state


def suggest_next_wo_number(agreement_name: str, work_orders: Dict[str, Any]) -> str:
    """Suggest the next sequential Work Order number scoped to the active agreement."""
    raw_token = re.sub(r"[^A-Za-z0-9]+", "", str(agreement_name or "").strip()).upper()
    prefix = f"WO-{raw_token[:10]}" if raw_token else "WO-MP"

    max_num = 0
    for key, rec in (work_orders or {}).items():
        wo_no = str((rec or {}).get("wo_number") if isinstance(rec, dict) else key)
        m = re.search(r"(\d+)\s*$", wo_no)
        if m:
            try:
                max_num = max(max_num, int(m.group(1)))
            except ValueError:
                pass
    return f"{prefix}-{max_num + 1:03d}"


def count_state_totals(state: Dict[str, Any]) -> Tuple[int, int]:
    """Return (agreements_count, total_work_orders_count)."""
    agreements = (state or {}).get("agreements") or {}
    if not isinstance(agreements, dict):
        return 0, 0
    agr_count = len(agreements)
    wo_count = sum(
        len((agr or {}).get("work_orders") or {})
        for agr in agreements.values()
        if isinstance(agr, dict)
    )
    return agr_count, wo_count


# ═════════════════════════════════════════════════════════════════════════════
# Level 2: JSON Export, Validation, Smart Merge & Replace All
# ═════════════════════════════════════════════════════════════════════════════

def export_state_to_json_bytes(state: Dict[str, Any]) -> bytes:
    """Serialize the complete multi-agreement project state into pretty UTF-8 JSON bytes."""
    norm = normalize_state(state)
    return json.dumps(norm, ensure_ascii=False, indent=2).encode("utf-8")


def parse_and_validate_import_json(raw_bytes: bytes) -> Tuple[bool, Optional[Dict[str, Any]], str]:
    """Parse and validate an uploaded .json project backup file."""
    if not raw_bytes:
        return False, None, "الملف المرفوع فارغ (Empty JSON file)."
    try:
        text = raw_bytes.decode("utf-8-sig")
        parsed = json.loads(text)
    except Exception as exc:
        return False, None, f"تعذر قراءة ملف JSON: {exc}"

    if not isinstance(parsed, dict) or not isinstance(parsed.get("agreements"), dict):
        return (
            False,
            None,
            "بنية ملف JSON غير صالحة — يجب أن يحتوي الملف على مفتاح 'agreements' بصيغة تصدير التطبيق.",
        )

    raw_agrs = parsed.get("agreements") or {}
    for k, v in raw_agrs.items():
        if not isinstance(v, dict):
            return False, None, f"بيانات الاتفاقية '{k}' غير صالحة داخل ملف JSON."
        if not isinstance(v.get("columns", []), list) or not isinstance(v.get("rows", []), list):
            return False, None, f"جدول بنود الاتفاقية '{k}' غير مكتمل داخل ملف JSON."

    norm = normalize_state(parsed)
    return True, norm, ""


def smart_merge_states(
    current_state: Dict[str, Any],
    incoming_state: Dict[str, Any],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """
    Merge incoming project state into current browser state without losing existing Work Orders:
    - Any new agreement or new Work Order is added directly.
    - Any matching Work Order compares ISO `updated_at` and automatically keeps the newer version.
    Returns (merged_state, detailed_report).
    """
    merged = copy.deepcopy(normalize_state(current_state))
    inc = normalize_state(incoming_state)

    report: Dict[str, Any] = {
        "mode": "smart_merge",
        "agreements_added": [],
        "agreements_updated": [],
        "agreements_kept": [],
        "wo_added": [],
        "wo_updated": [],
        "wo_kept_local": [],
    }

    agreements = merged["agreements"]
    agr_lower_map = {k.strip().lower(): k for k in agreements.keys()}

    for inc_key, inc_agr in inc["agreements"].items():
        inc_low = inc_key.strip().lower()
        if inc_low not in agr_lower_map:
            agreements[inc_key] = copy.deepcopy(inc_agr)
            agr_lower_map[inc_low] = inc_key
            report["agreements_added"].append(inc_agr["name"])
            for wo_no in (inc_agr.get("work_orders") or {}):
                report["wo_added"].append({"agreement": inc_agr["name"], "wo_number": wo_no})
            continue

        cur_key = agr_lower_map[inc_low]
        cur_agr = agreements[cur_key]

        cur_agr_ts = parse_iso_timestamp(cur_agr.get("updated_at"))
        inc_agr_ts = parse_iso_timestamp(inc_agr.get("updated_at"))
        if inc_agr_ts > cur_agr_ts and inc_agr.get("rows"):
            cur_agr["columns"] = copy.deepcopy(inc_agr["columns"])
            cur_agr["rows"] = copy.deepcopy(inc_agr["rows"])
            cur_agr["sheet_name"] = inc_agr.get("sheet_name", cur_agr.get("sheet_name", ""))
            cur_agr["source_filename"] = inc_agr.get("source_filename", cur_agr.get("source_filename", ""))
            cur_agr["updated_at"] = inc_agr["updated_at"]
            report["agreements_updated"].append(cur_agr["name"])
        else:
            report["agreements_kept"].append(cur_agr["name"])

        cur_wos = cur_agr.setdefault("work_orders", {})
        cur_wo_lower = {k.strip().lower(): k for k in cur_wos.keys()}

        max_ts = parse_iso_timestamp(cur_agr.get("updated_at"))
        for _, inc_wo in (inc_agr.get("work_orders") or {}).items():
            inc_wo_no = str(inc_wo.get("wo_number") or "").strip()
            if not inc_wo_no:
                continue
            wo_low = inc_wo_no.lower()

            if wo_low not in cur_wo_lower:
                cur_wos[inc_wo_no] = copy.deepcopy(inc_wo)
                cur_wo_lower[wo_low] = inc_wo_no
                report["wo_added"].append({"agreement": cur_agr["name"], "wo_number": inc_wo_no})
                ts_added = parse_iso_timestamp(inc_wo.get("updated_at"))
                if ts_added > max_ts:
                    max_ts = ts_added
                continue

            matched_key = cur_wo_lower[wo_low]
            cur_wo = cur_wos[matched_key]
            cur_ts = parse_iso_timestamp(cur_wo.get("updated_at"))
            inc_ts = parse_iso_timestamp(inc_wo.get("updated_at"))

            if inc_ts > cur_ts:
                if matched_key != inc_wo_no:
                    cur_wos.pop(matched_key, None)
                    cur_wo_lower[wo_low] = inc_wo_no
                cur_wos[inc_wo_no] = copy.deepcopy(inc_wo)
                report["wo_updated"].append({
                    "agreement": cur_agr["name"],
                    "wo_number": inc_wo_no,
                    "kept_ts": inc_wo.get("updated_at"),
                    "replaced_ts": cur_wo.get("updated_at"),
                })
                if inc_ts > max_ts:
                    max_ts = inc_ts
            else:
                report["wo_kept_local"].append({
                    "agreement": cur_agr["name"],
                    "wo_number": cur_wo.get("wo_number", matched_key),
                    "kept_ts": cur_wo.get("updated_at"),
                    "incoming_ts": inc_wo.get("updated_at"),
                })
                if cur_ts > max_ts:
                    max_ts = cur_ts

        min_dt = datetime.datetime.min.replace(tzinfo=datetime.timezone.utc)
        if max_ts != min_dt:
            cur_agr["updated_at"] = max_ts.isoformat(timespec="milliseconds")

    if merged["active_agreement_id"] not in agreements:
        merged["active_agreement_id"] = next(iter(agreements), "")
    merged["updated_at"] = utc_now_iso()
    return merged, report


def replace_all_state(
    current_state: Dict[str, Any],
    incoming_state: Dict[str, Any],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Replace the entire browser state with the imported JSON backup state."""
    prev_agr, prev_wo = count_state_totals(current_state)
    replaced = copy.deepcopy(normalize_state(incoming_state))
    replaced["updated_at"] = utc_now_iso()
    new_agr, new_wo = count_state_totals(replaced)

    report = {
        "mode": "replace_all",
        "previous_agreements_count": prev_agr,
        "previous_wo_count": prev_wo,
        "new_agreements_count": new_agr,
        "new_wo_count": new_wo,
    }
    return replaced, report


# ═════════════════════════════════════════════════════════════════════════════
# Level 1: Persistent Browser LocalStorage Bridge (`streamlit-local-storage`)
# ═════════════════════════════════════════════════════════════════════════════

def create_local_storage() -> Tuple[LocalStorage, bool]:
    """
    Obtain the LocalStorage component controller.
    Returns (local_storage_instance, had_init_key_in_session_before).
    Only mounts the initial `getAll` bridge while `_ls_hydrated` is False to avoid
    unnecessary rerun loops on subsequent interactions.
    """
    had_key_before = LS_INIT_KEY in st.session_state
    if st.session_state.get("_ls_hydrated", False) and "_ls_client" in st.session_state:
        client = st.session_state["_ls_client"]
        if isinstance(client, LocalStorage):
            return client, True

    client = LocalStorage(key=LS_INIT_KEY)
    st.session_state["_ls_client"] = client
    return client, had_key_before


def hydrate_state_from_local_storage(local_s: LocalStorage, had_key_before: bool) -> bool:
    """
    Safely restore persisted state from browser LocalStorage into `st.session_state['app_state']`.
    Never writes empty state over existing LocalStorage during the unmounted first pass.
    Returns True once hydration has completed or settled.
    """
    if "app_state" not in st.session_state or not isinstance(st.session_state.get("app_state"), dict):
        st.session_state["app_state"] = create_empty_state()

    if st.session_state.get("_ls_hydrated", False):
        return True

    all_items = local_s.getAll()
    raw_val = all_items.get(LOCAL_STORAGE_KEY) if isinstance(all_items, dict) else None

    if raw_val and int(st.session_state.get("_ls_write_seq", 0)) == 0:
        parsed_dict: Optional[Dict[str, Any]] = None
        if isinstance(raw_val, dict):
            parsed_dict = raw_val
        elif isinstance(raw_val, str):
            try:
                loaded = json.loads(raw_val)
                if isinstance(loaded, dict):
                    parsed_dict = loaded
            except Exception:
                parsed_dict = None

        if parsed_dict is not None:
            norm = normalize_state(parsed_dict)
            st.session_state["app_state"] = norm
            st.session_state["_ls_hydrated"] = True
            agr_cnt, _ = count_state_totals(norm)
            st.session_state["_ls_status"] = "saved" if agr_cnt > 0 else "empty"
            st.session_state["_ls_last_saved_at"] = norm.get("updated_at", "")
            return True

    if had_key_before:
        st.session_state["_ls_hydrated"] = True
        if "_ls_status" not in st.session_state:
            st.session_state["_ls_status"] = "empty"
        return True

    # First render pass before browser LocalStorage component has sent back stored items
    if "_ls_status" not in st.session_state:
        st.session_state["_ls_status"] = "checking"
    return False


def queue_local_storage_save() -> None:
    """Schedule a deferred LocalStorage `setItem` write after any pending `st.rerun()` settles."""
    st.session_state["_ls_hydrated"] = True
    seq = int(st.session_state.get("_ls_write_seq", 0)) + 1
    st.session_state["_ls_write_seq"] = seq
    st.session_state["_ls_pending_op"] = "save"


def queue_local_storage_clear() -> None:
    """Schedule a deferred LocalStorage `eraseItem` after any pending `st.rerun()` settles."""
    st.session_state["_ls_hydrated"] = True
    seq = int(st.session_state.get("_ls_write_seq", 0)) + 1
    st.session_state["_ls_write_seq"] = seq
    st.session_state["_ls_pending_op"] = "erase"


def flush_local_storage_if_needed(local_s: LocalStorage) -> None:
    """
    Execute any queued LocalStorage write/erase at the end of a completed Streamlit render
    (never before `st.rerun()`, ensuring the React component renders in the browser).
    """
    write_seq = int(st.session_state.get("_ls_write_seq", 0))
    flushed_seq = int(st.session_state.get("_ls_flushed_seq", 0))
    if write_seq <= flushed_seq:
        return

    op = str(st.session_state.get("_ls_pending_op") or "save")
    if op == "erase":
        local_s.eraseItem(LOCAL_STORAGE_KEY, key=f"agr_ls_erase_{write_seq}")
        if isinstance(getattr(local_s, "storedItems", None), dict):
            local_s.storedItems.pop(LOCAL_STORAGE_KEY, None)
        st.session_state["_ls_flushed_seq"] = write_seq
        st.session_state["_ls_status"] = "empty"
        st.session_state["_ls_last_saved_at"] = ""
    else:
        state_norm = normalize_state(st.session_state.get("app_state"))
        payload_str = json.dumps(state_norm, ensure_ascii=False, separators=(",", ":"))
        local_s.setItem(LOCAL_STORAGE_KEY, payload_str, key=f"agr_ls_set_{write_seq}")
        st.session_state["_ls_flushed_seq"] = write_seq
        st.session_state["_ls_status"] = "saved"
        st.session_state["_ls_last_saved_at"] = state_norm.get("updated_at") or utc_now_iso()
