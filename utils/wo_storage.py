"""
utils/wo_storage.py
Client-Side Browser localStorage Persistence, Schema Versioning & Auto-Migration,
and Backup / Restore JSON utilities for Petromaint Agreement and Work Orders {CSA}.

Design Philosophy:
- Each web user's Work Orders are stored strictly on their own device inside browser
  `localStorage` (zero cross-user leakage, zero GitHub dependency, survives server reboots).
- Every Work Order is stored as a self-contained snapshot with `schema_version` and a
  stable unique `id`, migrated automatically on load so future code/column changes never
  break previously saved Work Orders.
- Provides JSON Backup & Restore (Merge or Replace) so users can safely transfer or
  archive their Work Orders across browsers or devices.
"""

from __future__ import annotations

import datetime
import json
import uuid
from typing import Any, Dict, List, Optional, Tuple

import streamlit as st

from utils.excel_sync import clean_cell_str, clean_float, suggest_next_wo_number
from utils.iframe_helper import render_html_iframe


# ═════════════════════════════════════════════════════════════════════════════
# Constants
# ═════════════════════════════════════════════════════════════════════════════

WO_SCHEMA_VERSION = 1
WO_STORAGE_KEY = "petromaint_agr_wo_history_v1"
WO_BRIDGE_INPUT_KEY = "agr_wo_ls_bridge_payload"
WO_BACKUP_FORMAT = "petromaint_wo_backup"


# ═════════════════════════════════════════════════════════════════════════════
# Schema Versioning & Auto-Migration
# ═════════════════════════════════════════════════════════════════════════════

def _new_wo_id() -> str:
    return f"wo_{uuid.uuid4().hex[:12]}"


def _normalize_wo_item(raw_item: Any) -> Optional[Dict[str, Any]]:
    """
    Normalize a single saved Work Order line item with defensive defaults and
    legacy column-alias migration so older records always load cleanly.
    """
    if not isinstance(raw_item, dict):
        return None

    source_raw = clean_cell_str(raw_item.get("Source") or raw_item.get("source") or "")
    item_code = clean_cell_str(
        raw_item.get("Item_Code")
        or raw_item.get("item_code")
        or raw_item.get("Item")
        or ""
    )
    if not source_raw:
        source_raw = "Cost Plus" if item_code.upper().startswith("CP-") else "Agreement"

    description = clean_cell_str(
        raw_item.get("Description")
        or raw_item.get("description")
        or ""
    )
    unit = clean_cell_str(raw_item.get("Unit") or raw_item.get("unit") or "") or "—"
    rate_type = (
        clean_cell_str(
            raw_item.get("Rate_Type")
            or raw_item.get("rate_type")
            or raw_item.get("selected_price_col")
            or ""
        )
        or ("Cost Plus" if source_raw == "Cost Plus" else "—")
    )

    qty_raw = None
    for _qk in ("W.O Qty", "Req. Quantity", "Quantity", "Qty", "qty"):
        if raw_item.get(_qk) is not None:
            qty_raw = raw_item.get(_qk)
            break
    qty = round(clean_float(qty_raw, 0.0), 2)

    price_raw = None
    for _pk in ("Unit_Price", "Unit Price", "Unit_Cost", "Rate", "rate", "price"):
        if raw_item.get(_pk) is not None:
            price_raw = raw_item.get(_pk)
            break
    unit_price = round(clean_float(price_raw, 0.0), 2)
    total_price_raw = raw_item.get("Total_Price")
    if total_price_raw is None:
        total_price_raw = raw_item.get("Total")
    total_price = (
        round(clean_float(total_price_raw, 0.0), 2)
        if total_price_raw is not None
        else round(qty * unit_price, 2)
    )

    normalized: Dict[str, Any] = {
        "Source": source_raw,
        "Item_Code": item_code,
        "Description": description,
        "Unit": unit,
        "Rate_Type": rate_type,
        "W.O Qty": qty,
        "Unit_Price": unit_price,
        "Total_Price": total_price,
    }
    row_key = clean_cell_str(raw_item.get("row_key") or raw_item.get("_row_key") or "")
    if row_key:
        normalized["row_key"] = row_key

    return normalized


def migrate_wo_record(raw_rec: Any) -> Optional[Dict[str, Any]]:
    """
    Upgrade any Work Order record (legacy v0 or older schema) to the current
    `WO_SCHEMA_VERSION` cleanly and defensively.
    """
    if not isinstance(raw_rec, dict):
        return None

    try:
        raw_ver = int(raw_rec.get("schema_version") or 0)
    except (TypeError, ValueError):
        raw_ver = 0

    raw_items = raw_rec.get("items")
    norm_items: List[Dict[str, Any]] = []
    if isinstance(raw_items, list):
        for it in raw_items:
            ni = _normalize_wo_item(it)
            if ni is not None:
                norm_items.append(ni)

    agr_total = round(
        sum(
            clean_float(it.get("Total_Price", 0.0), 0.0)
            for it in norm_items
            if it.get("Source") != "Cost Plus"
        ),
        2,
    )
    cp_total = round(
        sum(
            clean_float(it.get("Total_Price", 0.0), 0.0)
            for it in norm_items
            if it.get("Source") == "Cost Plus"
        ),
        2,
    )
    computed_grand = round(agr_total + cp_total, 2)
    stored_grand = round(clean_float(raw_rec.get("grand_total", computed_grand), computed_grand), 2)
    grand_total = computed_grand if norm_items else stored_grand

    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    created_at = clean_cell_str(raw_rec.get("created_at") or "") or now_str
    updated_at = clean_cell_str(raw_rec.get("updated_at") or "") or created_at

    wo_id = clean_cell_str(raw_rec.get("id") or "") or _new_wo_id()
    wo_number = clean_cell_str(raw_rec.get("wo_number") or "")

    migrated: Dict[str, Any] = {
        "schema_version": WO_SCHEMA_VERSION,
        "id": wo_id,
        "wo_number": wo_number,
        "issue_date": clean_cell_str(raw_rec.get("issue_date") or "") or str(datetime.date.today()),
        "project_site": clean_cell_str(raw_rec.get("project_site") or ""),
        "contractor": clean_cell_str(raw_rec.get("contractor") or ""),
        "duration": clean_cell_str(raw_rec.get("duration") or ""),
        "work_description": str(raw_rec.get("work_description") or "").strip(),
        "notes": str(raw_rec.get("notes") or "").strip(),
        "items_count": len(norm_items),
        "agreement_total": agr_total,
        "cost_plus_total": cp_total,
        "grand_total": grand_total,
        "created_at": created_at,
        "updated_at": updated_at,
        "items": norm_items,
    }

    # Future migration hooks:
    # if raw_ver < 2: ...
    _ = raw_ver

    return migrated


def migrate_wo_history(records: Any) -> List[Dict[str, Any]]:
    """Migrate a list of Work Order records, deduplicating IDs safely."""
    if not isinstance(records, list):
        return []
    out: List[Dict[str, Any]] = []
    seen_ids: set[str] = set()
    for rec in records:
        m = migrate_wo_record(rec)
        if m is None:
            continue
        if m["id"] in seen_ids:
            m["id"] = _new_wo_id()
        seen_ids.add(m["id"])
        out.append(m)
    return out


# ═════════════════════════════════════════════════════════════════════════════
# Projects / Sites List Helpers
# ═════════════════════════════════════════════════════════════════════════════

def normalize_project_names(projects: Any) -> List[str]:
    """Clean, strip, and deduplicate (case-insensitive) a list of project names."""
    if not isinstance(projects, list):
        return []
    out: List[str] = []
    seen_lower: set[str] = set()
    for raw in projects:
        name = " ".join(str(raw or "").split()).strip()
        if not name:
            continue
        low = name.lower()
        if low in seen_lower:
            continue
        seen_lower.add(low)
        out.append(name)
    return out


def extract_projects_from_history(history: List[Dict[str, Any]]) -> List[str]:
    """Extract unique non-empty project_site names from saved Work Orders."""
    if not isinstance(history, list):
        return []
    raw_names = [
        str(rec.get("project_site") or "").strip()
        for rec in history
        if isinstance(rec, dict)
    ]
    return normalize_project_names(raw_names)


def get_projects_list() -> List[str]:
    """Return the current user's saved Projects / Sites list from session state."""
    if "agr_projects_list" not in st.session_state:
        st.session_state["agr_projects_list"] = []
    return list(st.session_state["agr_projects_list"])


def persist_projects_list(projects: List[str]) -> List[str]:
    """Update Projects / Sites list in session state and schedule browser localStorage write."""
    cleaned = normalize_project_names(projects)
    st.session_state["agr_projects_list"] = cleaned
    st.session_state["agr_wo_ls_hydrated"] = True
    st.session_state["agr_wo_ls_write_seq"] = int(st.session_state.get("agr_wo_ls_write_seq", 0)) + 1
    st.session_state["agr_wo_ls_needs_write"] = True
    return cleaned


def add_project_name(name: str) -> Tuple[bool, str, List[str]]:
    """Add a new project name if non-empty and not a duplicate (case-insensitive)."""
    cleaned_name = " ".join(str(name or "").split()).strip()
    if not cleaned_name:
        return False, "يرجى إدخال اسم المشروع أولاً.", get_projects_list()
    cur = get_projects_list()
    if any(p.lower() == cleaned_name.lower() for p in cur):
        return False, f"المشروع '{cleaned_name}' موجود بالفعل في القائمة.", cur
    cur.append(cleaned_name)
    saved = persist_projects_list(cur)
    return True, f"تمت إضافة المشروع '{cleaned_name}' بنجاح.", saved


def rename_project_name(
    old_name: str,
    new_name: str,
    update_existing_wos: bool = True,
) -> Tuple[bool, str, int]:
    """
    Rename an existing project in `agr_projects_list`, and optionally cascade the
    rename to all saved Work Orders whose `project_site` matches `old_name`.
    """
    old_clean = " ".join(str(old_name or "").split()).strip()
    new_clean = " ".join(str(new_name or "").split()).strip()
    if not old_clean or not new_clean:
        return False, "يرجى إدخال الاسم الجديد للمشروع.", 0
    if old_clean == new_clean:
        return False, "الاسم الجديد مطابق للاسم الحالي.", 0

    cur = get_projects_list()
    old_low = old_clean.lower()
    new_low = new_clean.lower()

    # Prevent collision with a different existing project
    if new_low != old_low and any(p.lower() == new_low for p in cur):
        return False, f"يوجد مشروع آخر بنفس الاسم '{new_clean}'.", 0

    replaced = False
    new_list: List[str] = []
    for p in cur:
        if p.lower() == old_low and not replaced:
            new_list.append(new_clean)
            replaced = True
        else:
            new_list.append(p)
    if not replaced:
        new_list.append(new_clean)

    updated_wos = 0
    if update_existing_wos:
        hist = get_wo_history()
        for rec in hist:
            if isinstance(rec, dict) and str(rec.get("project_site") or "").strip().lower() == old_low:
                rec["project_site"] = new_clean
                updated_wos += 1
        if updated_wos > 0:
            st.session_state["agr_wo_history"] = migrate_wo_history(hist)

    persist_projects_list(new_list)
    if updated_wos > 0:
        msg = f"تم تعديل اسم المشروع إلى '{new_clean}' وتحديث {updated_wos} أمر عمل مرتبط به."
    else:
        msg = f"تم تعديل اسم المشروع إلى '{new_clean}' بنجاح."
    return True, msg, updated_wos


def delete_project_name(name: str) -> Tuple[bool, str]:
    """Remove a project name from the Projects list without deleting any saved Work Orders."""
    target = " ".join(str(name or "").split()).strip()
    if not target:
        return False, "لم يتم تحديد مشروع للحذف."
    cur = get_projects_list()
    target_low = target.lower()
    new_list = [p for p in cur if p.lower() != target_low]
    if len(new_list) == len(cur):
        return False, f"المشروع '{target}' غير موجود في القائمة."
    persist_projects_list(new_list)
    return True, f"تم حذف المشروع '{target}' من قائمة المشاريع (أوامر العمل السابقة محفوظة كما هي)."


# ═════════════════════════════════════════════════════════════════════════════
# Backup & Restore JSON Helpers
# ═════════════════════════════════════════════════════════════════════════════

def build_wo_backup_json(
    history: List[Dict[str, Any]],
    projects: Optional[List[str]] = None,
) -> bytes:
    """Serialize Work Orders and Projects list into a versioned UTF-8 JSON backup file."""
    migrated = migrate_wo_history(history)
    proj_list = normalize_project_names(projects if projects is not None else get_projects_list())
    payload = {
        "format": WO_BACKUP_FORMAT,
        "schema_version": WO_SCHEMA_VERSION,
        "exported_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "count": len(migrated),
        "projects": proj_list,
        "work_orders": migrated,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


def parse_wo_backup_json_with_projects(
    raw_bytes: bytes,
) -> Tuple[List[Dict[str, Any]], List[str], str]:
    """
    Parse an uploaded JSON backup file and return `(records, projects, error_msg)`.
    Backward-compatible with older backups that did not include a `projects` key.
    """
    try:
        text = raw_bytes.decode("utf-8-sig")
        data = json.loads(text)
    except Exception as exc:
        return [], [], f"Invalid JSON file: {exc}"

    if isinstance(data, dict):
        if isinstance(data.get("work_orders"), list):
            records = migrate_wo_history(data["work_orders"])
            raw_projs = data.get("projects")
            if isinstance(raw_projs, list):
                projects = normalize_project_names(raw_projs + extract_projects_from_history(records))
            else:
                projects = extract_projects_from_history(records)
            return records, projects, ""
        # Also tolerate a single Work Order dict
        if "wo_number" in data and isinstance(data.get("items"), list):
            single = migrate_wo_record(data)
            recs = [single] if single else []
            return recs, extract_projects_from_history(recs), ""
        return [], [], "JSON object does not contain a valid 'work_orders' list."

    if isinstance(data, list):
        records = migrate_wo_history(data)
        return records, extract_projects_from_history(records), ""

    return [], [], "Unsupported JSON structure. Expected a Work Orders backup file."


def parse_wo_backup_json(raw_bytes: bytes) -> Tuple[List[Dict[str, Any]], str]:
    """
    Parse an uploaded JSON backup file (either the versioned backup envelope or a
    legacy plain JSON list such as `wo_history.json`) and migrate all records.
    """
    records, _projects, err = parse_wo_backup_json_with_projects(raw_bytes)
    return records, err


def _wo_content_signature(rec: Dict[str, Any]) -> str:
    """Build a canonical content signature (ignoring id/timestamps) to detect identical re-imports."""
    core = {
        "wo_number": clean_cell_str(rec.get("wo_number", "")).lower(),
        "issue_date": clean_cell_str(rec.get("issue_date", "")),
        "project_site": clean_cell_str(rec.get("project_site", "")),
        "contractor": clean_cell_str(rec.get("contractor", "")),
        "duration": clean_cell_str(rec.get("duration", "")),
        "work_description": str(rec.get("work_description", "") or "").strip(),
        "items": [
            {
                "Source": it.get("Source", ""),
                "Item_Code": it.get("Item_Code", ""),
                "Description": it.get("Description", ""),
                "Unit": it.get("Unit", ""),
                "Rate_Type": it.get("Rate_Type", ""),
                "W.O Qty": round(clean_float(it.get("W.O Qty", 0.0)), 2),
                "Unit_Price": round(clean_float(it.get("Unit_Price", 0.0)), 2),
                "Total_Price": round(clean_float(it.get("Total_Price", 0.0)), 2),
            }
            for it in (rec.get("items") or [])
            if isinstance(it, dict)
        ],
    }
    return json.dumps(core, ensure_ascii=False, sort_keys=True)


def _next_old_wo_number(base_wo_no: str, used_lower: set[str]) -> str:
    """Return the next available `<base_wo_no> - Old N` label not in `used_lower`."""
    n = 1
    while True:
        candidate = f"{base_wo_no} - Old {n}"
        if candidate.strip().lower() not in used_lower:
            return candidate
        n += 1


def merge_wo_histories(
    existing: List[Dict[str, Any]],
    incoming: List[Dict[str, Any]],
    mode: str = "merge",
) -> Tuple[List[Dict[str, Any]], int, int]:
    """
    Combine `existing` and `incoming` Work Order histories.
    - mode == 'replace': replaces existing history completely.
    - mode == 'merge':
        * If an incoming Work Order has the same `wo_number` (or `id`) as an existing one:
          - If their contents are 100% identical, skip without creating a duplicate.
          - Otherwise, preserve BOTH: rename the existing record to `<wo_number> - Old 1`
            (incrementing Old 2, Old 3, ...) and keep the newly imported record with the
            clean `<wo_number>`.
        * Otherwise, append the new record.
    Returns: (result_history, added_count, archived_old_count)
    """
    inc_migrated = migrate_wo_history(incoming)
    if mode == "replace":
        return inc_migrated, len(inc_migrated), 0

    result = migrate_wo_history(existing)
    used_ids: set[str] = {r["id"] for r in result}
    used_nos_lower: set[str] = {
        r["wo_number"].strip().lower()
        for r in result
        if r.get("wo_number", "").strip()
    }
    wo_no_idx: Dict[str, int] = {
        r["wo_number"].strip().lower(): i
        for i, r in enumerate(result)
        if r.get("wo_number", "").strip()
    }

    added = 0
    archived_old = 0
    for rec in inc_migrated:
        wo_no = rec.get("wo_number", "").strip()
        key_no = wo_no.lower()

        target_i: Optional[int] = wo_no_idx.get(key_no) if key_no else None

        if target_i is not None:
            existing_rec = result[target_i]
            # Identical content -> skip silently so re-importing the same backup doesn't clutter Old 1
            if _wo_content_signature(existing_rec) == _wo_content_signature(rec):
                continue

            # Archive existing record as `<wo_number> - Old N` and keep incoming with `<wo_number>`
            old_label = _next_old_wo_number(wo_no, used_nos_lower)
            existing_rec["wo_number"] = old_label
            used_nos_lower.add(old_label.strip().lower())
            wo_no_idx[old_label.strip().lower()] = target_i

            # Ensure incoming record has a unique ID distinct from the archived old record
            if rec["id"] in used_ids:
                rec["id"] = _new_wo_id()
            used_ids.add(rec["id"])

            new_idx = len(result)
            result.append(rec)
            if key_no:
                used_nos_lower.add(key_no)
                wo_no_idx[key_no] = new_idx
            added += 1
            archived_old += 1
        else:
            if rec["id"] in used_ids:
                rec["id"] = _new_wo_id()
            used_ids.add(rec["id"])
            new_idx = len(result)
            result.append(rec)
            if key_no:
                used_nos_lower.add(key_no)
                wo_no_idx[key_no] = new_idx
            added += 1

    return result, added, archived_old


# ═════════════════════════════════════════════════════════════════════════════
# Streamlit Session State + Browser localStorage Bridge
# ═════════════════════════════════════════════════════════════════════════════

def get_wo_history() -> List[Dict[str, Any]]:
    """Return the current user's migrated Work Order history from session state."""
    if "agr_wo_history" not in st.session_state:
        st.session_state["agr_wo_history"] = []
    return list(st.session_state["agr_wo_history"])


def persist_wo_history(history: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Update session state and schedule an immediate write to browser `localStorage`
    on the current render pass.
    """
    migrated = migrate_wo_history(history)
    st.session_state["agr_wo_history"] = migrated
    st.session_state["agr_wo_ls_hydrated"] = True
    st.session_state["agr_wo_ls_write_seq"] = int(st.session_state.get("agr_wo_ls_write_seq", 0)) + 1
    st.session_state["agr_wo_ls_needs_write"] = True
    return migrated


def _on_wo_ls_bridge_change() -> None:
    """Handle incoming hydration payload dispatched from browser `localStorage`."""
    raw = str(st.session_state.get(WO_BRIDGE_INPUT_KEY, "") or "").strip()
    if not raw:
        return
    try:
        payload = json.loads(raw)
        if not isinstance(payload, dict):
            return
        action = str(payload.get("action") or "").strip()
        if action == "hydrate":
            records = payload.get("records")
            migrated = migrate_wo_history(records if isinstance(records, list) else [])
            st.session_state["agr_wo_history"] = migrated

            # Hydrate saved Projects list (or auto-seed from existing Work Orders on first upgrade)
            has_projects_key = bool(payload.get("has_projects_key", False))
            raw_projects = payload.get("projects")
            if has_projects_key and isinstance(raw_projects, list):
                st.session_state["agr_projects_list"] = normalize_project_names(raw_projects)
            else:
                st.session_state["agr_projects_list"] = extract_projects_from_history(migrated)

            st.session_state["agr_wo_ls_hydrated"] = True
            st.session_state["agr_wo_ls_available"] = bool(payload.get("ls_available", True))

            # If the user hasn't customized W.O No. yet (still default WO-MP-001),
            # update it to match their hydrated history automatically.
            cur_wo_no = str(st.session_state.get("agr_wo_number_input", "") or "").strip()
            if (not cur_wo_no or cur_wo_no == "WO-MP-001") and not st.session_state.get("agr_wo_editing_id"):
                st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(migrated)
    except Exception:
        st.session_state["agr_wo_ls_hydrated"] = True
    finally:
        st.session_state[WO_BRIDGE_INPUT_KEY] = ""


def _safe_json_for_script(obj: Any) -> str:
    """Serialize JSON safely for embedding inside an inline HTML <script> tag."""
    return (
        json.dumps(obj, ensure_ascii=False)
        .replace("</", "<\\/")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )


def mount_wo_local_storage_bridge() -> None:
    """
    Mount the hidden CSS + text_input bridge and execute:
    1. One-time initial read (hydration) from browser `localStorage` on fresh session.
    2. Immediate write to browser `localStorage` whenever Python mutates `agr_wo_history`.
    """
    if "agr_wo_history" not in st.session_state:
        st.session_state["agr_wo_history"] = []
    if "agr_projects_list" not in st.session_state:
        st.session_state["agr_projects_list"] = []
    if "agr_wo_ls_hydrated" not in st.session_state:
        st.session_state["agr_wo_ls_hydrated"] = False
    if "agr_wo_ls_available" not in st.session_state:
        st.session_state["agr_wo_ls_available"] = True
    if "agr_wo_ls_needs_write" not in st.session_state:
        st.session_state["agr_wo_ls_needs_write"] = False
    if "agr_wo_ls_write_seq" not in st.session_state:
        st.session_state["agr_wo_ls_write_seq"] = 0

    st.markdown(
        f"""<style>
        div[data-testid="stTextInput"]:has(input[aria-label="{WO_BRIDGE_INPUT_KEY}"]) {{
            position: fixed !important;
            left: -9999px !important;
            top: -9999px !important;
            width: 1px !important;
            height: 1px !important;
            opacity: 0 !important;
            pointer-events: none !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }}
        </style>""",
        unsafe_allow_html=True,
    )
    st.text_input(
        WO_BRIDGE_INPUT_KEY,
        key=WO_BRIDGE_INPUT_KEY,
        label_visibility="collapsed",
        on_change=_on_wo_ls_bridge_change,
    )

    # Case 1: Fresh session -> hydrate once from browser localStorage
    if not st.session_state.get("agr_wo_ls_hydrated", False):
        hydrate_js = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
        <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
        <script>
        (function() {{
          var STORAGE_KEY = {json.dumps(WO_STORAGE_KEY)};
          var INPUT_LABEL = {json.dumps(WO_BRIDGE_INPUT_KEY)};

          function readLocalStorage() {{
            try {{
              var store = (window.parent && window.parent.localStorage) ? window.parent.localStorage : window.localStorage;
              var raw = store.getItem(STORAGE_KEY);
              if (!raw) return {{ ls_available: true, records: [], has_projects_key: false, projects: [] }};
              var parsed = JSON.parse(raw);
              if (Array.isArray(parsed)) return {{ ls_available: true, records: parsed, has_projects_key: false, projects: [] }};
              if (parsed && Array.isArray(parsed.work_orders)) {{
                var hasP = Object.prototype.hasOwnProperty.call(parsed, 'projects') && Array.isArray(parsed.projects);
                return {{ ls_available: true, records: parsed.work_orders, has_projects_key: hasP, projects: hasP ? parsed.projects : [] }};
              }}
              return {{ ls_available: true, records: [], has_projects_key: false, projects: [] }};
            }} catch (err) {{
              console.warn('WO localStorage read error:', err);
              return {{ ls_available: false, records: [], has_projects_key: false, projects: [] }};
            }}
          }}

          function dispatchHydrate() {{
            try {{
              var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
              var input = pDoc.querySelector('input[aria-label="' + INPUT_LABEL + '"]');
              if (!input) return false;
              var res = readLocalStorage();
              var payload = JSON.stringify({{
                action: 'hydrate',
                nonce: Date.now(),
                ls_available: res.ls_available,
                records: res.records,
                has_projects_key: res.has_projects_key,
                projects: res.projects
              }});
              var proto = ((window.parent && window.parent.HTMLInputElement) || window.HTMLInputElement).prototype;
              var desc = Object.getOwnPropertyDescriptor(proto, 'value');
              if (desc && desc.set) desc.set.call(input, payload);
              else input.value = payload;
              if (input._valueTracker) input._valueTracker.setValue('');
              input.dispatchEvent(new Event('input', {{ bubbles: true }}));
              input.dispatchEvent(new Event('change', {{ bubbles: true }}));
              input.dispatchEvent(new KeyboardEvent('keydown', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
              input.dispatchEvent(new KeyboardEvent('keyup', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
              input.dispatchEvent(new Event('blur', {{ bubbles: true }}));
              return true;
            }} catch (err) {{
              console.warn('WO localStorage hydrate dispatch error:', err);
              return false;
            }}
          }}

          if (!dispatchHydrate()) {{
            var tries = 0;
            var timer = setInterval(function() {{
              tries++;
              if (dispatchHydrate() || tries > 35) clearInterval(timer);
            }}, 100);
          }}
        }})();
        </script></body></html>"""
        render_html_iframe(hydrate_js, height=1, width=1, hidden=True)
        return

    # Case 2: Python mutated agr_wo_history -> persist immediately to browser localStorage
    if st.session_state.get("agr_wo_ls_needs_write", False):
        st.session_state["agr_wo_ls_needs_write"] = False
        write_seq = int(st.session_state.get("agr_wo_ls_write_seq", 0))
        envelope = {
            "format": WO_BACKUP_FORMAT,
            "schema_version": WO_SCHEMA_VERSION,
            "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "projects": normalize_project_names(st.session_state.get("agr_projects_list", [])),
            "work_orders": st.session_state.get("agr_wo_history", []),
        }
        payload_js = _safe_json_for_script(envelope)
        write_js = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
        <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
        <!-- write_seq:{write_seq} -->
        <script>
        (function() {{
          try {{
            var store = (window.parent && window.parent.localStorage) ? window.parent.localStorage : window.localStorage;
            var dataObj = {payload_js};
            store.setItem({json.dumps(WO_STORAGE_KEY)}, JSON.stringify(dataObj));
          }} catch (err) {{
            console.warn('WO localStorage write error:', err);
          }}
        }})();
        </script></body></html>"""
        render_html_iframe(write_js, height=1, width=1, hidden=True)
