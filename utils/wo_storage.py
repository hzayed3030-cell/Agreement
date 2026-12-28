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
import math
import re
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
WO_ONE_TIME_PURGE_KEY = "petromaint_agr_wo_purge_done"
WO_ONE_TIME_PURGE_TOKEN = "purge_all_wos_2026_12_24_v1"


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


_DIGIT_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def validate_actual_wo_input(raw: Any) -> Tuple[Optional[float], bool]:
    """
    Parse and validate `Actual Work Order Value (القيمة الفعلية لأمر الشغل)`.
    - Empty / None -> `(None, True)` (valid unset).
    - Non-negative numeric value with optional thousands/millions commas and decimals -> `(round(val, 2), True)`.
    - Negative, non-finite, or non-numeric strings -> `(None, False)`.
    """
    if raw is None:
        return (None, True)
    if isinstance(raw, bool):
        return (None, False)
    if isinstance(raw, (int, float)):
        v = float(raw)
        if not math.isfinite(v) or v < 0.0:
            return (None, False)
        return (round(v, 2), True)

    text = str(raw).strip()
    if not text:
        return (None, True)
    text = text.translate(_DIGIT_TRANS)
    # Normalize Arabic decimal separator `٫` to `.` and strip thousands commas / spaces
    text = text.replace("٫", ".").replace(",", "").replace("٬", "").replace(" ", "").replace("\u00a0", "")
    if not text or text.startswith("-") or text.count(".") > 1:
        return (None, False)
    # Allow only digits and at most one decimal point
    if not all(ch.isdigit() or ch == "." for ch in text):
        return (None, False)
    if text == ".":
        return (None, False)
    try:
        val = float(text)
    except Exception:
        return (None, False)
    if not math.isfinite(val) or val < 0.0:
        return (None, False)
    return (round(val, 2), True)


def parse_actual_wo_value(raw: Any) -> Optional[float]:
    """Parse an Actual Work Order Value into a clean non-negative float (2 decimals) or `None`."""
    parsed, ok = validate_actual_wo_input(raw)
    return parsed if ok else None


def format_actual_wo_value(val: Any, unset_text: str = "غير محدد") -> str:
    """Format an Actual Work Order Value with thousands/millions separators (`#,##0.00`), or `unset_text`."""
    parsed = parse_actual_wo_value(val)
    if parsed is None:
        return unset_text
    return f"{parsed:,.2f}"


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

    _raw_type = clean_cell_str(raw_rec.get("type") or raw_rec.get("classification") or "")
    if _raw_type == "لم يتم اختيار نوع":
        _raw_type = ""

    migrated: Dict[str, Any] = {
        "schema_version": WO_SCHEMA_VERSION,
        "id": wo_id,
        "wo_number": wo_number,
        "issue_date": clean_cell_str(raw_rec.get("issue_date") or "") or str(datetime.date.today()),
        "project_site": clean_cell_str(raw_rec.get("project_site") or ""),
        "contractor": clean_cell_str(raw_rec.get("contractor") or ""),
        "location": clean_cell_str(raw_rec.get("location") or ""),
        "type": _raw_type,
        "duration": clean_cell_str(raw_rec.get("duration") or ""),
        "work_description": str(raw_rec.get("work_description") or "").strip(),
        "notes": str(raw_rec.get("notes") or "").strip(),
        "items_count": len(norm_items),
        "agreement_total": agr_total,
        "cost_plus_total": cp_total,
        "grand_total": grand_total,
        "actual_work_order_value": parse_actual_wo_value(raw_rec.get("actual_work_order_value")),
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
# Projects / Sites List & AFE Budget Helpers
# ═════════════════════════════════════════════════════════════════════════════

_AFE_DIGIT_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def parse_afe_value(raw: Any) -> Optional[int]:
    """
    Parse an AFE (project budget) value into a clean positive integer (digits only, no decimals).
    Accepts Western/Arabic-Indic digits and thousands commas (`,`, `٬`) from formatted display.
    Rejects letters, symbols, decimal points (`.`, `٫`), empty strings, and values <= 0.
    """
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, int):
        return raw if raw > 0 else None
    if isinstance(raw, float):
        if not math.isfinite(raw) or raw <= 0.0:
            return None
        return int(round(raw))
    text = str(raw).strip()
    if not text:
        return None
    # Strictly reject any decimal point / Arabic decimal separator
    if "." in text or "٫" in text:
        return None
    text = text.translate(_AFE_DIGIT_TRANS)
    # Strip thousands separators and spaces
    text = text.replace(",", "").replace("٬", "").replace(" ", "").replace("\u00a0", "")
    if not text or not text.isdigit():
        return None
    try:
        val = int(text)
    except Exception:
        return None
    return val if val > 0 else None


def format_afe_value(val: Any, unset_text: str = "غير محدد") -> str:
    """Format an integer AFE value with thousands separators (`#,##0`, no decimals), or return `unset_text`."""
    parsed = parse_afe_value(val)
    if parsed is None:
        return unset_text
    return f"{parsed:,}"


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


def normalize_project_afes(
    raw_afes: Any,
    valid_projects: Optional[List[str]] = None,
) -> Dict[str, float]:
    """
    Normalize a mapping of `{project_name: afe_numeric_value}`:
    - Cleans project names and deduplicates case-insensitively.
    - Parses and stores clean positive float values only.
    - If `valid_projects` is supplied, aligns keys to canonical casing from `valid_projects`.
    """
    if not isinstance(raw_afes, dict):
        return {}
    canonical_by_lower: Dict[str, str] = {}
    if isinstance(valid_projects, list):
        for p in normalize_project_names(valid_projects):
            canonical_by_lower[p.lower()] = p

    out: Dict[str, float] = {}
    seen_lower: Dict[str, str] = {}
    for raw_k, raw_v in raw_afes.items():
        name = " ".join(str(raw_k or "").split()).strip()
        if not name:
            continue
        parsed = parse_afe_value(raw_v)
        if parsed is None:
            continue
        low = name.lower()
        key = canonical_by_lower.get(low, name)
        if low in seen_lower:
            out.pop(seen_lower[low], None)
        seen_lower[low] = key
        out[key] = parsed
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


def get_projects_afe_map() -> Dict[str, float]:
    """Return the current user's saved `{project_name: afe_float}` map from session state."""
    if "agr_project_afes" not in st.session_state or not isinstance(st.session_state["agr_project_afes"], dict):
        st.session_state["agr_project_afes"] = {}
    if "agr_project_contractors" not in st.session_state or not isinstance(st.session_state["agr_project_contractors"], dict):
        st.session_state["agr_project_contractors"] = {}
    return dict(st.session_state["agr_project_afes"])


def get_project_afe(project_name: str) -> Optional[float]:
    """Look up a project's numeric AFE value (case-insensitive), or return `None` if unset."""
    target = " ".join(str(project_name or "").split()).strip().lower()
    if not target:
        return None
    afe_map = get_projects_afe_map()
    for k, v in afe_map.items():
        if " ".join(str(k or "").split()).strip().lower() == target:
            return parse_afe_value(v)
    return None


def persist_project_afes(afes: Dict[str, Any]) -> Dict[str, float]:
    """Update `{project_name: afe}` in session state and schedule browser localStorage write."""
    cleaned = normalize_project_afes(afes, valid_projects=get_projects_list())
    st.session_state["agr_project_afes"] = cleaned
    st.session_state["agr_wo_ls_hydrated"] = True
    st.session_state["agr_wo_ls_write_seq"] = int(st.session_state.get("agr_wo_ls_write_seq", 0)) + 1
    st.session_state["agr_wo_ls_needs_write"] = True
    return cleaned


_CONTRACTOR_LETTERS_RE = re.compile(
    r"^[A-Za-z\u0621-\u063A\u0641-\u065F\u0670-\u06D3\u06D5\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF\s]+$"
)
_CONTRACTOR_HAS_LETTER_RE = re.compile(
    r"[A-Za-z\u0621-\u063A\u0641-\u064A\u0671-\u06D3\u06D5\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]"
)


def validate_contractor_name(raw: Any) -> Tuple[str, bool]:
    """
    Clean and validate Contractor Name (`اسم المقاول`):
    - Must be non-empty.
    - Must contain letters and spaces only (Arabic or English letters; no digits or symbols).
    Returns `(cleaned_name, is_valid)`.
    """
    cleaned = " ".join(str(raw or "").split()).strip()
    if not cleaned:
        return "", False
    if not _CONTRACTOR_HAS_LETTER_RE.search(cleaned):
        return cleaned, False
    if not _CONTRACTOR_LETTERS_RE.match(cleaned):
        return cleaned, False
    return cleaned, True


def normalize_project_contractors(
    raw_contractors: Any,
    valid_projects: Optional[List[str]] = None,
) -> Dict[str, str]:
    """
    Normalize a mapping of `{project_name: contractor_name}`:
    - Cleans project names and contractor names, deduplicating keys case-insensitively.
    - If `valid_projects` is supplied, aligns keys to canonical casing from `valid_projects`.
    """
    if not isinstance(raw_contractors, dict):
        return {}
    canonical_by_lower: Dict[str, str] = {}
    if isinstance(valid_projects, list):
        for p in normalize_project_names(valid_projects):
            canonical_by_lower[p.lower()] = p

    out: Dict[str, str] = {}
    seen_lower: Dict[str, str] = {}
    for raw_k, raw_v in raw_contractors.items():
        name = " ".join(str(raw_k or "").split()).strip()
        if not name:
            continue
        c_clean = " ".join(str(raw_v or "").split()).strip()
        if not c_clean:
            continue
        low = name.lower()
        key = canonical_by_lower.get(low, name)
        if low in seen_lower:
            out.pop(seen_lower[low], None)
        seen_lower[low] = key
        out[key] = c_clean
    return out


def get_projects_contractor_map() -> Dict[str, str]:
    """Return the current user's saved `{project_name: contractor_name}` map from session state."""
    if "agr_project_contractors" not in st.session_state or not isinstance(st.session_state["agr_project_contractors"], dict):
        st.session_state["agr_project_contractors"] = {}
    return dict(st.session_state["agr_project_contractors"])


def get_project_contractor(project_name: str) -> str:
    """Look up a project's saved Contractor Name (case-insensitive), or return `""` if unset."""
    target = " ".join(str(project_name or "").split()).strip().lower()
    if not target:
        return ""
    c_map = get_projects_contractor_map()
    for k, v in c_map.items():
        if " ".join(str(k or "").split()).strip().lower() == target:
            return " ".join(str(v or "").split()).strip()
    return ""


def persist_project_contractors(contractors: Dict[str, Any]) -> Dict[str, str]:
    """Update `{project_name: contractor}` in session state and schedule browser localStorage write."""
    cleaned = normalize_project_contractors(contractors, valid_projects=get_projects_list())
    st.session_state["agr_project_contractors"] = cleaned
    st.session_state["agr_wo_ls_hydrated"] = True
    st.session_state["agr_wo_ls_write_seq"] = int(st.session_state.get("agr_wo_ls_write_seq", 0)) + 1
    st.session_state["agr_wo_ls_needs_write"] = True
    return cleaned


def persist_projects_list(projects: List[str]) -> List[str]:
    """Update Projects / Sites list in session state and schedule browser localStorage write."""
    cleaned = normalize_project_names(projects)
    st.session_state["agr_projects_list"] = cleaned
    # Keep AFE and Contractor maps casing aligned with cleaned projects list
    cur_afes = st.session_state.get("agr_project_afes", {})
    st.session_state["agr_project_afes"] = normalize_project_afes(cur_afes, valid_projects=cleaned)
    cur_contractors = st.session_state.get("agr_project_contractors", {})
    st.session_state["agr_project_contractors"] = normalize_project_contractors(cur_contractors, valid_projects=cleaned)
    st.session_state["agr_wo_ls_hydrated"] = True
    st.session_state["agr_wo_ls_write_seq"] = int(st.session_state.get("agr_wo_ls_write_seq", 0)) + 1
    st.session_state["agr_wo_ls_needs_write"] = True
    return cleaned


def add_project_name(
    name: str,
    afe: Optional[Any] = None,
    contractor: Optional[Any] = None,
) -> Tuple[bool, str, List[str]]:
    """Add a new project name (with optional clean numeric AFE and letters-only contractor) if non-empty and not a duplicate."""
    cleaned_name = " ".join(str(name or "").split()).strip()
    if not cleaned_name:
        return False, "يرجى إدخال اسم المشروع أولاً.", get_projects_list()
    cur = get_projects_list()
    if any(p.lower() == cleaned_name.lower() for p in cur):
        return False, f"المشروع '{cleaned_name}' موجود بالفعل في القائمة.", cur
    cleaned_contractor = ""
    if contractor is not None:
        cleaned_contractor, is_c_ok = validate_contractor_name(contractor)
        if not is_c_ok:
            return False, "يرجى إدخال اسم المقاول بشكل صحيح (حروف فقط بدون أرقام أو رموز).", cur
    parsed_afe: Optional[float] = None
    if afe is not None:
        parsed_afe = parse_afe_value(afe)
        if parsed_afe is None:
            return False, "يرجى إدخال قيمة رقمية صحيحة لحقل AFE (ميزانية المشروع).", cur
    cur.append(cleaned_name)
    if parsed_afe is not None:
        afes = get_projects_afe_map()
        afes[cleaned_name] = parsed_afe
        st.session_state["agr_project_afes"] = afes
    if cleaned_contractor:
        c_map = get_projects_contractor_map()
        c_map[cleaned_name] = cleaned_contractor
        st.session_state["agr_project_contractors"] = c_map
    saved = persist_projects_list(cur)
    return True, f"تمت إضافة المشروع '{cleaned_name}' بنجاح.", saved


def update_project_details(
    old_name: str,
    new_name: str,
    afe: Any,
    update_existing_wos: bool = True,
    contractor: Optional[Any] = None,
) -> Tuple[bool, str, int]:
    """
    Update an existing project's name, contractor name, and numeric AFE budget in `agr_projects_list`,
    `agr_project_contractors`, and `agr_project_afes`, preserving linked Work Orders (and cascading rename if changed).
    """
    old_clean = " ".join(str(old_name or "").split()).strip()
    new_clean = " ".join(str(new_name or "").split()).strip()
    if not old_clean or not new_clean:
        return False, "يرجى إدخال اسم المشروع.", 0

    cleaned_contractor: Optional[str] = None
    if contractor is not None:
        c_val, is_c_ok = validate_contractor_name(contractor)
        if not is_c_ok:
            return False, "يرجى إدخال اسم المقاول بشكل صحيح (حروف فقط بدون أرقام أو رموز).", 0
        cleaned_contractor = c_val

    parsed_afe = parse_afe_value(afe)
    if parsed_afe is None:
        return False, "يرجى إدخال قيمة رقمية صحيحة لحقل AFE (ميزانية المشروع).", 0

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

    # Update AFE map cleanly (remove old key casing if any, store under new_clean)
    afes = get_projects_afe_map()
    afes = {
        k: v
        for k, v in afes.items()
        if " ".join(str(k or "").split()).strip().lower() not in (old_low, new_low)
    }
    afes[new_clean] = parsed_afe
    st.session_state["agr_project_afes"] = afes

    # Update Contractor map cleanly
    c_map = get_projects_contractor_map()
    prev_contractor = get_project_contractor(old_clean)
    c_map = {
        k: v
        for k, v in c_map.items()
        if " ".join(str(k or "").split()).strip().lower() not in (old_low, new_low)
    }
    final_contractor = cleaned_contractor if cleaned_contractor is not None else prev_contractor
    if final_contractor:
        c_map[new_clean] = final_contractor
    st.session_state["agr_project_contractors"] = c_map

    updated_wos = 0
    name_changed = old_clean != new_clean
    if name_changed and update_existing_wos:
        hist = get_wo_history()
        for rec in hist:
            if isinstance(rec, dict) and str(rec.get("project_site") or "").strip().lower() == old_low:
                rec["project_site"] = new_clean
                updated_wos += 1
        if updated_wos > 0:
            st.session_state["agr_wo_history"] = migrate_wo_history(hist)

    persist_projects_list(new_list)
    afe_str = format_afe_value(parsed_afe)
    if name_changed and updated_wos > 0:
        msg = f"تم تعديل المشروع إلى '{new_clean}' (AFE: {afe_str}) وتحديث {updated_wos} أمر عمل مرتبط به."
    elif name_changed:
        msg = f"تم تعديل المشروع إلى '{new_clean}' (AFE: {afe_str}) بنجاح."
    else:
        msg = f"تم تحديث بيانات المشروع '{new_clean}' (AFE: {afe_str}) بنجاح."
    return True, msg, updated_wos


def rename_project_name(
    old_name: str,
    new_name: str,
    update_existing_wos: bool = True,
) -> Tuple[bool, str, int]:
    """
    Rename an existing project in `agr_projects_list`, preserve its AFE entry under the new name,
    and optionally cascade the rename to all saved Work Orders whose `project_site` matches `old_name`.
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

    # Carry over any existing AFE value to the renamed project
    existing_afe = get_project_afe(old_clean)
    if existing_afe is not None:
        afes = get_projects_afe_map()
        afes = {
            k: v
            for k, v in afes.items()
            if " ".join(str(k or "").split()).strip().lower() not in (old_low, new_low)
        }
        afes[new_clean] = existing_afe
        st.session_state["agr_project_afes"] = afes

    # Carry over any existing Contractor Name to the renamed project
    existing_contractor = get_project_contractor(old_clean)
    if existing_contractor:
        c_map = get_projects_contractor_map()
        c_map = {
            k: v
            for k, v in c_map.items()
            if " ".join(str(k or "").split()).strip().lower() not in (old_low, new_low)
        }
        c_map[new_clean] = existing_contractor
        st.session_state["agr_project_contractors"] = c_map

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
    """Remove a project name from the Projects list (and its AFE entry) without deleting any saved Work Orders."""
    target = " ".join(str(name or "").split()).strip()
    if not target:
        return False, "لم يتم تحديد مشروع للحذف."
    cur = get_projects_list()
    target_low = target.lower()
    new_list = [p for p in cur if p.lower() != target_low]
    if len(new_list) == len(cur):
        return False, f"المشروع '{target}' غير موجود في القائمة."
    afes = get_projects_afe_map()
    afes = {
        k: v
        for k, v in afes.items()
        if " ".join(str(k or "").split()).strip().lower() != target_low
    }
    st.session_state["agr_project_afes"] = afes
    c_map = get_projects_contractor_map()
    c_map = {
        k: v
        for k, v in c_map.items()
        if " ".join(str(k or "").split()).strip().lower() != target_low
    }
    st.session_state["agr_project_contractors"] = c_map
    persist_projects_list(new_list)
    return True, f"تم حذف المشروع '{target}' من قائمة المشاريع (أوامر العمل السابقة محفوظة كما هي)."


# ═════════════════════════════════════════════════════════════════════════════
# Backup & Restore JSON Helpers
# ═════════════════════════════════════════════════════════════════════════════

def build_wo_backup_json(
    history: List[Dict[str, Any]],
    projects: Optional[List[str]] = None,
    project_afes: Optional[Dict[str, Any]] = None,
    project_contractors: Optional[Dict[str, Any]] = None,
) -> bytes:
    """Serialize Work Orders, Projects list, Project AFEs, and Project Contractors into a versioned UTF-8 JSON backup file."""
    migrated = migrate_wo_history(history)
    proj_list = normalize_project_names(projects if projects is not None else get_projects_list())
    afe_map = normalize_project_afes(
        project_afes if project_afes is not None else get_projects_afe_map(),
        valid_projects=proj_list,
    )
    contractor_map = normalize_project_contractors(
        project_contractors if project_contractors is not None else get_projects_contractor_map(),
        valid_projects=proj_list,
    )
    payload = {
        "format": WO_BACKUP_FORMAT,
        "schema_version": WO_SCHEMA_VERSION,
        "exported_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "count": len(migrated),
        "projects": proj_list,
        "project_afes": afe_map,
        "project_contractors": contractor_map,
        "work_orders": migrated,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


def parse_wo_backup_json_with_projects_and_afes(
    raw_bytes: bytes,
) -> Tuple[List[Dict[str, Any]], List[str], Dict[str, float], str]:
    """
    Parse an uploaded JSON backup file and return `(records, projects, project_afes, error_msg)`.
    Backward-compatible with older backups that did not include `projects` or `project_afes`.
    """
    try:
        text = raw_bytes.decode("utf-8-sig")
        data = json.loads(text)
    except Exception as exc:
        return [], [], {}, f"Invalid JSON file: {exc}"

    if isinstance(data, dict):
        if isinstance(data.get("work_orders"), list):
            records = migrate_wo_history(data["work_orders"])
            raw_projs = data.get("projects")
            if isinstance(raw_projs, list):
                projects = normalize_project_names(raw_projs + extract_projects_from_history(records))
            else:
                projects = extract_projects_from_history(records)
            afes = normalize_project_afes(data.get("project_afes"), valid_projects=projects)
            return records, projects, afes, ""
        # Also tolerate a single Work Order dict
        if "wo_number" in data and isinstance(data.get("items"), list):
            single = migrate_wo_record(data)
            recs = [single] if single else []
            return recs, extract_projects_from_history(recs), {}, ""
        return [], [], {}, "JSON object does not contain a valid 'work_orders' list."

    if isinstance(data, list):
        records = migrate_wo_history(data)
        return records, extract_projects_from_history(records), {}, ""

    return [], [], {}, "Unsupported JSON structure. Expected a Work Orders backup file."


def parse_wo_backup_json_with_projects(
    raw_bytes: bytes,
) -> Tuple[List[Dict[str, Any]], List[str], str]:
    """
    Parse an uploaded JSON backup file and return `(records, projects, error_msg)`.
    Backward-compatible with older backups that did not include a `projects` key.
    """
    records, projects, _afes, err = parse_wo_backup_json_with_projects_and_afes(raw_bytes)
    return records, projects, err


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
        "location": clean_cell_str(rec.get("location", "")),
        "type": clean_cell_str(rec.get("type") or rec.get("classification") or ""),
        "duration": clean_cell_str(rec.get("duration", "")),
        "work_description": str(rec.get("work_description", "") or "").strip(),
        "actual_work_order_value": parse_actual_wo_value(rec.get("actual_work_order_value")),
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
                hydrated_projs = normalize_project_names(raw_projects)
            else:
                hydrated_projs = extract_projects_from_history(migrated)
            st.session_state["agr_projects_list"] = hydrated_projs

            # Hydrate saved Project AFEs map (backward-compatible if missing)
            raw_afes = payload.get("project_afes")
            st.session_state["agr_project_afes"] = normalize_project_afes(
                raw_afes if isinstance(raw_afes, dict) else {},
                valid_projects=hydrated_projs,
            )

            # Hydrate saved Project Contractors map (backward-compatible if missing)
            raw_contractors = payload.get("project_contractors")
            st.session_state["agr_project_contractors"] = normalize_project_contractors(
                raw_contractors if isinstance(raw_contractors, dict) else {},
                valid_projects=hydrated_projs,
            )

            st.session_state["agr_wo_ls_hydrated"] = True
            st.session_state["agr_wo_ls_available"] = bool(payload.get("ls_available", True))
            st.session_state["_wo_one_time_purge_checked"] = WO_ONE_TIME_PURGE_TOKEN

            if bool(payload.get("one_time_purged", False)):
                st.session_state["agr_wo_mgr_pending_del_rec"] = None
                st.session_state["agr_wo_mgr_preview_rec"] = None
                st.session_state["opened_wo_key"] = None
                st.session_state["wo_lifecycle_mode"] = "create"
                st.session_state["manager_edit_wo_id"] = ""
                st.session_state["_agr_reset_wo_mgr_select"] = True
                st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(migrated)
            else:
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
    if "agr_project_afes" not in st.session_state or not isinstance(st.session_state["agr_project_afes"], dict):
        st.session_state["agr_project_afes"] = {}
    if "agr_project_contractors" not in st.session_state or not isinstance(st.session_state["agr_project_contractors"], dict):
        st.session_state["agr_project_contractors"] = {}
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
          var PURGE_KEY = {json.dumps(WO_ONE_TIME_PURGE_KEY)};
          var PURGE_TOKEN = {json.dumps(WO_ONE_TIME_PURGE_TOKEN)};

          function readLocalStorage() {{
            try {{
              var store = (window.parent && window.parent.localStorage) ? window.parent.localStorage : window.localStorage;
              var raw = store.getItem(STORAGE_KEY);
              var res = {{ ls_available: true, records: [], has_projects_key: false, projects: [], project_afes: {{}}, project_contractors: {{}}, one_time_purged: false }};
              if (raw) {{
                var parsed = JSON.parse(raw);
                if (Array.isArray(parsed)) {{
                  res.records = parsed;
                }} else if (parsed && Array.isArray(parsed.work_orders)) {{
                  var hasP = Object.prototype.hasOwnProperty.call(parsed, 'projects') && Array.isArray(parsed.projects);
                  var afesObj = (parsed.project_afes && typeof parsed.project_afes === 'object' && !Array.isArray(parsed.project_afes)) ? parsed.project_afes : {{}};
                  var contractorsObj = (parsed.project_contractors && typeof parsed.project_contractors === 'object' && !Array.isArray(parsed.project_contractors)) ? parsed.project_contractors : {{}};
                  res.records = parsed.work_orders;
                  res.has_projects_key = hasP;
                  res.projects = hasP ? parsed.projects : [];
                  res.project_afes = afesObj;
                  res.project_contractors = contractorsObj;
                }}
              }}
              // Strictly one-time purge of saved Work Orders (preserving Projects, AFEs & Contractors)
              if (store.getItem(PURGE_KEY) !== PURGE_TOKEN) {{
                var cleanedEnv = {{
                  format: {json.dumps(WO_BACKUP_FORMAT)},
                  schema_version: {int(WO_SCHEMA_VERSION)},
                  updated_at: new Date().toISOString(),
                  projects: res.projects,
                  project_afes: res.project_afes,
                  project_contractors: res.project_contractors,
                  work_orders: []
                }};
                store.setItem(STORAGE_KEY, JSON.stringify(cleanedEnv));
                store.setItem(PURGE_KEY, PURGE_TOKEN);
                res.records = [];
                res.has_projects_key = true;
                res.one_time_purged = true;
              }}
              return res;
            }} catch (err) {{
              console.warn('WO localStorage read error:', err);
              return {{ ls_available: false, records: [], has_projects_key: false, projects: [], project_afes: {{}}, project_contractors: {{}}, one_time_purged: false }};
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
                projects: res.projects,
                project_afes: res.project_afes,
                project_contractors: res.project_contractors,
                one_time_purged: res.one_time_purged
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

    # Case 1b: Already-hydrated open tab -> execute one-time purge once if not yet marked in localStorage
    if st.session_state.get("_wo_one_time_purge_checked") != WO_ONE_TIME_PURGE_TOKEN:
        st.session_state["_wo_one_time_purge_checked"] = WO_ONE_TIME_PURGE_TOKEN
        purge_once_js = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
        <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
        <script>
        (function() {{
          try {{
            var store = (window.parent && window.parent.localStorage) ? window.parent.localStorage : window.localStorage;
            var STORAGE_KEY = {json.dumps(WO_STORAGE_KEY)};
            var INPUT_LABEL = {json.dumps(WO_BRIDGE_INPUT_KEY)};
            var PURGE_KEY = {json.dumps(WO_ONE_TIME_PURGE_KEY)};
            var PURGE_TOKEN = {json.dumps(WO_ONE_TIME_PURGE_TOKEN)};
            if (store.getItem(PURGE_KEY) === PURGE_TOKEN) return;

            var projects = [];
            var project_afes = {{}};
            var raw = store.getItem(STORAGE_KEY);
            if (raw) {{
              var parsed = JSON.parse(raw);
              if (parsed && !Array.isArray(parsed)) {{
                if (Array.isArray(parsed.projects)) projects = parsed.projects;
                if (parsed.project_afes && typeof parsed.project_afes === 'object' && !Array.isArray(parsed.project_afes)) {{
                  project_afes = parsed.project_afes;
                }}
              }}
            }}
            var cleanedEnv = {{
              format: {json.dumps(WO_BACKUP_FORMAT)},
              schema_version: {int(WO_SCHEMA_VERSION)},
              updated_at: new Date().toISOString(),
              projects: projects,
              project_afes: project_afes,
              work_orders: []
            }};
            store.setItem(STORAGE_KEY, JSON.stringify(cleanedEnv));
            store.setItem(PURGE_KEY, PURGE_TOKEN);

            var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
            var input = pDoc.querySelector('input[aria-label="' + INPUT_LABEL + '"]');
            if (input) {{
              var payload = JSON.stringify({{
                action: 'hydrate',
                nonce: Date.now(),
                ls_available: true,
                records: [],
                has_projects_key: true,
                projects: projects,
                project_afes: project_afes,
                one_time_purged: true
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
            }}
          }} catch (err) {{
            console.warn('WO one-time purge error:', err);
          }}
        }})();
        </script></body></html>"""
        render_html_iframe(purge_once_js, height=1, width=1, hidden=True)

    # Case 2: Python mutated agr_wo_history -> persist immediately to browser localStorage
    if st.session_state.get("agr_wo_ls_needs_write", False):
        st.session_state["agr_wo_ls_needs_write"] = False
        write_seq = int(st.session_state.get("agr_wo_ls_write_seq", 0))
        _norm_projs = normalize_project_names(st.session_state.get("agr_projects_list", []))
        envelope = {
            "format": WO_BACKUP_FORMAT,
            "schema_version": WO_SCHEMA_VERSION,
            "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "projects": _norm_projs,
            "project_afes": normalize_project_afes(
                st.session_state.get("agr_project_afes", {}),
                valid_projects=_norm_projs,
            ),
            "project_contractors": normalize_project_contractors(
                st.session_state.get("agr_project_contractors", {}),
                valid_projects=_norm_projs,
            ),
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
