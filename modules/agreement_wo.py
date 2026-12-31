"""
modules/agreement_wo.py
Petromaint Agreement and Work Orders {CSA}
==========================================
Standalone Streamlit interface extracted from Module 16 (Integrated Survey & Cost Estimated Table).
Features:
- Automated Excel-to-JSON Sync with MD5 & Diff Change Detection
- Strict Excel Header Validation with Warning Modal & Audio Alert
- Smart Live Search, Category Filter & Resizable LTR Interactive BOQ-Style Table
- Work Order Generation Form with AI Translation & Proofreading Assistant
- Professional Arabic RTL Excel Export (openpyxl)
- Persistent Work Order History Log & Cumulative Consumed Quantities
"""

from __future__ import annotations

import copy
import datetime
from decimal import Decimal
import hashlib
import html
import inspect
import io
import json
import math
import os
import re
import time
from typing import Any, Dict, List, Optional

import pandas as pd
import streamlit as st

from utils.ai_assistant import GEMINI_WO_MODELS, call_wo_ai_assistant
from utils.excel_sync import (
    DEFAULT_EXCEL_PATH,
    FORBIDDEN_UPLOAD_COLS,
    JSON_CACHE_PATH,
    UPLOAD_META_PATH,
    build_unique_key_map,
    check_wo_backdated,
    check_wo_number_uniqueness,
    clean_cell_str,
    clean_exact_dataframe,
    clean_float,
    compute_file_md5,
    ensure_data_dir,
    export_detailed_cost_to_excel,
    export_detailed_cost_to_pdf,
    export_filtered_wos_to_excel,
    export_filtered_wos_to_pdf,
    export_wo_to_excel,
    export_wo_to_pdf,
    format_wo_number_canonical,
    is_uploaded_file_synced,
    load_upload_meta,
    normalize_wo_number_canonical,
    parse_wo_number_segments,
    predict_next_wo_segments,
    resolve_column_roles,
    save_upload_meta,
    suggest_next_wo_number,
    sync_agreement_excel,
    validate_uploaded_excel_headers,
    validate_wo_segment_inputs,
)
from utils.iframe_helper import render_html_iframe
from utils.sound_alert import play_warning_sound
from utils.wo_storage import (
    WO_SCHEMA_VERSION,
    add_project_name,
    build_wo_backup_json,
    delete_project_name,
    extract_projects_from_history,
    format_actual_wo_value,
    format_afe_value,
    get_project_afe,
    get_project_contractor,
    get_projects_afe_map,
    get_projects_contractor_map,
    get_projects_list,
    get_wo_history,
    merge_wo_histories,
    migrate_wo_record,
    mount_wo_local_storage_bridge,
    normalize_project_afes,
    normalize_project_names,
    parse_actual_wo_value,
    parse_afe_value,
    parse_wo_backup_json_with_projects,
    parse_wo_backup_json_with_projects_and_afes,
    persist_project_afes,
    persist_project_contractors,
    persist_projects_list,
    persist_wo_history,
    rename_project_name,
    update_project_details,
    validate_actual_wo_input,
    validate_contractor_name,
)


_EXPANDER_SUPPORTS_ON_CHANGE = "on_change" in inspect.signature(st.expander).parameters
_BTN_STRETCH_KWARGS: Dict[str, Any] = (
    {"width": "stretch"}
    if "width" in inspect.signature(st.button).parameters
    else {"use_container_width": True}
)
_DF_STRETCH_KWARGS: Dict[str, Any] = (
    {"width": "stretch"}
    if "width" in inspect.signature(st.dataframe).parameters
    else {"use_container_width": True}
)


def format_num(value: Any, decimals: int = 2, default: str = "0.00") -> str:
    """Format any numeric value with thousands/millions commas and fixed decimals (e.g. 1,250,400.50)."""
    if value is None:
        return default
    try:
        if isinstance(value, bool):
            return default
        if isinstance(value, Decimal):
            num = float(value)
        elif isinstance(value, (int, float)):
            num = float(value)
        else:
            raw = str(value).strip().replace(",", "")
            if not raw:
                return default
            num = float(raw)
        if not math.isfinite(num):
            return default
        dec = max(0, int(decimals))
        return f"{num:,.{dec}f}"
    except Exception:
        return default


def format_int(value: Any, default: str = "0") -> str:
    """Format pure integer counts with thousands/millions commas (e.g. 1,250)."""
    if value is None:
        return default
    try:
        if isinstance(value, bool):
            return default
        if isinstance(value, Decimal):
            num = float(value)
        elif isinstance(value, (int, float)):
            num = float(value)
        else:
            raw = str(value).strip().replace(",", "")
            if not raw:
                return default
            num = float(raw)
        if not math.isfinite(num):
            return default
        return f"{int(round(num)):,}"
    except Exception:
        return default


# ═════════════════════════════════════════════════════════════════════════════
# Session-State Callbacks
# ═════════════════════════════════════════════════════════════════════════════

def _detect_text_dir(text: str) -> str:
    """Return 'rtl' if text is predominantly Arabic, else 'ltr' (strict whole-paragraph direction)."""
    s = str(text or "")
    ar_cnt = len(re.findall(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]", s))
    en_cnt = len(re.findall(r"[A-Za-z]", s))
    if ar_cnt > 0 and ar_cnt >= en_cnt:
        return "rtl"
    return "ltr"


def _bind_work_desc_auto_bidi(
    current_value: str,
    widget_key: str = "agr_wo_work_desc",
) -> None:
    """
    Strictly enforce:
    - Single-line compact starting height (40px) with smooth wrapping and auto-growing vertical height
      (`field-sizing: content` + JS `scrollHeight` fallback).
    - Real-time `dir="auto"` whole-paragraph alignment: LTR (left-aligned) for English,
      RTL (right-aligned) for Arabic, on every keystroke and after programmatic updates.
    """
    w_key = str(widget_key or "agr_wo_work_desc").strip()
    init_dir = _detect_text_dir(current_value)
    init_align = "right" if init_dir == "rtl" else "left"
    just_applied = bool(
        w_key == "agr_wo_work_desc"
        and st.session_state.pop("_agr_wo_desc_just_applied", False)
    )
    sync_token = f"{w_key}_{init_dir}_{len(str(current_value or ''))}_{'1' if just_applied else '0'}"

    st.markdown(
        f"""
        <style>
        .st-key-{w_key} [data-baseweb="textarea"],
        div[class*="st-key-{w_key}"] [data-baseweb="textarea"] {{
            width: 100% !important;
            max-width: 100% !important;
            min-width: 0 !important;
            min-height: 40px !important;
            height: auto !important;
            box-sizing: border-box !important;
        }}
        .st-key-{w_key} textarea,
        div[class*="st-key-{w_key}"] textarea {{
            direction: {init_dir} !important;
            text-align: {init_align} !important;
            unicode-bidi: isolate !important;
            width: 100% !important;
            max-width: 100% !important;
            min-width: 0 !important;
            min-height: 40px !important;
            height: 40px;
            line-height: 1.45 !important;
            padding: 8px 12px !important;
            overflow-x: hidden !important;
            overflow-y: hidden !important;
            resize: none !important;
            white-space: pre-wrap !important;
            overflow-wrap: anywhere !important;
            word-break: break-word !important;
            field-sizing: content;
            box-sizing: border-box !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )
    w_key_json = json.dumps(w_key, ensure_ascii=False)
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- sync:{sync_token} -->
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var W_KEY = {w_key_json};
        var INIT_DIR = "{init_dir}";
        var JUST_APPLIED = {"true" if just_applied else "false"};
        var AR_RE = /[\\u0600-\\u06FF\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF]/g;
        var EN_RE = /[A-Za-z]/g;

        function detectDir(val) {{
          var s = String(val || '');
          var arMatches = s.match(AR_RE);
          var enMatches = s.match(EN_RE);
          var arCnt = arMatches ? arMatches.length : 0;
          var enCnt = enMatches ? enMatches.length : 0;
          if (arCnt > 0 && arCnt >= enCnt) return 'rtl';
          return 'ltr';
        }}

        function autoGrow(ta) {{
          if (!ta) return;
          ta.style.setProperty('height', '40px', 'important');
          var sh = ta.scrollHeight || 40;
          ta.style.setProperty('height', Math.max(40, sh) + 'px', 'important');
        }}

        function applyDir(ta, forcedDir) {{
          if (!ta) return;
          var d = forcedDir || detectDir(ta.value);
          var align = (d === 'rtl') ? 'right' : 'left';
          ta.setAttribute('dir', 'auto');
          ta.style.setProperty('direction', d, 'important');
          ta.style.setProperty('text-align', align, 'important');
          ta.style.setProperty('unicode-bidi', 'isolate', 'important');
          autoGrow(ta);
        }}

        function findTextarea() {{
          var ta = pDoc.querySelector('.st-key-' + W_KEY + ' textarea');
          if (ta) return ta;
          if (W_KEY === 'agr_wo_work_desc') {{
            var all = pDoc.querySelectorAll('textarea');
            for (var i = 0; i < all.length; i++) {{
              var lbl = (all[i].getAttribute('aria-label') || '');
              if (lbl.indexOf('Work Description / Scope of Work') !== -1) return all[i];
            }}
          }}
          return null;
        }}

        function attach() {{
          var ta = findTextarea();
          if (!ta) return false;
          applyDir(ta, JUST_APPLIED ? INIT_DIR : null);
          if (JUST_APPLIED) {{
            try {{
              ta.focus({{ preventScroll: true }});
              ta.setSelectionRange(0, 0);
            }} catch (e) {{}}
            setTimeout(function() {{
              applyDir(ta, INIT_DIR);
            }}, 80);
          }}
          if (ta.dataset.agrAutoBidiBound !== W_KEY) {{
            ta.dataset.agrAutoBidiBound = W_KEY;
            var handler = function() {{ applyDir(ta, null); }};
            ta.addEventListener('input', handler, true);
            ta.addEventListener('keyup', handler, true);
            ta.addEventListener('paste', function() {{ setTimeout(handler, 0); }}, true);
            ta.addEventListener('change', handler, true);
          }}
          return true;
        }}

        if (!attach()) {{
          var tries = 0;
          var timer = setInterval(function() {{
            tries++;
            if (attach() || tries > 25) clearInterval(timer);
          }}, 120);
        }}
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(js_code, height=1, width=1, hidden=True)


def _bind_text_input_auto_bidi(
    current_value: str,
    widget_key: str,
) -> None:
    """
    Real-time bidirectional alignment for a single-line st.text_input:
    - English text -> LTR (left-aligned)
    - Arabic text  -> RTL (right-aligned)
    Updates immediately on every keystroke, paste, and programmatic hydration.
    """
    w_key = str(widget_key or "").strip()
    if not w_key:
        return
    init_dir = _detect_text_dir(current_value)
    init_align = "right" if init_dir == "rtl" else "left"
    sync_token = f"{w_key}_{init_dir}_{len(str(current_value or ''))}"

    st.markdown(
        f"""
        <style>
        .st-key-{w_key} input,
        div[class*="st-key-{w_key}"] input {{
            direction: {init_dir} !important;
            text-align: {init_align} !important;
            unicode-bidi: isolate !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )
    w_key_json = json.dumps(w_key, ensure_ascii=False)
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- sync:{sync_token} -->
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var W_KEY = {w_key_json};
        var AR_RE = /[\\u0600-\\u06FF\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF]/g;
        var EN_RE = /[A-Za-z]/g;

        function detectDir(val) {{
          var s = String(val || '');
          var arMatches = s.match(AR_RE);
          var enMatches = s.match(EN_RE);
          var arCnt = arMatches ? arMatches.length : 0;
          var enCnt = enMatches ? enMatches.length : 0;
          if (arCnt > 0 && arCnt >= enCnt) return 'rtl';
          return 'ltr';
        }}

        function applyDir(inp) {{
          if (!inp) return;
          var d = detectDir(inp.value);
          var align = (d === 'rtl') ? 'right' : 'left';
          inp.setAttribute('dir', d);
          inp.style.setProperty('direction', d, 'important');
          inp.style.setProperty('text-align', align, 'important');
          inp.style.setProperty('unicode-bidi', 'isolate', 'important');
        }}

        function attach() {{
          var inp = pDoc.querySelector('.st-key-' + W_KEY + ' input');
          if (!inp) return false;
          applyDir(inp);
          if (inp.dataset.agrInputAutoBidiBound !== W_KEY) {{
            inp.dataset.agrInputAutoBidiBound = W_KEY;
            var handler = function() {{ applyDir(inp); }};
            inp.addEventListener('input', handler, true);
            inp.addEventListener('keyup', handler, true);
            inp.addEventListener('paste', function() {{ setTimeout(handler, 0); }}, true);
            inp.addEventListener('change', handler, true);
          }}
          return true;
        }}

        if (!attach()) {{
          var tries = 0;
          var timer = setInterval(function() {{
            tries++;
            if (attach() || tries > 25) clearInterval(timer);
          }}, 120);
        }}
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(js_code, height=1, width=1, hidden=True)


def _apply_wo_ai_proposal(proposal_text: str) -> None:
    """Populate Work Description with the chosen AI proposal."""
    st.session_state["agr_wo_work_desc"] = str(proposal_text or "")
    st.session_state["agr_wo_ai_applied_notice"] = "✅ Proposal applied to Work Description / Scope of Work."


def _clear_wo_ai_proposals() -> None:
    """Clear stored AI translation/refinement proposals and status banners."""
    st.session_state["agr_wo_ai_proposals"] = []
    st.session_state["agr_wo_ai_mode"] = ""
    st.session_state["agr_wo_ai_error"] = ""
    st.session_state["agr_wo_ai_applied_notice"] = ""
    st.session_state["wo_ai_modal_open"] = False


def _get_active_cost_plus_items(cp_items: Optional[List[Dict[str, Any]]]) -> List[Dict[str, Any]]:
    """Return Cost Plus rows that have non-empty Description, Quantity > 0, and Unit Cost / Rate > 0 (Total > 0)."""
    active: List[Dict[str, Any]] = []
    for cp in (cp_items or []):
        if not isinstance(cp, dict):
            continue
        desc = str(cp.get("Description") or "").strip()
        qty = round(clean_float(cp.get("Quantity", 0.0), 0.0), 2)
        rate = round(clean_float(cp.get("Unit_Cost", 0.0), 0.0), 2)
        tot = round(qty * rate, 2)
        if desc and qty > 0.0 and rate > 0.0 and tot > 0.0:
            active.append(cp)
    return active


def _execute_clear_all_cost_plus() -> None:
    """Clear all Cost Plus rows and reset `agr_cost_plus_count` to 0 safely before widget instantiation."""
    cur_count = int(st.session_state.get("agr_cost_plus_count", 0))
    field_prefixes = (
        "agr_cp_desc_",
        "cost_plus_unit_",
        "agr_cp_qty_",
        "agr_cp_rate_",
        "cp_dlg_desc_",
        "cp_dlg_unit_",
        "cp_dlg_qty_",
        "cp_dlg_rate_",
    )
    for j in range(1, max(cur_count, 50) + 1):
        for prefix in field_prefixes:
            st.session_state.pop(f"{prefix}{j}", None)
    st.session_state.pop("cp_dlg_count", None)
    st.session_state["agr_cost_plus_count"] = 0
    st.session_state["agr_cost_plus_items"] = []
    st.session_state["_cp_dlg_force_rehydrate"] = True
    st.session_state["_agr_prev_active_cp_indices"] = set()
    st.session_state["pending_delete_cost_plus_idx"] = None
    st.session_state["play_delete_cost_plus_beep"] = False


def _process_agr_cart_sync() -> None:
    """Process incoming JSON cart/draft updates dispatched from the Agreement & Work Order tables."""
    raw = str(st.session_state.get("agr_cart_sync_payload", "") or "").strip()
    if not raw:
        return
    try:
        payload = json.loads(raw)
        if not isinstance(payload, dict):
            return

        action = str(payload.get("action") or "").strip()

        if action == "clear_all_selection":
            st.session_state["pending_delete_action"] = "clear_all_selection"
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["pending_delete_agr_rk"] = None
            st.session_state["play_delete_cost_plus_beep"] = True
            return

        if action == "remove_cost_plus_item":
            try:
                cp_idx = int(payload.get("cp_idx") or 0)
            except (TypeError, ValueError):
                cp_idx = 0
            if cp_idx >= 1:
                _request_delete_cost_plus(cp_idx)
                st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
            return

        if action == "update_woi_qty_draft":
            edits_in = payload.get("edits")
            snap_rows = st.session_state.get("wo_items_snapshot") or []
            if isinstance(edits_in, dict) and isinstance(snap_rows, list):
                new_draft: List[Dict[str, Any]] = []
                for s_row in snap_rows:
                    d_copy = copy.deepcopy(s_row)
                    rid = str(d_copy.get("_row_id", ""))
                    if rid in edits_in and edits_in[rid] is not None:
                        d_qty = round(max(0.0, clean_float(edits_in[rid], d_copy.get("Quantity", 0.0))), 2)
                    else:
                        d_qty = round(clean_float(d_copy.get("Quantity", 0.0), 0.0), 2)
                    u_price = round(clean_float(d_copy.get("Unit Price", 0.0), 0.0), 2)
                    d_copy["Quantity"] = d_qty
                    d_copy["Total Price"] = round(d_qty * u_price, 2)
                    new_draft.append(d_copy)
                st.session_state["wo_items_draft"] = new_draft
                has_edits, _ = _detect_pending_qty_edits(snap_rows, new_draft)
                st.session_state["has_pending_qty_edits"] = has_edits
                st.session_state["show_woi_qty_confirm_popup"] = bool(has_edits)
                st.session_state["play_woi_qty_confirm_beep"] = bool(has_edits)
            return

        if action == "commit_woi_qty_edits":
            edits_in = payload.get("edits")
            snap_rows = st.session_state.get("wo_items_snapshot") or []
            if isinstance(snap_rows, list) and snap_rows:
                draft_to_commit: List[Dict[str, Any]] = []
                for s_row in snap_rows:
                    d_copy = copy.deepcopy(s_row)
                    rid = str(d_copy.get("_row_id", ""))
                    if isinstance(edits_in, dict) and rid in edits_in and edits_in[rid] is not None:
                        d_qty = round(max(0.0, clean_float(edits_in[rid], d_copy.get("Quantity", 0.0))), 2)
                    else:
                        d_qty = round(clean_float(d_copy.get("Quantity", 0.0), 0.0), 2)
                    u_price = round(clean_float(d_copy.get("Unit Price", 0.0), 0.0), 2)
                    d_copy["Quantity"] = d_qty
                    d_copy["Total Price"] = round(d_qty * u_price, 2)
                    draft_to_commit.append(d_copy)
                changed_cnt = _commit_wo_items_draft_quantities(draft_to_commit)
                if changed_cnt > 0:
                    show_success_banner("تم حفظ تعديلات الكميات في بنود أمر العمل بنجاح", scope="screen")
            return

        if action == "cancel_woi_qty_edits":
            _cancel_wo_items_draft_quantities()
            return

        if action == "update_mgr_qty_draft":
            edits_in = payload.get("edits")
            snap_items = st.session_state.get("manager_qty_snapshot") or []
            if isinstance(edits_in, dict) and isinstance(snap_items, list):
                new_draft: List[Dict[str, Any]] = []
                for idx_m, s_it in enumerate(snap_items):
                    d_it = copy.deepcopy(s_it)
                    k_str = str(idx_m)
                    if k_str in edits_in and edits_in[k_str] is not None:
                        d_q = round(max(0.0, clean_float(edits_in[k_str], d_it.get("W.O Qty", 0.0))), 2)
                    else:
                        d_q = round(clean_float(d_it.get("W.O Qty", 0.0), 0.0), 2)
                    u_p = round(clean_float(d_it.get("Unit_Price", 0.0), 0.0), 2)
                    d_it["W.O Qty"] = d_q
                    d_it["Total_Price"] = round(d_q * u_p, 2)
                    new_draft.append(d_it)
                st.session_state["manager_qty_draft"] = new_draft
            return

        if action == "open_mgr_qty_confirm_popup":
            edits_in = payload.get("edits")
            snap_items = st.session_state.get("manager_qty_snapshot") or []
            if isinstance(snap_items, list) and snap_items:
                new_draft: List[Dict[str, Any]] = []
                for idx_m, s_it in enumerate(snap_items):
                    d_it = copy.deepcopy(s_it)
                    k_str = str(idx_m)
                    if isinstance(edits_in, dict) and k_str in edits_in and edits_in[k_str] is not None:
                        d_q = round(max(0.0, clean_float(edits_in[k_str], d_it.get("W.O Qty", 0.0))), 2)
                    else:
                        d_q = round(clean_float(d_it.get("W.O Qty", 0.0), 0.0), 2)
                    u_p = round(clean_float(d_it.get("Unit_Price", 0.0), 0.0), 2)
                    d_it["W.O Qty"] = d_q
                    d_it["Total_Price"] = round(d_q * u_p, 2)
                    new_draft.append(d_it)
                st.session_state["manager_qty_draft"] = new_draft
                has_ed, _ = _detect_manager_qty_edits(snap_items, new_draft)
                if has_ed:
                    st.session_state["show_mgr_qty_confirm_popup"] = True
                    st.session_state["play_mgr_qty_confirm_beep"] = True
                    st.session_state["_agr_pin_wo_mgr_scroll"] = True
            return

        if action == "exit_mgr_qty_edit":
            _exit_manager_qty_edit_mode()
            return

        if action == "request_delete_mgr_item":
            snap_items = st.session_state.get("manager_qty_snapshot") or []
            try:
                del_idx_m = int(payload.get("idx"))
            except (TypeError, ValueError):
                del_idx_m = -1
            if isinstance(snap_items, list) and 0 <= del_idx_m < len(snap_items):
                st.session_state["pending_delete_mgr_item_idx"] = del_idx_m
                st.session_state["pending_delete_cost_plus_idx"] = None
                st.session_state["pending_delete_agr_rk"] = None
                st.session_state["pending_delete_action"] = None
                st.session_state["play_delete_cost_plus_beep"] = True
                st.session_state["_agr_pin_wo_mgr_scroll"] = True
            return

        _is_mgr_agr_popup = (
            str(st.session_state.get("agr_popup_target_mode") or "create") == "manage_edit"
            and str(st.session_state.get("wo_lifecycle_mode") or "create") == "manage_edit"
            and bool(str(st.session_state.get("manager_edit_wo_id") or "").strip())
        )

        # Merge any in-progress draft inputs from other rows so user entries persist across reruns
        drafts_in = payload.get("drafts")
        if isinstance(drafts_in, dict):
            draft_state: Dict[str, Dict[str, Any]] = {}
            for drk, dinfo in drafts_in.items():
                if not isinstance(dinfo, dict):
                    continue
                d_pcol = str(dinfo.get("selected_price_col") or "").strip()
                d_qty = round(clean_float(dinfo.get("qty", 0.0), 0.0), 2)
                if d_pcol or d_qty > 0:
                    draft_state[str(drk)] = {
                        "selected_price_col": d_pcol,
                        "qty": d_qty,
                    }
            if _is_mgr_agr_popup:
                st.session_state["mgr_agr_draft"] = draft_state
            else:
                st.session_state["agr_draft"] = draft_state

        cart: Dict[str, Dict[str, Any]] = dict(st.session_state.get("agr_cart", {}))
        draft: Dict[str, Dict[str, Any]] = dict(st.session_state.get("agr_draft", {}))
        lookup: Dict[str, Dict[str, Any]] = st.session_state.get("agr_row_lookup", {})

        if action == "add_item":
            rk = str(payload.get("rk") or "").strip()
            sel_price_col = str(payload.get("selected_price_col") or "").strip()
            qty_val = round(clean_float(payload.get("qty", 0.0), 0.0), 2)
            if not rk or not sel_price_col or qty_val <= 0:
                return

            if _is_mgr_agr_popup:
                mgr_wo_id = str(st.session_state.get("manager_edit_wo_id") or "").strip()
                base_item = lookup.get(rk, {})
                prices_map = base_item.get("prices", {}) if isinstance(base_item, dict) else {}
                u_price = round(clean_float(prices_map.get(sel_price_col, base_item.get("Unit_Price", 0.0)), 0.0), 2)
                tot_val = round(qty_val * u_price, 2)
                new_wo_item = {
                    "Source": "Agreement",
                    "Item_Code": clean_cell_str(base_item.get("Item_Code", rk)),
                    "Description": clean_cell_str(base_item.get("Description", "")),
                    "Unit": clean_cell_str(base_item.get("Unit", "")),
                    "Rate_Type": sel_price_col or "—",
                    "W.O Qty": qty_val,
                    "Unit_Price": u_price,
                    "Total_Price": tot_val,
                    "row_key": str(rk),
                }
                ok_up, changed_up = _upsert_agreement_item_in_manager_wo(mgr_wo_id, rk, new_wo_item)
                if ok_up and changed_up:
                    mgr_d = dict(st.session_state.get("mgr_agr_draft") or {})
                    mgr_d[rk] = {"selected_price_col": sel_price_col, "qty": qty_val}
                    st.session_state["mgr_agr_draft"] = mgr_d
                    _item_code = clean_cell_str(base_item.get("Item_Code", rk))
                    _item_desc = clean_cell_str(base_item.get("Description", ""))
                    _item_label = (
                        f"{_item_code} — {_item_desc}"
                        if (_item_code and _item_desc)
                        else (_item_desc or _item_code or rk)
                    )
                    if len(_item_label) > 95:
                        _item_label = _item_label[:92].rstrip() + "..."
                    show_success_banner(f"تم إضافة البند: {_item_label}", scope="screen")
                return

            base_item = lookup.get(rk, cart.get(rk, {}))
            prices_map = base_item.get("prices", {}) if isinstance(base_item, dict) else {}
            u_price = round(clean_float(prices_map.get(sel_price_col, base_item.get("Unit_Price", 0.0)), 0.0), 2)
            tot_val = round(qty_val * u_price, 2)

            existing = cart.get(rk)
            if (
                existing
                and str(existing.get("selected_price_col") or "") == sel_price_col
                and abs(round(clean_float(existing.get("qty", 0.0), 0.0), 2) - qty_val) < 0.005
            ):
                # Prevent duplicate accidental additions of the exact same item/rate/qty
                return

            cart[rk] = {
                "Item_Code": clean_cell_str(base_item.get("Item_Code", rk)),
                "Description": clean_cell_str(base_item.get("Description", "")),
                "Unit": clean_cell_str(base_item.get("Unit", "")),
                "Unit_Price": u_price,
                "selected_price_col": sel_price_col,
                "qty": qty_val,
                "Total_Price": tot_val,
            }
            draft[rk] = {
                "selected_price_col": sel_price_col,
                "qty": qty_val,
            }
            st.session_state["agr_cart"] = cart
            st.session_state["agr_draft"] = draft
            st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
            _item_code = clean_cell_str(base_item.get("Item_Code", rk))
            _item_desc = clean_cell_str(base_item.get("Description", ""))
            _item_label = (
                f"{_item_code} — {_item_desc}"
                if (_item_code and _item_desc)
                else (_item_desc or _item_code or rk)
            )
            if len(_item_label) > 95:
                _item_label = _item_label[:92].rstrip() + "..."
            show_success_banner(f"تم إضافة البند: {_item_label}", scope="screen")
            return

        if action == "remove_item":
            rk = str(payload.get("rk") or "").strip()
            if rk:
                if _is_mgr_agr_popup:
                    mgr_wo_id = str(st.session_state.get("manager_edit_wo_id") or "").strip()
                    snap_items = st.session_state.get("manager_qty_snapshot") or []
                    found_idx = _find_mgr_agreement_item_index_by_rk(snap_items, rk, lookup)
                    if found_idx >= 0:
                        if payload.get("confirm", False):
                            st.session_state["pending_delete_mgr_item_idx"] = found_idx
                            st.session_state["pending_delete_cost_plus_idx"] = None
                            st.session_state["pending_delete_agr_rk"] = None
                            st.session_state["pending_delete_action"] = None
                            st.session_state["play_delete_cost_plus_beep"] = True
                            st.session_state["_agr_pin_wo_mgr_scroll"] = True
                            return
                        _delete_item_from_manager_wo(mgr_wo_id, found_idx)
                        if payload.get("reset_draft", True):
                            mgr_d = dict(st.session_state.get("mgr_agr_draft") or {})
                            mgr_d.pop(rk, None)
                            st.session_state["mgr_agr_draft"] = mgr_d
                    return
                if payload.get("confirm", False):
                    st.session_state["pending_delete_agr_rk"] = rk
                    st.session_state["pending_delete_cost_plus_idx"] = None
                    st.session_state["play_delete_cost_plus_beep"] = True
                    return
                cart.pop(rk, None)
                if payload.get("reset_draft", True):
                    draft.pop(rk, None)
                st.session_state["agr_cart"] = cart
                st.session_state["agr_draft"] = draft
                st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
            return

        # Fallback legacy batch updates support
        updates = payload.get("updates")
        if isinstance(updates, dict):
            for rk, info in updates.items():
                if not isinstance(info, dict):
                    continue
                sel_price_col = str(info.get("selected_price_col") or "").strip()
                qty_val = round(clean_float(info.get("qty", 0.0), 0.0), 2)
                if sel_price_col and qty_val > 0:
                    base_item = lookup.get(rk, cart.get(rk, {}))
                    prices_map = base_item.get("prices", {}) if isinstance(base_item, dict) else {}
                    u_price = round(clean_float(prices_map.get(sel_price_col, base_item.get("Unit_Price", 0.0)), 0.0), 2)
                    cart[rk] = {
                        "Item_Code": clean_cell_str(base_item.get("Item_Code", rk)),
                        "Description": clean_cell_str(base_item.get("Description", "")),
                        "Unit": clean_cell_str(base_item.get("Unit", "")),
                        "Unit_Price": u_price,
                        "selected_price_col": sel_price_col,
                        "qty": qty_val,
                        "Total_Price": round(qty_val * u_price, 2),
                    }
                else:
                    cart.pop(rk, None)
            st.session_state["agr_cart"] = cart
    except Exception:
        pass
    finally:
        st.session_state["agr_cart_sync_payload"] = ""


# ═════════════════════════════════════════════════════════════════════════════
# Parent Viewport Modals & Toasts
# ═════════════════════════════════════════════════════════════════════════════

def _render_upload_error_modal(
    expected_cols: List[str],
    found_cols: List[str],
    diffs: List[str],
    filename: str,
    sheet_name: str,
) -> None:
    """Render a centered red warning modal in the parent viewport explaining header mismatches."""
    exp_json = json.dumps(expected_cols, ensure_ascii=False)
    found_json = json.dumps(found_cols, ensure_ascii=False)
    diffs_json = json.dumps(diffs, ensure_ascii=False)
    fname_json = json.dumps(str(filename or ""), ensure_ascii=False)
    sname_json = json.dumps(str(sheet_name or ""), ensure_ascii=False)

    modal_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var MODAL_ID = 'agr-upload-err-modal';
        var old = pDoc.getElementById(MODAL_ID);
        if (old) old.remove();

        var expectedCols = {exp_json};
        var foundCols = {found_json};
        var diffs = {diffs_json};
        var fileName = {fname_json};
        var sheetName = {sname_json};

        var backdrop = pDoc.createElement('div');
        backdrop.id = MODAL_ID;
        backdrop.style.cssText = 'position:fixed;inset:0;z-index:999999;background:rgba(0,0,0,0.62);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Tahoma,sans-serif;direction:ltr;';

        var card = pDoc.createElement('div');
        card.style.cssText = 'background:linear-gradient(145deg,#7f1d1d 0%,#450a0a 100%);border:2.5px solid #ef4444;border-radius:14px;max-width:650px;width:94%;color:#fef2f2;box-shadow:0 22px 60px rgba(239,68,68,0.48),0 0 0 1px rgba(254,202,202,0.22);overflow:hidden;';

        var hdr = pDoc.createElement('div');
        hdr.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:rgba(153,27,27,0.75);border-bottom:1.5px solid rgba(248,113,113,0.45);';
        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:16.5px;font-weight:900;color:#fecaca;letter-spacing:0.01em;';
        title.textContent = '⚠️ Excel Column Headers Mismatch — Upload Rejected';
        var closeX = pDoc.createElement('button');
        closeX.type = 'button';
        closeX.textContent = '✕';
        closeX.style.cssText = 'background:rgba(239,68,68,0.28);border:1.5px solid #f87171;color:#ffffff;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;';
        hdr.appendChild(title);
        hdr.appendChild(closeX);

        var body = pDoc.createElement('div');
        body.style.cssText = 'padding:16px 20px;font-size:14.5px;line-height:1.55;max-height:70vh;overflow-y:auto;';

        var meta = pDoc.createElement('div');
        meta.style.cssText = 'margin-bottom:12px;color:#fecaca;font-size:13.5px;font-weight:700;';
        meta.textContent = 'File: ' + fileName + (sheetName ? ('  |  Sheet: ' + sheetName) : '');
        body.appendChild(meta);

        function makeRow(lblText, items, badgeBg, badgeBdr, badgeClr) {{
          var wrap = pDoc.createElement('div');
          wrap.style.cssText = 'margin-bottom:10px;padding:9px 12px;border-radius:8px;background:rgba(0,0,0,0.28);border:1px solid rgba(248,113,113,0.32);';
          var lbl = pDoc.createElement('div');
          lbl.style.cssText = 'font-size:13px;font-weight:800;color:#fca5a5;margin-bottom:6px;';
          lbl.textContent = lblText;
          wrap.appendChild(lbl);
          var list = pDoc.createElement('div');
          list.style.cssText = 'display:flex;flex-wrap:wrap;gap:6px;';
          if (!items.length) {{
            var em = pDoc.createElement('span');
            em.style.cssText = 'font-size:13px;color:#cbd5e1;font-style:italic;';
            em.textContent = '(None found)';
            list.appendChild(em);
          }} else {{
            items.forEach(function(it, idx) {{
              var b = pDoc.createElement('span');
              b.style.cssText = 'padding:3px 9px;border-radius:6px;font-size:13px;font-weight:800;background:' + badgeBg + ';border:1px solid ' + badgeBdr + ';color:' + badgeClr + ';';
              b.textContent = (idx + 1) + '. ' + it;
              list.appendChild(b);
            }});
          }}
          wrap.appendChild(list);
          return wrap;
        }}

        body.appendChild(makeRow('Expected Column Headers (Exact Order):', expectedCols, 'rgba(16,185,129,0.22)', '#34d399', '#a7f3d0'));
        body.appendChild(makeRow('Uploaded Excel Column Headers:', foundCols, 'rgba(239,68,68,0.26)', '#f87171', '#fee2e2'));

        var diffBox = pDoc.createElement('div');
        diffBox.style.cssText = 'margin-top:10px;padding:10px 14px;border-radius:8px;background:rgba(0,0,0,0.35);border-left:4px solid #f87171;';
        var diffTitle = pDoc.createElement('div');
        diffTitle.style.cssText = 'font-size:14px;font-weight:900;color:#fde047;margin-bottom:6px;';
        diffTitle.textContent = 'Detected Differences:';
        diffBox.appendChild(diffTitle);
        var ul = pDoc.createElement('ul');
        ul.style.cssText = 'margin:0;padding-left:18px;font-size:14px;font-weight:700;color:#ffffff;';
        diffs.forEach(function(d) {{
          var li = pDoc.createElement('li');
          li.style.cssText = 'margin-bottom:4px;';
          li.textContent = d;
          ul.appendChild(li);
        }});
        diffBox.appendChild(ul);
        body.appendChild(diffBox);

        var note = pDoc.createElement('div');
        note.style.cssText = 'margin-top:12px;font-size:13.5px;font-weight:700;color:#fed7aa;';
        note.textContent = 'Please update the Excel file so it has ONLY the exact required columns in the exact order (no extra columns of any kind, and no "Required Quantity" or "Estimated cost" columns), then upload again.';
        body.appendChild(note);

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:12px 20px;background:rgba(0,0,0,0.25);border-top:1px solid rgba(248,113,113,0.30);display:flex;justify-content:flex-end;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'OK — I Will Fix the Excel File';
        okBtn.style.cssText = 'padding:8px 20px;border-radius:8px;border:1.5px solid #fca5a5;background:#dc2626;color:#ffffff;font-size:14.5px;font-weight:900;cursor:pointer;';
        footer.appendChild(okBtn);

        function closeModal() {{
          try {{ pDoc.removeEventListener('keydown', onKey); }} catch(e) {{}}
          try {{ backdrop.remove(); }} catch(e) {{}}
        }}
        function onKey(ev) {{ if (ev.key === 'Escape') closeModal(); }}

        closeX.addEventListener('click', closeModal);
        okBtn.addEventListener('click', closeModal);
        backdrop.addEventListener('click', function(ev) {{ if (ev.target === backdrop) closeModal(); }});
        pDoc.addEventListener('keydown', onKey);

        card.appendChild(hdr);
        card.appendChild(body);
        card.appendChild(footer);
        backdrop.appendChild(card);
        pDoc.body.appendChild(backdrop);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(modal_html, height=1, hidden=True)


def _render_upload_success_toast(filename: str, rows_count: int, sheet_name: str) -> None:
    """Render a centered green success panel for exactly 3 seconds in the parent viewport."""
    fname_json = json.dumps(str(filename or ""), ensure_ascii=False)
    sname_json = json.dumps(str(sheet_name or ""), ensure_ascii=False)

    toast_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var TOAST_ID = 'agr-upload-ok-toast';
        var old = pDoc.getElementById(TOAST_ID);
        if (old) old.remove();

        var fileName = {fname_json};
        var sheetName = {sname_json};

        var box = pDoc.createElement('div');
        box.id = TOAST_ID;
        box.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);z-index:999999;background:linear-gradient(145deg,#065f46 0%,#064e3b 100%);border:2.5px solid #10b981;border-radius:14px;padding:20px 30px;min-width:340px;max-width:560px;text-align:center;color:#ecfdf5;font-family:Segoe UI,Tahoma,sans-serif;direction:ltr;box-shadow:0 20px 55px rgba(16,185,129,0.48),0 0 0 1px rgba(167,243,208,0.25);transition:opacity 0.35s ease;';

        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:17px;font-weight:900;color:#6ee7b7;margin-bottom:6px;';
        title.textContent = '✅ Excel File Uploaded & Synced Successfully!';

        var sub = pDoc.createElement('div');
        sub.style.cssText = 'font-size:14px;font-weight:700;color:#d1fae5;';
        sub.textContent = 'File: ' + fileName + (sheetName ? ('  |  Sheet: ' + sheetName) : '') + '  |  Items: {int(rows_count)}';

        box.appendChild(title);
        box.appendChild(sub);
        pDoc.body.appendChild(box);

        setTimeout(function() {{
          try {{
            box.style.opacity = '0';
            setTimeout(function() {{ try {{ box.remove(); }} catch(e) {{}} }}, 360);
          }} catch(e) {{}}
        }}, 3000);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(toast_html, height=1, hidden=True)


def show_success_banner(message: str, scope: str = "screen") -> None:
    """Queue a 2.5-second auto-dismissing green centered confirmation banner (RULE_01) in session state."""
    clean_msg = " ".join(str(message or "").split()).strip()
    if not clean_msg:
        return
    st.session_state["toast_banner"] = {
        "text": clean_msg,
        "scope": "panel" if scope == "panel" else "screen",
        "expires_at": time.time() + 2.5,
        "nonce": time.time_ns(),
    }


def _render_toast_banner(target_scope: str = "screen") -> None:
    """Render and auto-dismiss the queued `toast_banner` if active for `target_scope`."""
    banner = st.session_state.get("toast_banner")
    if not isinstance(banner, dict):
        return
    remaining_s = float(banner.get("expires_at", 0.0)) - time.time()
    if remaining_s <= 0.0:
        st.session_state.pop("toast_banner", None)
        return
    banner_scope = "panel" if str(banner.get("scope") or "screen") == "panel" else "screen"
    if banner_scope != target_scope:
        return
    # Consume once so it renders cleanly for its full duration without re-triggering on later clicks
    st.session_state.pop("toast_banner", None)

    text_json = json.dumps(str(banner.get("text") or ""), ensure_ascii=False)
    scope_json = json.dumps(banner_scope, ensure_ascii=False)
    duration_ms = max(2500, int(remaining_s * 1000))
    nonce_val = int(banner.get("nonce") or time.time_ns())

    banner_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- agr-toast-nonce:{nonce_val} --><script>
    (function() {{
      try {{
        var pWin = (window.parent && window.parent.document) ? window.parent : window;
        var pDoc = pWin.document;

        // Install toast runner ONCE in the parent document realm so timers & close handlers
        // NEVER die when Streamlit unmounts or replaces this child iframe.
        if (!pDoc.getElementById('agr-toast-banner-host-v2')) {{
          var hostSc = pDoc.createElement('script');
          hostSc.id = 'agr-toast-banner-host-v2';
          hostSc.textContent = `
          (function() {{
            if (window.__agrShowToastBannerV2) return;
            window.__agrShowToastBannerV2 = function(msgText, scopeMode, durationMs) {{
              try {{
                var BANNER_ID = 'agr-auto-success-toast-banner';
                if (window.__agrToastBannerMountTimer) {{
                  clearTimeout(window.__agrToastBannerMountTimer);
                  window.__agrToastBannerMountTimer = null;
                }}
                if (window.__agrToastBannerTimer) {{
                  clearTimeout(window.__agrToastBannerTimer);
                  window.__agrToastBannerTimer = null;
                }}
                if (window.__agrToastBannerRemoveTimer) {{
                  clearTimeout(window.__agrToastBannerRemoveTimer);
                  window.__agrToastBannerRemoveTimer = null;
                }}
                var old = document.getElementById(BANNER_ID);
                if (old) old.remove();

                var safeMs = Math.max(1500, Math.min(6000, Number(durationMs) || 2500));

                window.__agrToastBannerMountTimer = setTimeout(function() {{
                  try {{
                    var prev = document.getElementById(BANNER_ID);
                    if (prev) prev.remove();

                    var topPos = '50%';
                    var leftPos = '50%';
                    if (scopeMode === 'panel') {{
                      var dlg = document.querySelector('[role="dialog"]:has(.proj-mgr-dialog-marker)') || document.querySelector('[role="dialog"]');
                      if (dlg) {{
                        var rect = dlg.getBoundingClientRect();
                        if (rect && rect.width > 40 && rect.height > 40) {{
                          topPos = Math.round(rect.top + rect.height / 2) + 'px';
                          leftPos = Math.round(rect.left + rect.width / 2) + 'px';
                        }}
                      }}
                    }}

                    var box = document.createElement('div');
                    box.id = BANNER_ID;
                    box.setAttribute('dir', 'rtl');
                    box.style.cssText = [
                      'position:fixed',
                      'top:' + topPos,
                      'left:' + leftPos,
                      'transform:translate(-50%,-50%)',
                      'z-index:2147483647',
                      'pointer-events:auto',
                      'background:#2E7D32',
                      'border:2.5px solid #86efac',
                      'border-radius:12px',
                      'padding:16px 24px',
                      'min-width:300px',
                      'max-width:min(560px,90vw)',
                      'display:flex',
                      'align-items:center',
                      'justify-content:center',
                      'gap:12px',
                      'color:#ffffff',
                      'font-family:Segoe UI,Tahoma,Arial,sans-serif',
                      'font-size:15.5px',
                      'font-weight:800',
                      'line-height:1.45',
                      'box-shadow:0 20px 50px rgba(0,0,0,0.55),0 0 0 1px rgba(220,252,231,0.35)',
                      'opacity:0',
                      'transition:opacity 0.20s ease'
                    ].join(';');

                    var chk = document.createElement('span');
                    chk.textContent = '✓';
                    chk.style.cssText = 'display:inline-flex;align-items:center;justify-content:center;width:28px;height:28px;border-radius:50%;background:rgba(255,255,255,0.22);font-size:16px;font-weight:900;flex-shrink:0;';

                    var txt = document.createElement('span');
                    txt.style.cssText = 'flex:1;text-align:center;';
                    txt.textContent = String(msgText || '').replace(/^✅\\\\s*/, '');

                    function dismissNow() {{
                      try {{
                        if (window.__agrToastBannerTimer) {{
                          clearTimeout(window.__agrToastBannerTimer);
                          window.__agrToastBannerTimer = null;
                        }}
                        if (window.__agrToastBannerRemoveTimer) {{
                          clearTimeout(window.__agrToastBannerRemoveTimer);
                          window.__agrToastBannerRemoveTimer = null;
                        }}
                        var el = document.getElementById(BANNER_ID);
                        if (el && el.parentNode) el.parentNode.removeChild(el);
                      }} catch (e) {{}}
                    }}

                    var clsBtn = document.createElement('button');
                    clsBtn.type = 'button';
                    clsBtn.textContent = '×';
                    clsBtn.setAttribute('aria-label', 'إغلاق');
                    clsBtn.style.cssText = 'background:transparent;border:none;color:#ffffff;font-size:20px;font-weight:900;cursor:pointer;line-height:1;padding:0 4px;flex-shrink:0;';
                    clsBtn.addEventListener('click', dismissNow);

                    box.appendChild(chk);
                    box.appendChild(txt);
                    box.appendChild(clsBtn);
                    (document.body || document.documentElement).appendChild(box);

                    try {{
                      var ACtx = window.AudioContext || window.webkitAudioContext;
                      if (ACtx) {{
                        window.__agrSuccessAudioCtx = window.__agrSuccessAudioCtx || new ACtx();
                        var sCtx = window.__agrSuccessAudioCtx;
                        var playChime = function() {{
                          var t0 = sCtx.currentTime + 0.02;
                          [[523.25, 0, 0.14, 0.16], [659.25, 0.10, 0.16, 0.18], [783.99, 0.20, 0.26, 0.16]].forEach(function(n) {{
                            var o = sCtx.createOscillator();
                            var g = sCtx.createGain();
                            o.type = 'sine';
                            o.frequency.setValueAtTime(n[0], t0 + n[1]);
                            g.gain.setValueAtTime(0.0001, t0 + n[1]);
                            g.gain.linearRampToValueAtTime(n[3], t0 + n[1] + 0.015);
                            g.gain.exponentialRampToValueAtTime(0.0001, t0 + n[1] + n[2]);
                            o.connect(g);
                            g.connect(sCtx.destination);
                            o.start(t0 + n[1]);
                            o.stop(t0 + n[1] + n[2] + 0.02);
                          }});
                        }};
                        if (sCtx.state === 'suspended') {{
                          sCtx.resume().then(playChime).catch(function() {{}});
                        }} else {{
                          playChime();
                        }}
                      }}
                    }} catch (e) {{}}

                    requestAnimationFrame(function() {{
                      try {{ box.style.opacity = '1'; }} catch (e) {{}}
                    }});

                    window.__agrToastBannerTimer = setTimeout(function() {{
                      try {{
                        var cur = document.getElementById(BANNER_ID);
                        if (cur) cur.style.opacity = '0';
                        window.__agrToastBannerRemoveTimer = setTimeout(dismissNow, 260);
                      }} catch (e) {{
                        dismissNow();
                      }}
                    }}, safeMs);
                  }} catch (e) {{}}
                }}, 25);
              }} catch (e) {{}}
            }};
          }})();
          `;
          (pDoc.head || pDoc.documentElement).appendChild(hostSc);
        }}

        if (typeof pWin.__agrShowToastBannerV2 === 'function') {{
          pWin.__agrShowToastBannerV2({text_json}, {scope_json}, {duration_ms});
        }}
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(banner_html, height=1, hidden=True)


def _render_wo_validation_error_modal(
    missing_fields: List[str],
    duplicate_wo: str = "",
) -> None:
    """Render a centered red warning modal in the parent viewport listing missing Work Order fields."""
    fields_json = json.dumps(list(missing_fields or []), ensure_ascii=False)
    dup_json = json.dumps(str(duplicate_wo or ""), ensure_ascii=False)
    nonce_ns = time.time_ns()

    modal_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- wo-val-nonce:{nonce_ns} --><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var MODAL_ID = 'agr-wo-validation-err-modal';
        var old = pDoc.getElementById(MODAL_ID);
        if (old) old.remove();

        var missingFields = {fields_json};
        var dupWo = {dup_json};

        var backdrop = pDoc.createElement('div');
        backdrop.id = MODAL_ID;
        backdrop.style.cssText = 'position:fixed;inset:0;z-index:999999;background:rgba(0,0,0,0.62);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Tahoma,Arial,sans-serif;direction:rtl;';

        var card = pDoc.createElement('div');
        card.style.cssText = 'background:linear-gradient(145deg,#b91c1c 0%,#7f1d1d 100%);border:2.5px solid #f87171;border-radius:14px;max-width:560px;width:94%;color:#ffffff;box-shadow:0 22px 60px rgba(220,38,38,0.52),0 0 0 1px rgba(254,202,202,0.28);overflow:hidden;text-align:right;';

        var hdr = pDoc.createElement('div');
        hdr.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:rgba(127,29,29,0.85);border-bottom:1.5px solid rgba(254,202,202,0.35);';
        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:16.5px;font-weight:900;color:#ffffff;letter-spacing:0.01em;';
        title.textContent = '⚠️ تنبيه — بيانات ناقصة في أمر العمل (Work Order)';
        var closeX = pDoc.createElement('button');
        closeX.type = 'button';
        closeX.textContent = '✕';
        closeX.style.cssText = 'background:rgba(255,255,255,0.16);border:1.5px solid #fecaca;color:#ffffff;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;';
        hdr.appendChild(title);
        hdr.appendChild(closeX);

        var body = pDoc.createElement('div');
        body.style.cssText = 'padding:18px 22px;font-size:15.5px;line-height:1.65;color:#ffffff;max-height:70vh;overflow-y:auto;';

        if (missingFields.length > 0) {{
          var intro = pDoc.createElement('div');
          intro.style.cssText = 'margin-bottom:12px;font-size:15.5px;font-weight:800;color:#ffffff;';
          intro.textContent = 'يرجى استكمال الحقول والبنود التالية قبل إنشاء الـ Work Order:';
          body.appendChild(intro);

          var listWrap = pDoc.createElement('div');
          listWrap.style.cssText = 'padding:12px 16px;border-radius:10px;background:rgba(0,0,0,0.25);border:1px solid rgba(254,202,202,0.35);';
          var ul = pDoc.createElement('ul');
          ul.style.cssText = 'margin:0;padding-right:20px;padding-left:6px;font-size:15.5px;font-weight:800;color:#ffffff;list-style-type:disc;';
          missingFields.forEach(function(item) {{
            var li = pDoc.createElement('li');
            li.style.cssText = 'margin-bottom:6px;color:#ffffff;';
            li.textContent = item;
            ul.appendChild(li);
          }});
          listWrap.appendChild(ul);
          body.appendChild(listWrap);
        }}

        if (dupWo) {{
          var dupBox = pDoc.createElement('div');
          dupBox.style.cssText = 'margin-top:' + (missingFields.length > 0 ? '12px' : '0px') + ';padding:11px 14px;border-radius:10px;background:rgba(0,0,0,0.3);border:1px solid rgba(254,202,202,0.45);font-size:15px;font-weight:800;color:#ffffff;';
          dupBox.textContent = 'يوجد Work Order بنفس هذا الاسم ("' + dupWo + '")، برجاء تغيير الاسم واختيار اسم آخر.';
          body.appendChild(dupBox);
        }}

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:12px 20px;background:rgba(0,0,0,0.22);border-top:1px solid rgba(254,202,202,0.28);display:flex;justify-content:center;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'OK / إغلاق';
        okBtn.style.cssText = 'padding:9px 30px;border-radius:8px;border:1.5px solid #fecaca;background:#dc2626;color:#ffffff;font-size:15.5px;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.28);';
        footer.appendChild(okBtn);

        function closeModal() {{
          try {{ pDoc.removeEventListener('keydown', onKey); }} catch(e) {{}}
          try {{ backdrop.remove(); }} catch(e) {{}}
        }}
        function onKey(ev) {{
          if (ev.key === 'Escape' || ev.key === 'Enter') closeModal();
        }}

        closeX.addEventListener('click', closeModal);
        okBtn.addEventListener('click', closeModal);
        backdrop.addEventListener('click', function(ev) {{ if (ev.target === backdrop) closeModal(); }});
        pDoc.addEventListener('keydown', onKey);

        card.appendChild(hdr);
        card.appendChild(body);
        card.appendChild(footer);
        backdrop.appendChild(card);
        pDoc.body.appendChild(backdrop);
        setTimeout(function() {{ try {{ okBtn.focus(); }} catch(e) {{}} }}, 30);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(modal_html, height=1, hidden=True)


def _render_wo_duplicate_error_modal(duplicate_wo: str) -> None:
    """Render a centered green-background, white-text warning modal when a Work Order name/number already exists."""
    dup_json = json.dumps(str(duplicate_wo or ""), ensure_ascii=False)
    nonce_ns = time.time_ns()

    modal_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- wo-dup-nonce:{nonce_ns} --><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var MODAL_ID = 'agr-wo-duplicate-err-modal';
        var old = pDoc.getElementById(MODAL_ID);
        if (old) old.remove();

        var dupWo = {dup_json};

        var backdrop = pDoc.createElement('div');
        backdrop.id = MODAL_ID;
        backdrop.style.cssText = 'position:fixed;inset:0;z-index:999999;background:rgba(0,0,0,0.62);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Tahoma,Arial,sans-serif;direction:rtl;';

        var card = pDoc.createElement('div');
        card.style.cssText = 'background:linear-gradient(145deg,#065f46 0%,#064e3b 100%);border:2.5px solid #10b981;border-radius:14px;max-width:540px;width:94%;color:#ffffff;box-shadow:0 22px 60px rgba(16,185,129,0.48),0 0 0 1px rgba(167,243,208,0.28);overflow:hidden;text-align:center;';

        var hdr = pDoc.createElement('div');
        hdr.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:rgba(4,120,87,0.75);border-bottom:1.5px solid rgba(167,243,208,0.35);';
        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:16.5px;font-weight:900;color:#ffffff;letter-spacing:0.01em;';
        title.textContent = '⚠️ تنبيه — اسم الـ Work Order موجود بالفعل';
        var closeX = pDoc.createElement('button');
        closeX.type = 'button';
        closeX.textContent = '✕';
        closeX.style.cssText = 'background:rgba(255,255,255,0.16);border:1.5px solid #a7f3d0;color:#ffffff;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;';
        hdr.appendChild(title);
        hdr.appendChild(closeX);

        var body = pDoc.createElement('div');
        body.style.cssText = 'padding:22px 24px;font-size:16px;line-height:1.7;color:#ffffff;';

        var mainMsg = pDoc.createElement('div');
        mainMsg.style.cssText = 'font-size:17px;font-weight:900;color:#ffffff;margin-bottom:12px;';
        mainMsg.textContent = 'يوجد Work Order بنفس هذا الاسم، برجاء تغيير الاسم';
        body.appendChild(mainMsg);

        var subBox = pDoc.createElement('div');
        subBox.style.cssText = 'padding:12px 16px;border-radius:10px;background:rgba(0,0,0,0.25);border:1px solid rgba(167,243,208,0.38);font-size:15.5px;font-weight:800;color:#ffffff;';
        subBox.textContent = 'الاسم "' + dupWo + '" موجود بالفعل في الـ Work Orders المحفوظة — برجاء اختيار اسم آخر.';
        body.appendChild(subBox);

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:12px 20px;background:rgba(0,0,0,0.22);border-top:1px solid rgba(167,243,208,0.28);display:flex;justify-content:center;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'OK / إغلاق';
        okBtn.style.cssText = 'padding:9px 30px;border-radius:8px;border:1.5px solid #a7f3d0;background:#059669;color:#ffffff;font-size:15.5px;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.28);';
        footer.appendChild(okBtn);

        function closeModal() {{
          try {{ pDoc.removeEventListener('keydown', onKey); }} catch(e) {{}}
          try {{ backdrop.remove(); }} catch(e) {{}}
        }}
        function onKey(ev) {{
          if (ev.key === 'Escape' || ev.key === 'Enter') closeModal();
        }}

        closeX.addEventListener('click', closeModal);
        okBtn.addEventListener('click', closeModal);
        backdrop.addEventListener('click', function(ev) {{ if (ev.target === backdrop) closeModal(); }});
        pDoc.addEventListener('keydown', onKey);

        card.appendChild(hdr);
        card.appendChild(body);
        card.appendChild(footer);
        backdrop.appendChild(card);
        pDoc.body.appendChild(backdrop);
        setTimeout(function() {{ try {{ okBtn.focus(); }} catch(e) {{}} }}, 30);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(modal_html, height=1, hidden=True)


def _render_wo_rule03_alert_modal(
    title: str,
    messages: List[str],
    focus_key: str = "",
) -> None:
    """
    RULE_03: Render a centered amber/red validation & duplicate alert modal with clear Arabic instructions.
    Optionally returns focus to a segmented Work Order input upon dismissal.
    """
    title_json = json.dumps(str(title or "⚠️ تنبيه — خطأ في رقم أمر الشغل (W.O No.)"), ensure_ascii=False)
    msgs_json = json.dumps([str(m) for m in (messages or []) if str(m).strip()], ensure_ascii=False)
    focus_json = json.dumps(str(focus_key or ""), ensure_ascii=False)
    nonce_ns = time.time_ns()

    modal_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- wo-rule03-nonce:{nonce_ns} --><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var MODAL_ID = 'agr-wo-rule03-alert-modal';
        var old = pDoc.getElementById(MODAL_ID);
        if (old) old.remove();

        var modalTitle = {title_json};
        var msgList = {msgs_json};
        var focusKey = {focus_json};

        var backdrop = pDoc.createElement('div');
        backdrop.id = MODAL_ID;
        backdrop.style.cssText = 'position:fixed;inset:0;z-index:999999;background:rgba(0,0,0,0.64);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Tahoma,Arial,sans-serif;direction:rtl;';

        var card = pDoc.createElement('div');
        card.style.cssText = 'background:linear-gradient(145deg,#b91c1c 0%,#7f1d1d 60%,#78350f 100%);border:2.5px solid #fbbf24;border-radius:14px;max-width:560px;width:94%;color:#ffffff;box-shadow:0 22px 60px rgba(185,28,28,0.55),0 0 0 1px rgba(251,191,36,0.32);overflow:hidden;text-align:right;';

        var hdr = pDoc.createElement('div');
        hdr.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:rgba(127,29,29,0.88);border-bottom:1.5px solid rgba(251,191,36,0.45);';
        var tEl = pDoc.createElement('div');
        tEl.setAttribute('dir', 'auto');
        tEl.style.cssText = 'font-size:16.5px;font-weight:900;color:#fef3c7;letter-spacing:0.01em;';
        tEl.textContent = modalTitle;
        var closeX = pDoc.createElement('button');
        closeX.type = 'button';
        closeX.textContent = '✕';
        closeX.style.cssText = 'background:rgba(255,255,255,0.16);border:1.5px solid #fde68a;color:#ffffff;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;';
        hdr.appendChild(tEl);
        hdr.appendChild(closeX);

        var body = pDoc.createElement('div');
        body.style.cssText = 'padding:18px 22px;font-size:15.5px;line-height:1.65;color:#ffffff;max-height:70vh;overflow-y:auto;';

        var listWrap = pDoc.createElement('div');
        listWrap.style.cssText = 'padding:12px 16px;border-radius:10px;background:rgba(0,0,0,0.28);border:1px solid rgba(253,230,138,0.42);';
        if (msgList.length <= 1) {{
          var single = pDoc.createElement('div');
          single.setAttribute('dir', 'auto');
          single.style.cssText = 'font-size:15.5px;font-weight:800;color:#ffffff;text-align:center;';
          single.textContent = msgList[0] || 'يرجى التحقق من رقم أمر الشغل (D-MM-YYYY-S).';
          listWrap.appendChild(single);
        }} else {{
          var ul = pDoc.createElement('ul');
          ul.style.cssText = 'margin:0;padding-right:20px;padding-left:6px;font-size:15px;font-weight:800;color:#ffffff;list-style-type:disc;';
          msgList.forEach(function(item) {{
            var li = pDoc.createElement('li');
            li.setAttribute('dir', 'auto');
            li.style.cssText = 'margin-bottom:6px;color:#ffffff;';
            li.textContent = item;
            ul.appendChild(li);
          }});
          listWrap.appendChild(ul);
        }}
        body.appendChild(listWrap);

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:12px 20px;background:rgba(0,0,0,0.24);border-top:1px solid rgba(253,230,138,0.28);display:flex;justify-content:center;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'OK / إغلاق';
        okBtn.style.cssText = 'padding:9px 30px;border-radius:8px;border:1.5px solid #fde68a;background:#dc2626;color:#ffffff;font-size:15.5px;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.28);';
        footer.appendChild(okBtn);

        function closeModal() {{
          try {{ pDoc.removeEventListener('keydown', onKey); }} catch(e) {{}}
          try {{ backdrop.remove(); }} catch(e) {{}}
          if (focusKey) {{
            setTimeout(function() {{
              try {{
                var inp = pDoc.querySelector('.st-key-' + focusKey + ' input');
                if (inp) {{ inp.focus(); inp.select(); }}
              }} catch(e) {{}}
            }}, 40);
          }}
        }}
        function onKey(ev) {{
          if (ev.key === 'Escape' || ev.key === 'Enter') closeModal();
        }}

        closeX.addEventListener('click', closeModal);
        okBtn.addEventListener('click', closeModal);
        backdrop.addEventListener('click', function(ev) {{ if (ev.target === backdrop) closeModal(); }});
        pDoc.addEventListener('keydown', onKey);

        card.appendChild(hdr);
        card.appendChild(body);
        card.appendChild(footer);
        backdrop.appendChild(card);
        pDoc.body.appendChild(backdrop);
        setTimeout(function() {{ try {{ okBtn.focus(); }} catch(e) {{}} }}, 30);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(modal_html, height=1, hidden=True)


def _render_wo_date_advisory_modal(messages: List[str]) -> None:
    """
    Non-blocking Blue Centered Advisory Modal comparing the Work Order Number's
    Month (MM) and Year (YYYY) against the active OS date.
    Informational only (NOT Rule_03); never blocks generation or auto-modifies W.O No.
    """
    clean_msgs = [str(m) for m in (messages or []) if str(m).strip()]
    if not clean_msgs:
        return
    msgs_json = json.dumps(clean_msgs, ensure_ascii=False)
    nonce_ns = time.time_ns()

    modal_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- wo-date-adv-nonce:{nonce_ns} --><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var MODAL_ID = 'agr-wo-date-advisory-modal';
        var old = pDoc.getElementById(MODAL_ID);
        if (old) old.remove();

        var msgList = {msgs_json};

        var backdrop = pDoc.createElement('div');
        backdrop.id = MODAL_ID;
        backdrop.style.cssText = 'position:fixed;inset:0;z-index:999998;background:rgba(15,23,42,0.58);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Tahoma,Arial,sans-serif;direction:rtl;';

        var card = pDoc.createElement('div');
        card.style.cssText = 'background:linear-gradient(145deg,#1d4ed8 0%,#1e40af 58%,#1e3a8a 100%);border:2.5px solid #93c5fd;border-radius:14px;max-width:540px;width:94%;color:#ffffff;box-shadow:0 22px 60px rgba(29,78,216,0.52),0 0 0 1px rgba(147,197,253,0.35);overflow:hidden;text-align:right;';

        var hdr = pDoc.createElement('div');
        hdr.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:rgba(30,58,138,0.88);border-bottom:1.5px solid rgba(147,197,253,0.45);';
        var tEl = pDoc.createElement('div');
        tEl.setAttribute('dir', 'auto');
        tEl.style.cssText = 'font-size:16px;font-weight:900;color:#eff6ff;letter-spacing:0.01em;';
        tEl.textContent = 'ℹ️ تنبيه إرشادي — مراجعة شهر وسنة رقم أمر الشغل';
        var closeX = pDoc.createElement('button');
        closeX.type = 'button';
        closeX.textContent = '✕';
        closeX.style.cssText = 'background:rgba(255,255,255,0.16);border:1.5px solid #bfdbfe;color:#ffffff;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;';
        hdr.appendChild(tEl);
        hdr.appendChild(closeX);

        var body = pDoc.createElement('div');
        body.style.cssText = 'padding:18px 22px;font-size:15px;line-height:1.68;color:#ffffff;max-height:70vh;overflow-y:auto;';

        var listWrap = pDoc.createElement('div');
        listWrap.style.cssText = 'padding:12px 16px;border-radius:10px;background:rgba(15,23,42,0.28);border:1px solid rgba(191,219,254,0.45);margin-bottom:10px;';
        if (msgList.length === 1) {{
          var single = pDoc.createElement('div');
          single.setAttribute('dir', 'auto');
          single.style.cssText = 'font-size:15.5px;font-weight:800;color:#ffffff;text-align:center;';
          single.textContent = msgList[0];
          listWrap.appendChild(single);
        }} else {{
          var ul = pDoc.createElement('ul');
          ul.style.cssText = 'margin:0;padding-right:20px;padding-left:6px;font-size:15px;font-weight:800;color:#ffffff;list-style-type:disc;';
          msgList.forEach(function(item) {{
            var li = pDoc.createElement('li');
            li.setAttribute('dir', 'auto');
            li.style.cssText = 'margin-bottom:6px;color:#ffffff;';
            li.textContent = item;
            ul.appendChild(li);
          }});
          listWrap.appendChild(ul);
        }}
        body.appendChild(listWrap);

        var noteEl = pDoc.createElement('div');
        noteEl.setAttribute('dir', 'auto');
        noteEl.style.cssText = 'font-size:13.5px;font-weight:700;color:#dbeafe;text-align:center;';
        noteEl.textContent = 'هذا تنبيه إرشادي فقط ولا يمنع إنشاء أمر الشغل أو تعديل الرقم.';
        body.appendChild(noteEl);

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:12px 20px;background:rgba(15,23,42,0.22);border-top:1px solid rgba(191,219,254,0.32);display:flex;justify-content:center;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'OK';
        okBtn.style.cssText = 'padding:9px 38px;border-radius:8px;border:2px solid #bfdbfe;background:#2563eb;color:#ffffff;font-size:15.5px;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.25);';
        footer.appendChild(okBtn);

        function closeModal() {{
          try {{ pDoc.removeEventListener('keydown', onKey); }} catch(e) {{}}
          try {{ backdrop.remove(); }} catch(e) {{}}
        }}
        function onKey(ev) {{
          if (ev.key === 'Escape' || ev.key === 'Enter') closeModal();
        }}

        closeX.addEventListener('click', closeModal);
        okBtn.addEventListener('click', closeModal);
        pDoc.addEventListener('keydown', onKey);

        card.appendChild(hdr);
        card.appendChild(body);
        card.appendChild(footer);
        backdrop.appendChild(card);
        pDoc.body.appendChild(backdrop);
        setTimeout(function() {{ try {{ okBtn.focus(); }} catch(e) {{}} }}, 30);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(modal_html, height=1, hidden=True)


_WO_LOCK_RULE03_TITLE = "⚠️ تنبيه — قسم مقفل مؤقتاً (Rule_03)"
_WO_LOCK_RULE03_MSG = (
    "لا يجوز فتح أو تنفيذ الأقسام الأخرى أثناء إنشاء أو تعديل أمر الشغل؛ أنهِ العملية أو ألغِها أولاً."
)
_WO_CREATE_BANNER_MSG = (
    "وضع إنشاء أمر شغل نشط — أكمل الضغط على Generate أو ألغِ الإنشاء للعودة للأقسام الأخرى."
)
_WO_EDIT_BANNER_MSG = (
    "وضع تعديل أمر الشغل نشط — تم قفل الأقسام الأخرى والتصدير والنسخ الاحتياطي مؤقتاً حتى تأكيد التعديل أو إلغائه."
)


def _sync_wo_workflow_mode_flags() -> tuple[bool, bool]:
    """
    Synchronize the central boolean workflow lock flags in st.session_state:
      - is_creating_wo: Stage 1 Create/Form active before Generate or Cancel
      - is_editing_wo:  Stage 2 Edit active inside Work Orders Manager
    Mutually exclusive; never wipes draft or widget state.
    """
    is_editing_wo = (
        str(st.session_state.get("wo_lifecycle_mode", "create")) == "manage_edit"
        and bool(str(st.session_state.get("manager_edit_wo_id") or "").strip())
    )
    is_creating_wo = (
        not is_editing_wo
        and (
            bool(st.session_state.get("wo_package_panel_open", False))
            or bool(st.session_state.get("wo_edit_mode", False))
        )
    )
    st.session_state["is_creating_wo"] = is_creating_wo
    st.session_state["is_editing_wo"] = is_editing_wo
    return is_creating_wo, is_editing_wo


def _trigger_wo_workflow_lock_rule03() -> None:
    """Queue a Rule_03 validation modal when a locked section/action is attempted."""
    st.session_state["_agr_live_wo_rule03_modal"] = {
        "title": _WO_LOCK_RULE03_TITLE,
        "messages": [_WO_LOCK_RULE03_MSG],
        "focus_key": "",
    }


def _has_active_mgr_wo_edit_state() -> bool:
    """Rule 3 Check: True when any Work Order is currently loaded/opened or under edit in Work Orders Manager."""
    _, _ed_flag = _sync_wo_workflow_mode_flags()
    if _ed_flag:
        return True
    if str(st.session_state.get("wo_lifecycle_mode") or "") == "manage_edit":
        return True
    if str(st.session_state.get("manager_edit_wo_id") or "").strip():
        return True
    if str(st.session_state.get("opened_wo_key") or "").strip():
        return True
    _mgr_sel_val = str(st.session_state.get("agr_wo_mgr_select") or _WO_NONE_OPTION)
    if _mgr_sel_val and _mgr_sel_val != _WO_NONE_OPTION:
        return True
    return False


def _trigger_wo_sf_edit_lock_rule03() -> None:
    """Queue Rule 3 validation modal blocking Sort & Filter while a Work Order is open in Work Orders Manager."""
    st.session_state["_agr_live_wo_rule03_modal"] = {
        "title": "⚠️ تنبيه — تعارض مع أمر شغل مفتوح (Rule 3)",
        "messages": [
            "يتعذّر فتح قسم Work Orders Filter & Sort أو تنفيذ عمليات الفرز والتصفية أثناء وجود أمر شغل (Work Order) مفتوح أو قيد التعديل في قسم Work Orders Manager.",
            "يرجى إغلاق أو إنهاء تعديل أمر الشغل المفتوح في قسم Work Orders Manager أولاً، ثم إعادة المحاولة.",
        ],
        "focus_key": "",
    }


def get_wo_workflow_state() -> Dict[str, Any]:
    """Return synchronized single-source-of-truth workflow lock flags for primary sections and Side Floating Toolbar."""
    is_creating_wo, is_editing_wo = _sync_wo_workflow_mode_flags()
    wo_any_focus_lock = is_creating_wo or is_editing_wo
    has_active_mgr_wo_open = _has_active_mgr_wo_edit_state()
    return {
        "is_creating_wo": is_creating_wo,
        "is_editing_wo": is_editing_wo,
        "wo_any_focus_lock": wo_any_focus_lock,
        "has_active_mgr_wo_open": has_active_mgr_wo_open,
        "new_wo_disabled": wo_any_focus_lock,
        "wo_mgr_disabled": is_creating_wo,
        "filter_disabled": wo_any_focus_lock or has_active_mgr_wo_open,
        "projects_disabled": wo_any_focus_lock,
        "wo_list_disabled": is_editing_wo,
        "lock_rule03_msg": _WO_LOCK_RULE03_MSG,
    }


def trigger_create_new_wo_action() -> None:
    """Single source of truth for starting 'Create new Work Order' (used by main button & Side Floating Toolbar)."""
    is_creating_wo, is_editing_wo = _sync_wo_workflow_mode_flags()
    if is_creating_wo or is_editing_wo:
        _trigger_wo_workflow_lock_rule03()
        st.rerun()
    _saved_projects_precheck = [
        str(p).strip() for p in (get_projects_list() or []) if str(p).strip()
    ]
    if not _saved_projects_precheck:
        st.session_state["wo_package_panel_open"] = False
        st.session_state["is_creating_wo"] = False
        st.session_state["_agr_live_wo_rule03_modal"] = {
            "title": "⚠️ تنبيه — يتعذّر إنشاء أمر شغل جديد",
            "messages": [
                "يتعذّر المتابعة وإنشاء أمر شغل جديد (Work Order) لعدم وجود أسماء مشاريع محفوظة في النظام.",
                "يرجى تسجيل وحفظ مشروع واحد على الأقل أولاً، ثم إعادة المحاولة.",
            ],
            "focus_key": "",
        }
        st.rerun()
    st.session_state["wo_package_panel_open"] = True
    st.session_state["is_creating_wo"] = True
    st.session_state["is_editing_wo"] = False
    st.session_state["wo_lifecycle_mode"] = "create"
    st.session_state["manager_edit_wo_id"] = ""
    st.session_state["show_mgr_qty_confirm_popup"] = False
    st.session_state["play_mgr_qty_confirm_beep"] = False
    st.session_state["wo_backdated_pending"] = False
    st.session_state["wo_backdated_payload"] = None
    st.session_state.pop("_agr_wo_date_adv_acked", None)
    st.session_state.pop("_agr_wo_date_adv_pending", None)
    st.session_state["wo_manager_expanded"] = False
    st.session_state["_agr_pending_collapse_mode"] = "create"
    st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(get_wo_history())
    st.session_state["_agr_scroll_to_wo_gen_form"] = True
    st.rerun()


def trigger_open_projects_manager_action() -> None:
    """Single source of truth for opening 'Projects Name Manager' modal."""
    is_creating_wo, is_editing_wo = _sync_wo_workflow_mode_flags()
    if is_creating_wo or is_editing_wo:
        _trigger_wo_workflow_lock_rule03()
        st.rerun()
    _cs = st.session_state.get("calc_state")
    if isinstance(_cs, dict):
        _cs["open"] = False
    st.session_state["agr_projects_mgr_open"] = True
    st.session_state["agr_proj_pending_del_name"] = ""
    st.session_state["_agr_pending_proj_edit_select"] = _PROJ_MGR_NONE_OPTION
    st.session_state["_agr_pending_proj_del_select"] = _PROJ_MGR_NONE_OPTION
    st.rerun()


def trigger_open_wo_list_preview_action() -> None:
    """Single source of truth for opening the original 'Preview the created work orders' floating window."""
    _, is_editing_wo = _sync_wo_workflow_mode_flags()
    if is_editing_wo:
        _trigger_wo_workflow_lock_rule03()
        st.rerun()
    _cs = st.session_state.get("calc_state")
    if isinstance(_cs, dict):
        _cs["open"] = False
    st.session_state["show_wo_names_preview"] = True
    st.rerun()


def trigger_focus_wo_manager_action() -> None:
    """Focus and expand 'Work Orders Manager' while keeping the active dropdown & Selected Work Order Detail intact."""
    is_creating_wo, _ = _sync_wo_workflow_mode_flags()
    if is_creating_wo:
        _trigger_wo_workflow_lock_rule03()
        st.rerun()
    st.session_state["_agr_pending_open_expander"] = "agr_hist_exp"
    st.session_state["_agr_scroll_target"] = "wo_mgr_top"
    st.rerun()


def trigger_focus_wo_filter_action() -> None:
    """Focus and expand 'Work Orders Filter & Sort' without resetting any active filters or sort state."""
    is_creating_wo, is_editing_wo = _sync_wo_workflow_mode_flags()
    if is_creating_wo or is_editing_wo:
        _trigger_wo_workflow_lock_rule03()
        st.rerun()
    if _has_active_mgr_wo_edit_state():
        _trigger_wo_sf_edit_lock_rule03()
        st.rerun()
    st.session_state["_agr_pending_open_expander"] = "agr_wo_sf_exp"
    st.session_state["_agr_scroll_target"] = "wo_sf"
    st.rerun()


def trigger_cancel_wo_creation_action() -> None:
    """Single source of truth for cancelling an active Work Order creation (used by top & bottom Cancel buttons)."""
    _, is_editing_wo = _sync_wo_workflow_mode_flags()
    if is_editing_wo:
        _trigger_wo_workflow_lock_rule03()
        st.rerun()
    st.session_state["show_cancel_wo_creation_modal"] = True
    st.session_state["play_cancel_wo_creation_beep"] = True
    st.rerun()


def trigger_exit_blocked_rule03_action() -> None:
    """Queue a Rule_03 warning modal blocking safe exit while a Work Order is being created or edited."""
    st.session_state["_agr_live_wo_rule03_modal"] = {
        "title": "⚠️ تنبيه — يتعذّر الخروج حالياً (Rule_03)",
        "messages": [
            "أغلق أو احفظ أمر الشغل النشط قبل المغادرة.",
        ],
        "focus_key": "",
    }
    st.rerun()


def _exp_key(base: str) -> str:
    """Return epoch-suffixed expander key so incrementing agr_expander_epoch forces a clean collapsed remount."""
    ep = int(st.session_state.get("agr_expander_epoch", 0))
    return base if ep == 0 else f"{base}_{ep}"


def _collapse_locked_sections_for_mode(mode: str) -> None:
    """Collapse unrelated expanders cleanly when entering Create or Edit mode (preserving all drafts)."""
    if mode == "create":
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            st.session_state[_exp_key("agr_hist_exp")] = False
            st.session_state[_exp_key("agr_wo_sf_exp")] = False
            st.session_state[_exp_key("agr_detailed_cost_exp")] = False
            st.session_state[_exp_key("agr_backup_restore_exp")] = False
            st.session_state[_exp_key("agr_changes_exp")] = False
        st.session_state["wo_manager_expanded"] = False
    elif mode == "edit":
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            st.session_state[_exp_key("agr_hist_exp")] = True
            st.session_state[_exp_key("agr_wo_sf_exp")] = False
            st.session_state[_exp_key("agr_detailed_cost_exp")] = False
            st.session_state[_exp_key("agr_backup_restore_exp")] = False
            st.session_state[_exp_key("agr_changes_exp")] = False
        st.session_state["wo_manager_expanded"] = True


def _on_locked_expander_change(exp_key: str, *, allow_in_edit: bool = False) -> None:
    """Expander on_change callback that enforces Create/Edit focus locks with Rule_03."""
    is_creating_wo, is_editing_wo = _sync_wo_workflow_mode_flags()
    cur_open = bool(st.session_state.get(exp_key, False))
    if allow_in_edit:
        if is_creating_wo and cur_open:
            st.session_state[exp_key] = False
            st.session_state["wo_manager_expanded"] = False
            _trigger_wo_workflow_lock_rule03()
        elif is_editing_wo and not cur_open:
            st.session_state[exp_key] = True
            st.session_state["wo_manager_expanded"] = True
            _trigger_wo_workflow_lock_rule03()
    else:
        if (is_creating_wo or is_editing_wo) and cur_open:
            st.session_state[exp_key] = False
            _trigger_wo_workflow_lock_rule03()


def _enforce_locked_expander_state(exp_key: str, *, allow_in_edit: bool = False) -> None:
    """Pre-widget guard catching programmatic attempts to open/close locked expanders."""
    if not _EXPANDER_SUPPORTS_ON_CHANGE:
        return
    _on_locked_expander_change(exp_key, allow_in_edit=allow_in_edit)


def _render_wo_workflow_lock_banner(is_creating_wo: bool, is_editing_wo: bool) -> None:
    """Render a compact, high-visibility top status banner while Create or Edit mode is active."""
    if not (is_creating_wo or is_editing_wo):
        return
    if is_creating_wo:
        icon = "🔒"
        msg = _WO_CREATE_BANNER_MSG
        bg = "linear-gradient(135deg, rgba(14, 116, 144, 0.92) 0%, rgba(15, 23, 42, 0.96) 100%)"
        bdr = "2px solid #38bdf8"
        txt_clr = "#e0f2fe"
        shadow = "0 6px 18px rgba(14, 165, 233, 0.28)"
    else:
        icon = "🔒"
        msg = _WO_EDIT_BANNER_MSG
        bg = "linear-gradient(135deg, rgba(180, 83, 9, 0.92) 0%, rgba(127, 29, 29, 0.94) 100%)"
        bdr = "2px solid #fbbf24"
        txt_clr = "#fef3c7"
        shadow = "0 6px 18px rgba(245, 158, 11, 0.30)"

    st.markdown(
        f"""<div class="wo-workflow-lock-banner" dir="auto" style="
            display:flex; align-items:center; justify-content:center; gap:10px;
            padding:9px 16px; margin:2px 0 10px 0; border-radius:10px;
            background:{bg}; border:{bdr}; color:{txt_clr};
            font-size:0.93rem; font-weight:900; line-height:1.45;
            text-align:center; box-shadow:{shadow};">
            <span style="font-size:1.05rem;">{icon}</span>
            <span>{html.escape(msg)}</span>
        </div>""",
        unsafe_allow_html=True,
    )


def _render_locked_section_bar(label: str, btn_key: str) -> None:
    """
    Render a non-expandable locked section header bar in place of st.expander while
    Create/Edit workflow focus lock is active. Clicking it NEVER expands any panel
    and immediately triggers the Rule_03 validation modal.
    """
    if st.button(
        f"🔒 {label}  —  (مغلق مؤقتا لحين الانتهاء من انشاء او تعديل امر شغل)",
        key=btn_key,
        help=_WO_LOCK_RULE03_MSG,
        **_BTN_STRETCH_KWARGS,
    ):
        _trigger_wo_workflow_lock_rule03()
        st.rerun()


def _compute_default_copy_wo_segments(
    src_wo_no: str,
    history: List[Dict[str, Any]],
) -> tuple[int, int, int, int]:
    """
    Compute the default (D, MM, YYYY, S) for copying a saved Work Order:
    inspect all existing Work Orders in `history` and generate the next
    sequential number after the latest existing Work Order.
    """
    return predict_next_wo_segments(history)


def _check_copy_wo_uniqueness(
    canonical_wo: str,
    s_val: int,
    history: List[Dict[str, Any]],
) -> tuple[Optional[str], Optional[str]]:
    """
    Uniqueness check for Copy Work Order:
    Allows keeping the same (D, MM, YYYY) prefix as the source Work Order when S is unique,
    while blocking any duplicate full W.O. number (D-MM-YYYY-S) or duplicate serial S.
    Returns (duplicate_full_wo, duplicate_s_holder_wo).
    """
    target_norm_low = normalize_wo_number_canonical(canonical_wo).lower()
    dup_full: Optional[str] = None
    dup_s_holder: Optional[str] = None
    for rec in (history or []):
        if not isinstance(rec, dict):
            continue
        raw_no = str(rec.get("wo_number", "")).strip()
        if not raw_no:
            continue
        other_norm = normalize_wo_number_canonical(raw_no)
        other_segs = parse_wo_number_segments(raw_no)
        if dup_full is None and other_norm.lower() == target_norm_low:
            dup_full = other_norm
        if dup_s_holder is None and other_segs is not None and other_segs[3] == int(s_val):
            dup_s_holder = other_norm
        if dup_full and dup_s_holder:
            break
    return dup_full, dup_s_holder


def _bind_wo_seg_numeric_guard(
    widget_keys: List[str],
    focus_key: str = "",
    dup_lock_key: str = "",
    dup_frame_key: str = "",
) -> None:
    """
    Enforce strict digits-only input on the 4 segmented Work Order Number boxes (D, MM, YYYY, S)
    and numeric duration box by injecting a persistent parent-document capturing guard
    (keydown, keypress, beforeinput, input, paste, drop, compositionend) that survives
    Streamlit React re-renders and iframe reloads.
    When `dup_lock_key` is non-empty, activates a visual flashing highlight (وميض) and strict
    mouse/focus lock on the Work Order No. input until the duplicate value is corrected.
    """
    keys_json = json.dumps([str(k) for k in (widget_keys or []) if str(k).strip()], ensure_ascii=False)
    focus_json = json.dumps(str(focus_key or ""), ensure_ascii=False)
    dup_lock_json = json.dumps(str(dup_lock_key or ""), ensure_ascii=False)
    dup_frame_json = json.dumps(str(dup_frame_key or ""), ensure_ascii=False)
    nonce_ns = time.time_ns()
    guard_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- wo-seg-guard-v4:{nonce_ns} --><script>
    (function() {{
      try {{
        var pWin = window.parent || window;
        var pDoc = (pWin && pWin.document) ? pWin.document : document;
        var keys = {keys_json};
        var focusKey = {focus_json};
        var dupLockKey = {dup_lock_json};
        var dupFrameKey = {dup_frame_json};

        // Update live duplicate lock state on parent window only when called by a W.O segment frame
        if (dupFrameKey) {{
          pWin.__woDupLockState = {{
            active: !!dupLockKey,
            targetKey: dupLockKey || '',
            frameKey: dupFrameKey
          }};
        }}

        // Inject flashing keyframes style once into parent head
        if (!pDoc.getElementById('wo-seg-dup-blink-style')) {{
          var stEl = pDoc.createElement('style');
          stEl.id = 'wo-seg-dup-blink-style';
          stEl.textContent = `
            @keyframes woSegDupBlinkFrame {{
              0%, 100% {{
                border-color: #ef4444 !important;
                box-shadow: 0 0 0 2px rgba(239, 68, 68, 0.85), 0 0 18px rgba(239, 68, 68, 0.90) !important;
              }}
              50% {{
                border-color: #fde047 !important;
                box-shadow: 0 0 0 4px rgba(253, 224, 71, 0.95), 0 0 26px rgba(251, 191, 36, 0.95) !important;
              }}
            }}
            @keyframes woSegDupBlinkInput {{
              0%, 100% {{
                background: rgba(185, 28, 28, 0.55) !important;
                color: #ffffff !important;
                box-shadow: 0 0 0 2px #ef4444 inset, 0 0 10px rgba(239, 68, 68, 0.9) !important;
              }}
              50% {{
                background: rgba(250, 204, 21, 0.35) !important;
                color: #fef08a !important;
                box-shadow: 0 0 0 2px #fde047 inset, 0 0 14px rgba(250, 204, 21, 0.95) !important;
              }}
            }}
            .wo-seg-dup-blink-frame {{
              animation: woSegDupBlinkFrame 0.75s ease-in-out infinite !important;
            }}
            .wo-seg-dup-blink-input {{
              animation: woSegDupBlinkInput 0.75s ease-in-out infinite !important;
            }}
          `;
          (pDoc.head || pDoc.documentElement).appendChild(stEl);
        }}

        // Inject persistent parent-realm capturing guard once so it NEVER dies on iframe reload or React re-mount
        if (!pDoc.getElementById('wo-seg-numeric-guard-script-v4')) {{
          var sc = pDoc.createElement('script');
          sc.id = 'wo-seg-numeric-guard-script-v4';
          sc.textContent = `
          (function() {{
            if (window.__woSegNumericGuardV4) return;
            window.__woSegNumericGuardV4 = true;
            var allowedDigit = /^[0-9]$/;
            var stripRe = /[^0-9]/g;
            var arMap = {{'٠':'0','١':'1','٢':'2','٣':'3','٤':'4','٥':'5','٦':'6','٧':'7','٨':'8','٩':'9','۰':'0','۱':'1','۲':'2','۳':'3','۴':'4','۵':'5','۶':'6','۷':'7','۸':'8','۹':'9'}};
            var navKeys = ['Backspace','Delete','Tab','ArrowLeft','ArrowRight','ArrowUp','ArrowDown','Home','End','Enter','Escape','Shift','Control','Alt','Meta','CapsLock'];

            function isTargetInput(el) {{
              if (!el || el.tagName !== 'INPUT') return false;
              if (el.closest('.st-key-wo_seg_input_row_frame, .st-key-mgr_wo_seg_input_row_frame, .st-key-agr_wo_duration_input')) return true;
              var clsHost = el.closest('[class*="st-key-wo_seg_"], [class*="st-key-mgr_wo_seg_"]');
              return !!clsHost;
            }}

            function isAllowedDuringDupLock(el) {{
              if (!el || !el.closest) return false;
              var st = window.__woDupLockState;
              if (!st || !st.active) return true;
              if (el.closest('#agr-wo-rule03-alert-modal')) return true;
              if (el.closest('.st-key-' + st.frameKey)) return true;
              if (el.closest('.st-key-agr_cancel_create_wo_btn, .st-key-agr_cancel_create_wo_bottom_btn, .st-key-agr_wo_cancel_edit_btn, .st-key-agr_wo_cancel_edit_bottom_btn, [class*="st-key-mgr_exit_edit_hdr_btn_"]')) return true;
              return false;
            }}

            function refocusDupTarget() {{
              var st = window.__woDupLockState;
              if (!st || !st.active || !st.targetKey) return;
              if (document.getElementById('agr-wo-rule03-alert-modal')) return;
              var target = document.querySelector('.st-key-' + st.targetKey + ' input');
              if (target) {{
                try {{ target.focus({{ preventScroll: false }}); }} catch (e) {{ target.focus(); }}
              }}
            }}

            function normalizeDigits(s) {{
              return String(s || '').replace(/[٠-٩۰-۹]/g, function(ch) {{ return arMap[ch] || ''; }}).replace(stripRe, '');
            }}

            function setNativeValue(inp, val) {{
              var desc = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value');
              if (desc && desc.set) desc.set.call(inp, val);
              else inp.value = val;
            }}

            function insertDigitsAtCursor(inp, clean) {{
              var start = typeof inp.selectionStart === 'number' ? inp.selectionStart : (inp.value || '').length;
              var end = typeof inp.selectionEnd === 'number' ? inp.selectionEnd : start;
              var cur = inp.value || '';
              var maxLen = inp.maxLength > 0 ? inp.maxLength : 9999;
              var nextVal = (cur.slice(0, start) + clean + cur.slice(end)).slice(0, maxLen);
              setNativeValue(inp, nextVal);
              try {{
                var pos = Math.min(start + clean.length, nextVal.length);
                inp.setSelectionRange(pos, pos);
              }} catch (e) {{}}
              inp.dispatchEvent(new Event('input', {{ bubbles: true }}));
            }}

            function sanitizeInput(inp) {{
              if (!inp) return;
              var cur = inp.value || '';
              var clean = normalizeDigits(cur);
              if (clean !== cur) {{
                setNativeValue(inp, clean);
                inp.dispatchEvent(new Event('input', {{ bubbles: true }}));
              }}
            }}

            // Strict mouse & focus lock while Work Order No. has a duplicate
            document.addEventListener('pointerdown', function(ev) {{
              var st = window.__woDupLockState;
              if (!st || !st.active) return;
              if (!isAllowedDuringDupLock(ev.target)) {{
                ev.preventDefault();
                ev.stopPropagation();
                ev.stopImmediatePropagation();
                refocusDupTarget();
              }}
            }}, true);

            document.addEventListener('mousedown', function(ev) {{
              var st = window.__woDupLockState;
              if (!st || !st.active) return;
              if (!isAllowedDuringDupLock(ev.target)) {{
                ev.preventDefault();
                ev.stopPropagation();
                ev.stopImmediatePropagation();
                refocusDupTarget();
              }}
            }}, true);

            document.addEventListener('focusin', function(ev) {{
              var st = window.__woDupLockState;
              if (st && st.active && !isAllowedDuringDupLock(ev.target)) {{
                setTimeout(refocusDupTarget, 0);
                return;
              }}
              if (!isTargetInput(ev.target)) return;
              ev.target.setAttribute('inputmode', 'numeric');
              ev.target.setAttribute('pattern', '[0-9]*');
              ev.target.setAttribute('autocomplete', 'off');
            }}, true);

            document.addEventListener('keydown', function(ev) {{
              var st = window.__woDupLockState;
              if (st && st.active && ev.key === 'Tab' && !document.getElementById('agr-wo-rule03-alert-modal')) {{
                var frame = document.querySelector('.st-key-' + st.frameKey);
                if (frame) {{
                  var inputs = Array.prototype.slice.call(frame.querySelectorAll('input'));
                  var idx = inputs.indexOf(ev.target);
                  if (idx === -1 || (!ev.shiftKey && idx === inputs.length - 1) || (ev.shiftKey && idx === 0)) {{
                    ev.preventDefault();
                    ev.stopPropagation();
                    refocusDupTarget();
                    return;
                  }}
                }}
              }}
              if (!isTargetInput(ev.target)) return;
              if (ev.ctrlKey || ev.metaKey || ev.altKey) return;
              if (navKeys.indexOf(ev.key) !== -1) return;
              if (ev.key && ev.key.length === 1) {{
                var mapped = arMap[ev.key] || ev.key;
                if (!allowedDigit.test(mapped)) {{
                  ev.preventDefault();
                  ev.stopPropagation();
                  ev.stopImmediatePropagation();
                }}
              }}
            }}, true);

            document.addEventListener('keypress', function(ev) {{
              if (!isTargetInput(ev.target)) return;
              if (ev.ctrlKey || ev.metaKey || ev.altKey) return;
              if (ev.key && ev.key.length === 1) {{
                var mapped = arMap[ev.key] || ev.key;
                if (!allowedDigit.test(mapped)) {{
                  ev.preventDefault();
                  ev.stopPropagation();
                  ev.stopImmediatePropagation();
                }}
              }}
            }}, true);

            document.addEventListener('beforeinput', function(ev) {{
              if (!isTargetInput(ev.target)) return;
              if (ev.inputType && ev.inputType.indexOf('delete') === 0) return;
              if (typeof ev.data === 'string' && ev.data.length > 0) {{
                var clean = normalizeDigits(ev.data);
                if (clean !== ev.data) {{
                  ev.preventDefault();
                  ev.stopPropagation();
                  if (clean.length > 0) {{
                    insertDigitsAtCursor(ev.target, clean);
                  }}
                }}
              }}
            }}, true);

            document.addEventListener('input', function(ev) {{
              if (!isTargetInput(ev.target)) return;
              sanitizeInput(ev.target);
            }}, true);

            document.addEventListener('compositionend', function(ev) {{
              if (!isTargetInput(ev.target)) return;
              sanitizeInput(ev.target);
            }}, true);

            document.addEventListener('paste', function(ev) {{
              if (!isTargetInput(ev.target)) return;
              try {{
                var txt = (ev.clipboardData || window.clipboardData).getData('text') || '';
                var clean = normalizeDigits(txt);
                ev.preventDefault();
                ev.stopPropagation();
                if (clean.length > 0) {{
                  insertDigitsAtCursor(ev.target, clean);
                }}
              }} catch (e) {{}}
            }}, true);

            document.addEventListener('drop', function(ev) {{
              if (!isTargetInput(ev.target)) return;
              try {{
                var txt = (ev.dataTransfer && ev.dataTransfer.getData('text')) || '';
                var clean = normalizeDigits(txt);
                ev.preventDefault();
                ev.stopPropagation();
                if (clean.length > 0) {{
                  insertDigitsAtCursor(ev.target, clean);
                }}
              }} catch (e) {{}}
            }}, true);
          }})();
          `;
          (pDoc.head || pDoc.documentElement).appendChild(sc);
        }}

        function applyAttrsAndFocus() {{
          keys.forEach(function(k) {{
            var inp = pDoc.querySelector('.st-key-' + k + ' input');
            if (inp) {{
              inp.setAttribute('inputmode', 'numeric');
              inp.setAttribute('pattern', '[0-9]*');
              inp.setAttribute('autocomplete', 'off');
            }}
          }});
          // Toggle flashing classes cleanly only when called by a W.O segment frame
          if (dupFrameKey) {{
            pDoc.querySelectorAll('.wo-seg-dup-blink-frame').forEach(function(el) {{
              el.classList.remove('wo-seg-dup-blink-frame');
            }});
            pDoc.querySelectorAll('.wo-seg-dup-blink-input').forEach(function(el) {{
              el.classList.remove('wo-seg-dup-blink-input');
            }});
          }}
          if (dupFrameKey && dupLockKey) {{
            var frameEl = pDoc.querySelector('.st-key-' + dupFrameKey);
            if (frameEl) frameEl.classList.add('wo-seg-dup-blink-frame');
            var lockInp = pDoc.querySelector('.st-key-' + dupLockKey + ' input');
            if (lockInp) {{
              lockInp.classList.add('wo-seg-dup-blink-input');
              if (!pDoc.getElementById('agr-wo-rule03-alert-modal')) {{
                lockInp.focus();
              }}
            }}
          }} else if (focusKey) {{
            var target = pDoc.querySelector('.st-key-' + focusKey + ' input');
            if (target) {{
              target.focus();
              try {{ target.select(); }} catch(e) {{}}
            }}
          }}
        }}

        applyAttrsAndFocus();
        setTimeout(applyAttrsAndFocus, 80);
        setTimeout(applyAttrsAndFocus, 250);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(guard_html, height=1, hidden=True)


def _set_stage1_wo_segments(
    wo_no_or_segs: Any = None,
    *,
    history: Optional[List[Dict[str, Any]]] = None,
    bump_version: bool = True,
) -> Tuple[int, int, int, int]:
    """
    Safely initialize or update Stage 1 Work Order segmented inputs using versioned
    st.session_state['wo_seg_version'] keys to prevent duplicate widget keys or StreamlitAPIException.
    """
    segs: Optional[Tuple[int, int, int, int]] = None
    if isinstance(wo_no_or_segs, (tuple, list)) and len(wo_no_or_segs) == 4:
        try:
            d, mm, yyyy, s = (int(wo_no_or_segs[0]), int(wo_no_or_segs[1]), int(wo_no_or_segs[2]), int(wo_no_or_segs[3]))
            if d >= 1 and 1 <= mm <= 12 and 1000 <= yyyy <= 9999 and s >= 1:
                segs = (d, mm, yyyy, s)
        except Exception:
            segs = None
    elif wo_no_or_segs is not None:
        segs = parse_wo_number_segments(wo_no_or_segs)

    if segs is None:
        hist_src = history if history is not None else get_wo_history()
        segs = predict_next_wo_segments(hist_src)

    if bump_version:
        ver = int(st.session_state.get("wo_seg_version", 0)) + 1
        st.session_state["wo_seg_version"] = ver
    else:
        ver = int(st.session_state.get("wo_seg_version", 0))
        st.session_state["wo_seg_version"] = ver

    d, mm, yyyy, s = segs
    canonical = format_wo_number_canonical(d, mm, yyyy, s)
    st.session_state[f"wo_seg_d_v{ver}"] = str(d)
    st.session_state[f"wo_seg_mm_v{ver}"] = f"{mm:02d}"
    st.session_state[f"wo_seg_yyyy_v{ver}"] = f"{yyyy:04d}"
    st.session_state[f"wo_seg_s_v{ver}"] = str(s)
    st.session_state["agr_wo_number_input"] = canonical
    return segs


def _commit_stage1_wo_record(
    wo_meta: Dict[str, Any],
    *,
    is_updating: bool,
    editing_wo_id: str,
) -> None:
    """Persist a validated Stage 1 Work Order record, reset form state, and trigger Rule_01."""
    history = get_wo_history()
    if is_updating:
        target_edit_id = str(st.session_state.get("editing_wo_original_key") or editing_wo_id).strip()
        replaced = False
        for idx_h, rec_h in enumerate(history):
            if str(rec_h.get("id", "")) == target_edit_id:
                history[idx_h] = wo_meta
                replaced = True
                break
        if not replaced:
            history.append(wo_meta)
        msg_done = f"✅ تم تحديث أمر العمل '{wo_meta['wo_number']}' وحفظ التعديلات بنجاح"
    else:
        history.append(wo_meta)
        msg_done = f"✅ Work Order '{wo_meta['wo_number']}' generated and saved locally on your device!"

    history = persist_wo_history(history)
    st.session_state["agr_last_wo"] = wo_meta
    st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(history)
    st.session_state["_agr_pending_wo_reset_after_save"] = True
    st.session_state["wo_package_panel_open"] = False
    st.session_state["is_creating_wo"] = False
    st.session_state["wo_backdated_pending"] = False
    st.session_state["wo_backdated_payload"] = None

    _clear_wo_ai_proposals()
    st.session_state["agr_wo_success_msg"] = msg_done
    if is_updating:
        show_success_banner(msg_done, scope="screen")
    else:
        show_success_banner(f"تم إنشاء وحفظ أمر العمل '{wo_meta['wo_number']}' بنجاح", scope="screen")


@st.dialog(
    "⚠️ تنبيه — تاريخ أمر الشغل أقدم من أحدث سجل محفوظ",
    width="small",
    dismissible=False,
)
def _show_wo_backdated_confirm_dialog() -> None:
    """
    Centered confirmation modal for backdated (MM, YYYY) Work Order numbers earlier
    than the latest saved record.
    - موافق -> commit & trigger Rule_01
    - عودة -> dismiss & return focus to edit
    """
    payload = st.session_state.get("wo_backdated_payload")
    if not isinstance(payload, dict):
        st.session_state["wo_backdated_pending"] = False
        st.session_state["wo_backdated_payload"] = None
        return

    mode = str(payload.get("mode") or "stage1")
    entered_wo = str(payload.get("entered_wo_no") or "").strip()
    entered_mm = int(payload.get("entered_mm") or 1)
    entered_yyyy = int(payload.get("entered_yyyy") or 2026)
    latest_mm = int(payload.get("latest_mm") or 1)
    latest_yyyy = int(payload.get("latest_yyyy") or 2026)
    latest_wo = str(payload.get("latest_wo_no") or "").strip()

    st.markdown(
        f"""<div dir="auto" style="text-align:center; padding:8px 6px 12px 6px; color:#f8fafc;">
            <div style="font-size:1.0rem; font-weight:900; color:#fde68a; margin-bottom:10px;">
                تأكيد حفظ أمر شغل بتاريخ شهر/سنة سابق (Backdated W.O)
            </div>
            <div style="padding:12px 14px; border-radius:10px;
                background:rgba(120, 53, 15, 0.42); border:1.5px solid rgba(251, 191, 36, 0.72);
                font-size:0.93rem; font-weight:800; line-height:1.7; color:#fef3c7;">
                رقم أمر الشغل المُدخل <span dir="ltr" style="color:#ffffff; background:rgba(15,23,42,0.72); padding:2px 8px; border-radius:6px; font-weight:900;">{html.escape(entered_wo)}</span><br/>
                يرجع إلى شهر/سنة <strong dir="ltr" style="color:#fca5a5;">{entered_mm:02d}-{entered_yyyy:04d}</strong>،
                وهو أقدم من أحدث سجل محفوظ
                <strong dir="ltr" style="color:#86efac;">{latest_mm:02d}-{latest_yyyy:04d}</strong>
                (<span dir="ltr">{html.escape(latest_wo)}</span>).
            </div>
            <div style="margin-top:10px; font-size:0.95rem; font-weight:900; color:#ffffff;">
                هل أنت متأكد من رغبتك في المتابعة والحفظ بهذا الرقم؟
            </div>
        </div>""",
        unsafe_allow_html=True,
    )

    c_ok, c_back = st.columns(2, gap="medium")
    with c_ok:
        if st.button(
            "✅ موافق",
            key="wo_backdated_confirm_btn",
            type="primary",
            width="stretch",
        ):
            if mode == "manager_edit":
                wo_id = str(payload.get("wo_id") or "").strip()
                draft_items = payload.get("draft_items") or []
                edit_draft = payload.get("edit_draft") or {}
                ok_saved, saved_wo_no, err_msg = _commit_manager_qty_edits(wo_id, draft_items, edit_draft)
                st.session_state["wo_backdated_pending"] = False
                st.session_state["wo_backdated_payload"] = None
                if ok_saved:
                    show_success_banner(f"تم حفظ تحديثات أمر العمل '{saved_wo_no}' بنجاح", scope="screen")
                elif err_msg:
                    st.session_state["_agr_live_wo_rule03_modal"] = {
                        "title": "⚠️ تنبيه — خطأ في رقم أمر الشغل",
                        "messages": [err_msg],
                    }
            else:
                wo_meta = payload.get("wo_meta")
                is_updating = bool(payload.get("is_updating", False))
                editing_wo_id = str(payload.get("editing_wo_id") or "").strip()
                if isinstance(wo_meta, dict):
                    _commit_stage1_wo_record(
                        wo_meta,
                        is_updating=is_updating,
                        editing_wo_id=editing_wo_id,
                    )
                else:
                    st.session_state["wo_backdated_pending"] = False
                    st.session_state["wo_backdated_payload"] = None
            st.rerun()
    with c_back:
        if st.button(
            "↩️ عودة",
            key="wo_backdated_return_btn",
            width="stretch",
        ):
            st.session_state["wo_backdated_pending"] = False
            st.session_state["wo_backdated_payload"] = None
            st.session_state["_agr_focus_wo_seg"] = "manager" if mode == "manager_edit" else "stage1"
            if mode == "manager_edit":
                st.session_state["_agr_pin_wo_mgr_scroll"] = True
            st.rerun()


def _render_project_duplicate_error_modal(
    duplicate_name: str,
    target_input_key: str = "agr_proj_add_input",
) -> None:
    """Render a centered red-background warning modal when a Project name already exists; on OK/X, close & focus/select the input."""
    dup_json = json.dumps(str(duplicate_name or ""), ensure_ascii=False)
    key_json = json.dumps(str(target_input_key or "agr_proj_add_input"), ensure_ascii=False)
    nonce_ns = time.time_ns()

    modal_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- proj-dup-nonce:{nonce_ns} --><script>
    (function() {{
      try {{
        var pWin = window.parent || window;
        var pDoc = (pWin && pWin.document) ? pWin.document : document;
        var MODAL_ID = 'agr-proj-duplicate-err-modal';
        var old = pDoc.getElementById(MODAL_ID);
        if (old && old.parentNode) old.parentNode.removeChild(old);
        if (pWin.__agrProjDupKeyHandler) {{
          try {{ pWin.removeEventListener('keydown', pWin.__agrProjDupKeyHandler, true); }} catch(e) {{}}
          pWin.__agrProjDupKeyHandler = null;
        }}

        var dupName = {dup_json};
        var targetKey = {key_json};

        /* Define close + focus handler directly on parent window so it remains active even if the hidden iframe unmounts */
        pWin.__agrCloseProjDupModal = function(ev) {{
          try {{
            if (ev) {{
              if (typeof ev.preventDefault === 'function') ev.preventDefault();
              if (typeof ev.stopPropagation === 'function') ev.stopPropagation();
              if (typeof ev.stopImmediatePropagation === 'function') ev.stopImmediatePropagation();
            }}
          }} catch(e) {{}}
          try {{
            if (pWin.__agrProjDupKeyHandler) {{
              pWin.removeEventListener('keydown', pWin.__agrProjDupKeyHandler, true);
              pWin.__agrProjDupKeyHandler = null;
            }}
          }} catch(e) {{}}
          try {{
            var m = pDoc.getElementById(MODAL_ID);
            if (m && m.parentNode) m.parentNode.removeChild(m);
          }} catch(e) {{}}
          pWin.setTimeout(function() {{
            try {{
              var inp = null;
              if (targetKey) {{
                inp = pDoc.querySelector('.st-key-' + targetKey + ' input');
              }}
              if (!inp) {{
                inp = pDoc.querySelector('[role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stTextInput"] input');
              }}
              if (!inp) {{
                inp = pDoc.querySelector('[role="dialog"] [data-testid="stTextInput"] input');
              }}
              if (inp) {{
                inp.focus();
                if (typeof inp.select === 'function') {{
                  inp.select();
                }}
              }}
            }} catch(e) {{}}
          }}, 45);
          return false;
        }};

        pWin.__agrProjDupKeyHandler = function(ev) {{
          if (!pDoc.getElementById(MODAL_ID)) {{
            try {{ pWin.removeEventListener('keydown', pWin.__agrProjDupKeyHandler, true); }} catch(e) {{}}
            pWin.__agrProjDupKeyHandler = null;
            return;
          }}
          if (ev.key === 'Escape' || ev.key === 'Enter') {{
            pWin.__agrCloseProjDupModal(ev);
          }}
        }};

        var backdrop = pDoc.createElement('div');
        backdrop.id = MODAL_ID;
        backdrop.style.cssText = 'position:fixed;inset:0;z-index:9999999;pointer-events:auto;background:rgba(0,0,0,0.65);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Tahoma,Arial,sans-serif;direction:rtl;';
        backdrop.setAttribute('onclick', 'if(event.target===this && window.__agrCloseProjDupModal){{window.__agrCloseProjDupModal(event);}}');

        var card = pDoc.createElement('div');
        card.style.cssText = 'pointer-events:auto;background:linear-gradient(145deg,#dc2626 0%,#991b1b 100%);border:2.5px solid #fca5a5;border-radius:14px;max-width:520px;width:94%;color:#ffffff;box-shadow:0 22px 60px rgba(220,38,38,0.58),0 0 0 1px rgba(254,202,202,0.32);overflow:hidden;text-align:center;';
        card.setAttribute('onclick', 'event.stopPropagation();');

        var hdr = pDoc.createElement('div');
        hdr.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:rgba(127,29,29,0.88);border-bottom:1.5px solid rgba(254,202,202,0.38);';
        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:16.5px;font-weight:900;color:#ffffff;letter-spacing:0.01em;';
        title.textContent = '⚠️ تنبيه — اسم المشروع مكرر';
        var closeX = pDoc.createElement('button');
        closeX.type = 'button';
        closeX.textContent = '✕';
        closeX.style.cssText = 'pointer-events:auto;background:rgba(255,255,255,0.16);border:1.5px solid #fecaca;color:#ffffff;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;';
        closeX.setAttribute('onclick', 'return window.__agrCloseProjDupModal ? window.__agrCloseProjDupModal(event) : false;');
        hdr.appendChild(title);
        hdr.appendChild(closeX);

        var body = pDoc.createElement('div');
        body.style.cssText = 'padding:22px 24px;font-size:16px;line-height:1.7;color:#ffffff;';

        var mainMsg = pDoc.createElement('div');
        mainMsg.style.cssText = 'font-size:17.5px;font-weight:900;color:#ffffff;margin-bottom:12px;';
        mainMsg.textContent = 'هذا الاسم للمشروع مكرر، الرجاء اختيار اسم آخر.';
        body.appendChild(mainMsg);

        var subBox = pDoc.createElement('div');
        subBox.style.cssText = 'padding:12px 16px;border-radius:10px;background:rgba(0,0,0,0.28);border:1px solid rgba(254,202,202,0.45);font-size:15.5px;font-weight:800;color:#ffffff;';
        subBox.textContent = 'اسم المشروع "' + dupName + '" موجود بالفعل في قائمة المشاريع — اضغط OK لتعديله واختيار اسم آخر.';
        body.appendChild(subBox);

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:13px 20px;background:rgba(0,0,0,0.22);border-top:1px solid rgba(254,202,202,0.30);display:flex;justify-content:center;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'OK';
        okBtn.style.cssText = 'pointer-events:auto;padding:9px 40px;border-radius:8px;border:2px solid #ffffff;background:#b91c1c;color:#ffffff;font-size:16px;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.32);';
        okBtn.setAttribute('onclick', 'return window.__agrCloseProjDupModal ? window.__agrCloseProjDupModal(event) : false;');
        footer.appendChild(okBtn);

        pWin.addEventListener('keydown', pWin.__agrProjDupKeyHandler, true);

        card.appendChild(hdr);
        card.appendChild(body);
        card.appendChild(footer);
        backdrop.appendChild(card);

        /* Mount INSIDE the active Projects Manager [role="dialog"] so BaseWeb focus-lock / inert never blocks OK or X clicks */
        var host = pDoc.querySelector('[role="dialog"]:has(.proj-mgr-dialog-marker)')
                || pDoc.querySelector('[role="dialog"]')
                || pDoc.body;
        host.appendChild(backdrop);
        pWin.setTimeout(function() {{ try {{ okBtn.focus(); }} catch(e) {{}} }}, 35);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(modal_html, height=1, hidden=True)


def _render_project_validation_alert_modal(
    title_text: str,
    main_msg: str,
    sub_msg: str,
    target_input_key: str,
) -> None:
    """
    RULE_03: Render a centered amber/red validation alert modal inside the Projects Manager dialog.
    Keeps the dialog open with existing inputs intact and returns focus/attention to `target_input_key`
    when dismissed via OK, X, backdrop click, Enter, or Escape.
    """
    title_json = json.dumps(str(title_text or "⚠️ تنبيه — بيانات إلزامية ناقصة"), ensure_ascii=False)
    main_json = json.dumps(str(main_msg or "يرجى استكمال جميع الحقول المطلوبة قبل الحفظ."), ensure_ascii=False)
    sub_json = json.dumps(str(sub_msg or ""), ensure_ascii=False)
    key_json = json.dumps(str(target_input_key or ""), ensure_ascii=False)
    nonce_ns = time.time_ns()

    modal_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- proj-val-nonce:{nonce_ns} --><script>
    (function() {{
      try {{
        var pWin = window.parent || window;
        var pDoc = (pWin && pWin.document) ? pWin.document : document;
        var MODAL_ID = 'agr-proj-validation-err-modal';
        var old = pDoc.getElementById(MODAL_ID);
        if (old && old.parentNode) old.parentNode.removeChild(old);
        if (pWin.__agrProjValKeyHandler) {{
          try {{ pWin.removeEventListener('keydown', pWin.__agrProjValKeyHandler, true); }} catch(e) {{}}
          pWin.__agrProjValKeyHandler = null;
        }}

        var titleTxt = {title_json};
        var mainTxt = {main_json};
        var subTxt = {sub_json};
        var targetKey = {key_json};

        pWin.__agrCloseProjValModal = function(ev) {{
          try {{
            if (ev) {{
              if (typeof ev.preventDefault === 'function') ev.preventDefault();
              if (typeof ev.stopPropagation === 'function') ev.stopPropagation();
              if (typeof ev.stopImmediatePropagation === 'function') ev.stopImmediatePropagation();
            }}
          }} catch(e) {{}}
          try {{
            if (pWin.__agrProjValKeyHandler) {{
              pWin.removeEventListener('keydown', pWin.__agrProjValKeyHandler, true);
              pWin.__agrProjValKeyHandler = null;
            }}
          }} catch(e) {{}}
          try {{
            var m = pDoc.getElementById(MODAL_ID);
            if (m && m.parentNode) m.parentNode.removeChild(m);
          }} catch(e) {{}}
          pWin.setTimeout(function() {{
            try {{
              var inp = null;
              if (targetKey) {{
                inp = pDoc.querySelector('.st-key-' + targetKey + ' input');
              }}
              if (!inp) {{
                inp = pDoc.querySelector('[role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stTextInput"] input');
              }}
              if (inp) {{
                inp.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
                inp.focus();
                if (typeof inp.select === 'function') {{
                  inp.select();
                }}
              }}
            }} catch(e) {{}}
          }}, 45);
          return false;
        }};

        pWin.__agrProjValKeyHandler = function(ev) {{
          if (!pDoc.getElementById(MODAL_ID)) {{
            try {{ pWin.removeEventListener('keydown', pWin.__agrProjValKeyHandler, true); }} catch(e) {{}}
            pWin.__agrProjValKeyHandler = null;
            return;
          }}
          if (ev.key === 'Escape' || ev.key === 'Enter') {{
            pWin.__agrCloseProjValModal(ev);
          }}
        }};

        var backdrop = pDoc.createElement('div');
        backdrop.id = MODAL_ID;
        backdrop.style.cssText = 'position:fixed;inset:0;z-index:9999999;pointer-events:auto;background:rgba(0,0,0,0.65);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Tahoma,Arial,sans-serif;direction:rtl;';
        backdrop.setAttribute('onclick', 'if(event.target===this && window.__agrCloseProjValModal){{window.__agrCloseProjValModal(event);}}');

        var card = pDoc.createElement('div');
        card.style.cssText = 'pointer-events:auto;background:linear-gradient(145deg,#b45309 0%,#991b1b 100%);border:2.5px solid #fcd34d;border-radius:14px;max-width:520px;width:94%;color:#ffffff;box-shadow:0 22px 60px rgba(180,83,9,0.56),0 0 0 1px rgba(254,243,199,0.34);overflow:hidden;text-align:center;';
        card.setAttribute('onclick', 'event.stopPropagation();');

        var hdr = pDoc.createElement('div');
        hdr.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:rgba(120,53,15,0.88);border-bottom:1.5px solid rgba(253,224,71,0.42);';
        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:16.5px;font-weight:900;color:#fef3c7;letter-spacing:0.01em;';
        title.textContent = titleTxt;
        var closeX = pDoc.createElement('button');
        closeX.type = 'button';
        closeX.textContent = '✕';
        closeX.style.cssText = 'pointer-events:auto;background:rgba(255,255,255,0.16);border:1.5px solid #fde68a;color:#ffffff;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;';
        closeX.setAttribute('onclick', 'return window.__agrCloseProjValModal ? window.__agrCloseProjValModal(event) : false;');
        hdr.appendChild(title);
        hdr.appendChild(closeX);

        var body = pDoc.createElement('div');
        body.style.cssText = 'padding:22px 24px;font-size:16px;line-height:1.7;color:#ffffff;';

        var mainEl = pDoc.createElement('div');
        mainEl.style.cssText = 'font-size:17px;font-weight:900;color:#ffffff;margin-bottom:10px;';
        mainEl.textContent = mainTxt;
        body.appendChild(mainEl);

        if (subTxt) {{
          var subBox = pDoc.createElement('div');
          subBox.style.cssText = 'padding:11px 15px;border-radius:10px;background:rgba(0,0,0,0.28);border:1px solid rgba(253,224,71,0.45);font-size:14.5px;font-weight:800;color:#fef3c7;';
          subBox.textContent = subTxt;
          body.appendChild(subBox);
        }}

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:13px 20px;background:rgba(0,0,0,0.22);border-top:1px solid rgba(253,224,71,0.32);display:flex;justify-content:center;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'حسناً (OK)';
        okBtn.style.cssText = 'pointer-events:auto;padding:9px 36px;border-radius:8px;border:2px solid #fef3c7;background:#991b1b;color:#ffffff;font-size:15.5px;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.32);';
        okBtn.setAttribute('onclick', 'return window.__agrCloseProjValModal ? window.__agrCloseProjValModal(event) : false;');
        footer.appendChild(okBtn);

        pWin.addEventListener('keydown', pWin.__agrProjValKeyHandler, true);

        card.appendChild(hdr);
        card.appendChild(body);
        card.appendChild(footer);
        backdrop.appendChild(card);

        var host = pDoc.querySelector('[role="dialog"]:has(.proj-mgr-dialog-marker)')
                || pDoc.querySelector('[role="dialog"]')
                || pDoc.body;
        host.appendChild(backdrop);
        pWin.setTimeout(function() {{ try {{ okBtn.focus(); }} catch(e) {{}} }}, 35);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(modal_html, height=1, hidden=True)


def _render_wo_save_success_toast(
    wo_number: str,
    project_site: str = "",
    contractor: str = "",
    items_count: int = 0,
    grand_total: float = 0.0,
    is_update: bool = False,
) -> None:
    """Render a centered green success message for 3 seconds after saving a Work Order."""
    wo_no_json = json.dumps(str(wo_number or ""), ensure_ascii=False)
    site_json = json.dumps(str(project_site or ""), ensure_ascii=False)
    contractor_json = json.dumps(str(contractor or ""), ensure_ascii=False)
    total_str_json = json.dumps(f"{float(grand_total or 0.0):,.2f}", ensure_ascii=False)
    title_prefix_json = json.dumps(
        "✅ تم تحديث وحفظ الـ Work Order رقم " if is_update else "✅ تم حفظ الـ Work Order رقم ",
        ensure_ascii=False,
    )
    nonce_ns = time.time_ns()

    toast_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- wo-ok-nonce:{nonce_ns} --><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var TOAST_ID = 'agr-wo-save-ok-toast';
        var old = pDoc.getElementById(TOAST_ID);
        if (old) old.remove();

        var woNo = {wo_no_json};
        var siteName = {site_json};
        var contractorName = {contractor_json};
        var totalStr = {total_str_json};
        var titlePrefix = {title_prefix_json};

        var box = pDoc.createElement('div');
        box.id = TOAST_ID;
        box.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);z-index:999999;background:linear-gradient(145deg,#065f46 0%,#064e3b 100%);border:2.5px solid #10b981;border-radius:14px;padding:22px 32px;min-width:360px;max-width:580px;width:90%;text-align:center;color:#ffffff;font-family:Segoe UI,Tahoma,Arial,sans-serif;direction:rtl;box-shadow:0 22px 60px rgba(16,185,129,0.52),0 0 0 1px rgba(167,243,208,0.28);transition:opacity 0.35s ease;';

        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:18px;font-weight:900;color:#ffffff;margin-bottom:10px;line-height:1.45;';
        title.textContent = titlePrefix + woNo + ' بنجاح';

        var details = [];
        if (siteName) details.push('المشروع / الموقع: ' + siteName);
        if (contractorName) details.push('المقاول / الشركة: ' + contractorName);

        box.appendChild(title);

        if (details.length > 0) {{
          var sub1 = pDoc.createElement('div');
          sub1.style.cssText = 'font-size:15px;font-weight:700;color:#ecfdf5;margin-bottom:6px;line-height:1.5;';
          sub1.textContent = details.join('  |  ');
          box.appendChild(sub1);
        }}

        var sub2 = pDoc.createElement('div');
        sub2.style.cssText = 'font-size:14.5px;font-weight:800;color:#a7f3d0;';
        sub2.textContent = 'عدد البنود: {int(items_count)}  |  الإجمالي: ' + totalStr + ' EGP';
        box.appendChild(sub2);

        pDoc.body.appendChild(box);

        setTimeout(function() {{
          try {{
            box.style.opacity = '0';
            setTimeout(function() {{ try {{ box.remove(); }} catch(e) {{}} }}, 360);
          }} catch(e) {{}}
        }}, 3000);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(toast_html, height=1, hidden=True)


# ═════════════════════════════════════════════════════════════════════════════
# Resizable Interactive LTR Agreement Items Table Builder
# ═════════════════════════════════════════════════════════════════════════════

def _build_agreement_resizable_table_html(
    filtered_df: pd.DataFrame,
    excel_cols: List[str],
    code_col: Optional[str],
    desc_col: Optional[str],
    unit_col: Optional[str],
    price_cols: List[str],
    numeric_cols: set,
    cart: Dict[str, Dict[str, Any]],
    sheet_sig: str,
    draft: Optional[Dict[str, Dict[str, Any]]] = None,
    cart_ver: int = 0,
    selected_section: str = "Show all",
    preview_only: bool = False,
    in_popup: bool = False,
) -> str:
    """
    Build an LTR, English-only, non-sortable HTML table inside iframe with:
    - BOQ-style orange & blue headers
    - Mouse-drag column width resizing (⟷) persisted in localStorage
    - Mouse-drag row height resizing (↕) persisted in localStorage
    - Dedicated mutually-exclusive 'Select' column right next to each price column
    - 'Req. Quantity', 'Estimated cost', and stateful 'إضافة' (Add ✓) columns
    """
    draft_map: Dict[str, Dict[str, Any]] = draft if isinstance(draft, dict) else {}
    col_specs: List[Dict[str, Any]] = []
    qty_inserted = False
    for c in excel_cols:
        if c in price_cols:
            if not qty_inserted:
                col_specs.append({"kind": "qty", "name": "Req. Quantity", "label": "Req. Quantity"})
                qty_inserted = True
            col_specs.append({"kind": "price", "name": c, "label": c})
            col_specs.append({"kind": "select", "name": f"__sel__{c}", "label": "Select", "price_col": c})
        elif c == code_col:
            col_specs.append({"kind": "code", "name": c, "label": c})
        elif c == desc_col:
            col_specs.append({"kind": "desc", "name": c, "label": c})
        elif c == unit_col:
            col_specs.append({"kind": "unit", "name": c, "label": c})
            if not qty_inserted:
                col_specs.append({"kind": "qty", "name": "Req. Quantity", "label": "Req. Quantity"})
                qty_inserted = True
        else:
            col_specs.append({"kind": "other", "name": c, "label": c})

    if not qty_inserted:
        col_specs.append({"kind": "qty", "name": "Req. Quantity", "label": "Req. Quantity"})
    col_specs.append({"kind": "est_cost", "name": "Estimated cost", "label": "Estimated cost"})
    col_specs.append({"kind": "add_action", "name": "إضافة", "label": "Add"})

    n_cols = len(col_specs)

    col_weights: List[float] = []
    min_widths: List[int] = []
    for spec in col_specs:
        k = spec["kind"]
        if k == "code":
            col_weights.append(0.80)
            min_widths.append(54)
        elif k == "desc":
            col_weights.append(3.40)
            min_widths.append(135)
        elif k == "unit":
            col_weights.append(0.60)
            min_widths.append(46)
        elif k == "price":
            col_weights.append(1.08)
            min_widths.append(72)
        elif k == "select":
            col_weights.append(0.55)
            min_widths.append(46)
        elif k == "qty":
            col_weights.append(0.98)
            min_widths.append(78)
        elif k == "est_cost":
            col_weights.append(1.12)
            min_widths.append(82)
        elif k == "add_action":
            col_weights.append(0.68)
            min_widths.append(54)
        else:
            col_weights.append(0.95)
            min_widths.append(60)

    total_w = sum(col_weights) or 1.0
    default_ratios = [round(w / total_w, 5) for w in col_weights]

    colgroup_html = "".join(
        f'<col id="agr-col-{i}" style="width: {(w / total_w) * 100.0:.2f}%;">'
        for i, w in enumerate(col_weights)
    )

    th_parts: List[str] = []
    for i, spec in enumerate(col_specs):
        th_cls = "agr-th agr-th-orange"
        if spec["kind"] in ("qty", "select") and (i + 1 < n_cols) and col_specs[i + 1]["kind"] in ("price", "est_cost"):
            th_cls += " price-group-divider-r"
        col_resizer_html = (
            f'<div class="col-resizer" data-col="{i}" title="Drag with mouse to resize column width"></div>'
            if i < n_cols - 1 else ""
        )
        th_parts.append(
            f'<th class="{th_cls}">'
            f'<span class="th-main-title">{html.escape(str(spec["label"]))}</span>'
            f'{col_resizer_html}'
            f'<div class="row-resizer" data-row="header" title="Drag with mouse to resize header row height"></div>'
            f'</th>'
        )
    thead_row_html = "".join(th_parts)

    tbody_parts: List[str] = []
    if filtered_df.empty:
        tbody_parts.append(
            f'<tr><td colspan="{n_cols}" style="padding:28px; text-align:center; color:#94a3b8; font-weight:700; font-size:0.88rem;">'
            f'No matching items found.</td></tr>'
        )
    else:
        for row_idx, (_, r) in enumerate(filtered_df.iterrows()):
            rk = str(r["_row_key"])
            rk_esc = html.escape(rk, quote=True)
            code_val = clean_cell_str(r[code_col]) if code_col else ""
            desc_val = clean_cell_str(r[desc_col]) if desc_col else ""
            unit_val = clean_cell_str(r[unit_col]) if unit_col else ""
            all_prices_empty = all(clean_cell_str(r[pc]) == "" for pc in price_cols) if price_cols else True

            hay_text = " ".join(clean_cell_str(r[c]) for c in excel_cols).lower()
            hay_esc = html.escape(hay_text, quote=True)

            is_section_banner = (code_val == "") and (unit_val == "") and all_prices_empty and (desc_val != "")
            if is_section_banner:
                tbody_parts.append(
                    f'<tr class="agr-row agr-section-row" data-row-idx="{row_idx}" data-search="{hay_esc}">'
                    f'<td colspan="{n_cols}" class="agr-td agr-section-td">'
                    f'<div class="agr-section-inner">📌 {html.escape(desc_val)}</div>'
                    f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                    f'</td></tr>'
                )
                continue

            in_cart = rk in cart
            draft_entry = draft_map.get(rk)
            if in_cart:
                cur_qty = round(clean_float(
                    draft_entry.get("qty", cart[rk].get("qty", 0.0)) if isinstance(draft_entry, dict) else cart[rk].get("qty", 0.0),
                    0.0,
                ), 2)
                cur_sel_pcol = str(
                    (draft_entry.get("selected_price_col") if isinstance(draft_entry, dict) else None)
                    or cart[rk].get("selected_price_col")
                    or ""
                )
            elif isinstance(draft_entry, dict):
                cur_qty = round(clean_float(draft_entry.get("qty", 0.0), 0.0), 2)
                cur_sel_pcol = str(draft_entry.get("selected_price_col") or "")
            else:
                cur_qty = 0.0
                cur_sel_pcol = ""

            sel_price_val = round(clean_float(r[cur_sel_pcol], 0.0), 2) if (cur_sel_pcol and cur_sel_pcol in r) else 0.0
            est_cost_val = round(cur_qty * sel_price_val, 2) if (cur_sel_pcol and cur_qty > 0) else 0.0
            est_cost_str = f"{est_cost_val:,.2f}" if est_cost_val > 0 else "0.00"

            qty_str = f"{cur_qty:.2f}" if cur_qty > 0 else "0"
            zebra_cls = "agr-even-row" if (row_idx % 2 == 0) else "agr-odd-row"
            sel_cls = " agr-row-selected" if in_cart else ""

            added_pcol_esc = html.escape(str(cart[rk].get("selected_price_col") or "") if in_cart else "", quote=True)
            added_qty_str = f"{round(clean_float(cart[rk].get('qty', 0.0), 0.0), 2):.2f}" if in_cart else "0.00"

            tds: List[str] = []
            for col_i, spec in enumerate(col_specs):
                k = spec["kind"]
                if k == "code":
                    tds.append(
                        f'<td class="agr-td cell-code">'
                        f'<div class="cell-center-wrap">{html.escape(clean_cell_str(r[spec["name"]]) or "—")}</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "desc":
                    tds.append(
                        f'<td class="agr-td cell-desc">'
                        f'<div class="cell-desc-wrap" dir="auto">{html.escape(clean_cell_str(r[spec["name"]]))}</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "unit":
                    tds.append(
                        f'<td class="agr-td cell-unit">'
                        f'<div class="cell-center-wrap">{html.escape(clean_cell_str(r[spec["name"]]) or "—")}</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "price":
                    p_raw = r[spec["name"]]
                    num_str = "—" if clean_cell_str(p_raw) == "" else f"{clean_float(p_raw, 0.0):,.2f}"
                    tds.append(
                        f'<td class="agr-td cell-price-ml">'
                        f'<div class="cell-center-wrap">{num_str}</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "select":
                    p_col_name = spec["price_col"]
                    p_col_esc = html.escape(p_col_name, quote=True)
                    p_val_num = round(clean_float(r[p_col_name], 0.0), 2) if p_col_name in r else 0.0
                    chk_attr = "" if preview_only else (" checked" if (cur_sel_pcol == p_col_name) else "")
                    dis_attr = ' disabled style="opacity:0.42; pointer-events:none; cursor:not-allowed;"' if preview_only else ""
                    div_cls = " price-group-divider-r" if ((col_i + 1 < n_cols) and col_specs[col_i + 1]["kind"] in ("price", "est_cost")) else ""
                    tds.append(
                        f'<td class="agr-td cell-sel-ml{div_cls}">'
                        f'<div class="cell-center-wrap">'
                        f'<input type="checkbox" class="agr-price-chk" data-rk="{rk_esc}" data-pcol="{p_col_esc}" data-price="{p_val_num:.2f}"{chk_attr}{dis_attr} />'
                        f'</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "qty":
                    div_cls = " price-group-divider-r" if ((col_i + 1 < n_cols) and col_specs[col_i + 1]["kind"] in ("price", "est_cost")) else ""
                    dis_q_attr = ' disabled readonly style="opacity:0.48; pointer-events:none; cursor:not-allowed;"' if preview_only else ""
                    tds.append(
                        f'<td class="agr-td cell-qty{div_cls}">'
                        f'<div class="cell-center-wrap">'
                        f'<input type="number" class="agr-qty-input" min="0" step="1" value="{"0" if preview_only else qty_str}" data-rk="{rk_esc}"{dis_q_attr} />'
                        f'</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "est_cost":
                    tds.append(
                        f'<td class="agr-td cell-est-cost">'
                        f'<div class="cell-center-wrap"><span class="agr-est-val" data-rk="{rk_esc}">{"—" if preview_only else est_cost_str}</span></div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "add_action":
                    if preview_only:
                        tds.append(
                            f'<td class="agr-td cell-add-action">'
                            f'<div class="cell-center-wrap">'
                            f'<button type="button" class="agr-add-btn agr-add-btn-pending" disabled '
                            f'style="opacity:0.38; pointer-events:none; cursor:not-allowed;" '
                            f'title="Preview mode only — selection disabled" aria-label="إضافة">✓</button>'
                            f'</div>'
                            f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                            f'</td>'
                        )
                    else:
                        btn_state_cls = "agr-add-btn-added" if in_cart else "agr-add-btn-pending"
                        btn_title = (
                            "Added to Work Order Items (change rate/quantity and click again to update)"
                            if in_cart
                            else "Add item to Work Order Items (requires Rate Selection and Quantity > 0)"
                        )
                        tds.append(
                            f'<td class="agr-td cell-add-action">'
                            f'<div class="cell-center-wrap">'
                            f'<button type="button" class="agr-add-btn {btn_state_cls}" '
                            f'data-rk="{rk_esc}" data-added="{"1" if in_cart else "0"}" '
                            f'data-added-pcol="{added_pcol_esc}" data-added-qty="{added_qty_str}" '
                            f'title="{html.escape(btn_title, quote=True)}" aria-label="إضافة">✓</button>'
                            f'</div>'
                            f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                            f'</td>'
                        )
                else:
                    tds.append(
                        f'<td class="agr-td cell-unit">'
                        f'<div class="cell-center-wrap">{html.escape(clean_cell_str(r[spec["name"]]) or "—")}</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )

            tbody_parts.append(
                f'<tr class="agr-row {zebra_cls}{sel_cls}" data-row-idx="{row_idx}" data-rk="{rk_esc}" data-search="{hay_esc}">'
                + "".join(tds) +
                f'</tr>'
            )
        tbody_parts.append(
            f'<tr id="agr-no-match-row" style="display:none;">'
            f'<td colspan="{n_cols}" style="padding:28px; text-align:center; color:#94a3b8; font-weight:700; font-size:0.88rem;">'
            f'No matching items found.</td></tr>'
        )

    tbody_joined = "".join(tbody_parts)
    default_ratios_json = json.dumps(default_ratios)
    min_widths_json = json.dumps(min_widths)
    col_storage_key = f"agr_col_widths_v4_{sheet_sig}_{n_cols}"
    row_storage_key = f"agr_row_heights_v2_{sheet_sig}"

    return f"""<!DOCTYPE html><!-- agr-cart-ver:{int(cart_ver)} -->
<html lang="en" dir="ltr">
<head>
<meta charset="utf-8" />
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  html, body {{
    background: transparent;
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    color: #f8fafc;
    direction: ltr;
    overflow: hidden;
  }}
  #agr-root-container {{
    width: 100%;
    direction: ltr;
    padding: 2px 0 4px 0;
  }}

  /* ── Top Banner ── */
  .agr-top-banner {{
    background: linear-gradient(135deg, #162032 0%, #1e293b 100%);
    border: 1px solid rgba(148, 163, 184, 0.30);
    border-radius: 10px;
    padding: 8px 12px;
    margin-bottom: 8px;
    box-shadow: 0 3px 10px rgba(0, 0, 0, 0.24);
  }}
  .agr-top-flex {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }}
  .agr-title-group {{
    display: flex;
    flex-direction: column;
    gap: 2px;
  }}
  .agr-main-title {{
    font-size: 0.86rem;
    font-weight: 900;
    color: #7dd3fc;
  }}
  .agr-sub-badge {{
    font-size: 0.72rem;
    font-weight: 700;
    color: #94a3b8;
  }}
  .agr-actions-group {{
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }}
  .agr-save-status {{
    display: none;
    align-items: center;
    padding: 3px 9px;
    border-radius: 6px;
    background: rgba(47, 125, 87, 0.20);
    border: 1px solid rgba(110, 179, 143, 0.45);
    color: #a7f3d0;
    font-size: 0.74rem;
    font-weight: 800;
  }}
  .agr-reset-btn {{
    padding: 4px 11px;
    border-radius: 7px;
    border: 1px solid rgba(148, 163, 184, 0.40);
    background: rgba(51, 65, 85, 0.55);
    color: #e2e8f0;
    font-size: 0.74rem;
    font-weight: 800;
    cursor: pointer;
    transition: all 0.15s ease;
    font-family: inherit;
  }}
  .agr-reset-btn:hover {{
    background: rgba(71, 85, 105, 0.75);
    border-color: rgba(203, 213, 225, 0.55);
    color: #ffffff;
  }}
  .agr-empty-btn {{
    padding: 4px 11px;
    border-radius: 7px;
    border: 1px solid rgba(185, 110, 118, 0.55);
    background: rgba(127, 57, 66, 0.28);
    color: #e2c2c6;
    font-size: 0.74rem;
    font-weight: 800;
    cursor: pointer;
    transition: all 0.15s ease;
    font-family: inherit;
  }}
  .agr-empty-btn:hover:not(:disabled) {{
    background: rgba(159, 74, 84, 0.48);
    border-color: rgba(212, 142, 150, 0.70);
    color: #ffffff;
  }}
  .agr-empty-btn:disabled {{
    opacity: 0.42;
    cursor: not-allowed;
  }}

  /* ── Unified Table Wrapper ── */
  .agr-table-wrapper {{
    width: 100%;
    max-height: 520px;
    border: 1px solid rgba(148, 163, 184, 0.32);
    border-radius: 10px;
    background: #0f172a;
    box-shadow: 0 6px 18px rgba(0, 0, 0, 0.32);
    overflow-x: hidden;
    overflow-y: auto;
    position: relative;
  }}
  table#agr-items-table {{
    width: 100% !important;
    min-width: 100% !important;
    max-width: 100% !important;
    table-layout: fixed;
    border-collapse: collapse;
    border-spacing: 0;
    direction: ltr;
    background: #0f172a;
  }}

  /* ── Sticky Calm Slate & Soft Blue Column Header Panels ── */
  thead.agr-thead {{
    position: sticky;
    top: 0;
    z-index: 40;
    background: #0f172a;
  }}
  thead.agr-thead tr.agr-header-row {{
    height: 40px;
  }}
  th.agr-th {{
    position: relative;
    padding: 5px 4px;
    vertical-align: middle;
    text-align: center;
    border-bottom: 1.5px solid rgba(148, 163, 184, 0.35);
    user-select: text;
    -webkit-user-select: text;
    cursor: text;
    overflow: visible;
  }}
  th.agr-th .th-main-title,
  .agr-main-title,
  .agr-sub-badge {{
    user-select: text;
    -webkit-user-select: text;
    cursor: text;
  }}
  th.agr-th-orange {{
    background: linear-gradient(180deg, #1e293b 0%, #172133 100%);
    border-right: 1px solid rgba(148, 163, 184, 0.22);
  }}
  th.agr-th-orange:last-child {{
    border-right: none;
  }}
  th.agr-th-orange .th-main-title {{
    display: block;
    font-size: 0.72rem;
    font-weight: 800;
    color: #7dd3fc;
    text-shadow: none;
    line-height: 1.25;
  }}
  th.agr-th-blue {{
    background: linear-gradient(180deg, #1b2a3d 0%, #162233 100%);
    border-right: 1px solid rgba(148, 163, 184, 0.22);
    border-bottom: 1.5px solid rgba(125, 211, 252, 0.35);
  }}
  th.agr-th-blue .th-main-title {{
    display: block;
    font-size: 0.72rem;
    font-weight: 800;
    color: #7dd3fc;
    text-shadow: none;
    line-height: 1.25;
  }}

  /* ── Section Banner Rows ── */
  tr.agr-section-row td.agr-section-td {{
    background: linear-gradient(90deg, #1c2738 0%, #24334a 50%, #1c2738 100%);
    border-bottom: 1px solid rgba(148, 163, 184, 0.35);
    padding: 6px 12px;
  }}
  .agr-section-inner {{
    font-size: 0.78rem;
    font-weight: 800;
    color: #e2e8f0;
    text-shadow: none;
    text-align: left;
  }}

  /* ── Data Rows & Cells ── */
  tr.agr-row {{
    transition: background-color 0.12s ease;
    min-height: 32px;
  }}
  tr.agr-even-row {{
    background-color: #0f172a;
  }}
  tr.agr-odd-row {{
    background-color: #162032;
  }}
  tr.agr-row:hover:not(.agr-section-row) {{
    background-color: rgba(51, 65, 85, 0.50);
  }}
  tr.agr-row-selected {{
    background-color: rgba(30, 58, 52, 0.45) !important;
  }}
  td.agr-td {{
    position: relative;
    vertical-align: middle;
    border-bottom: 1px solid rgba(148, 163, 184, 0.16);
    border-right: 1px solid rgba(148, 163, 184, 0.14);
    overflow: visible;
  }}
  td.agr-td:last-child {{
    border-right: none;
  }}
  .cell-center-wrap {{
    display: flex;
    align-items: center;
    justify-content: center;
    text-align: center;
    width: 100%;
    height: 100%;
    padding: 4px 4px;
    white-space: normal;
    word-wrap: break-word;
    user-select: text;
  }}
  td.cell-code .cell-center-wrap {{
    font-size: 0.75rem;
    font-weight: 800;
    color: #cbd5e1;
  }}
  td.cell-desc {{
    background: rgba(148, 163, 184, 0.02);
  }}
  .cell-desc-wrap {{
    padding: 5px 8px;
    font-size: 0.75rem;
    font-weight: 600;
    color: #e2e8f0;
    line-height: 1.4;
    text-align: left;
    white-space: normal;
    word-wrap: break-word;
    overflow-wrap: break-word;
    user-select: text;
  }}
  td.cell-unit .cell-center-wrap {{
    font-size: 0.74rem;
    font-weight: 700;
    color: #cbd5e1;
  }}
  td.cell-price-ml {{
    background: rgba(148, 163, 184, 0.04);
  }}
  td.cell-price-ml .cell-center-wrap {{
    font-size: 0.75rem;
    font-weight: 800;
    color: #93c5fd;
  }}
  td.cell-sel-ml {{
    background: rgba(148, 163, 184, 0.04);
  }}
  th.agr-th.price-group-divider-r {{
    border-right: 2px solid rgba(148, 163, 184, 0.42) !important;
    box-shadow: none;
  }}
  td.agr-td.price-group-divider-r {{
    border-right: 2px solid rgba(148, 163, 184, 0.35) !important;
    box-shadow: none;
  }}
  .agr-price-chk {{
    width: 17px;
    height: 17px;
    accent-color: #64748b;
    cursor: pointer;
  }}

  /* ── Req. Quantity & Estimated Cost Cells ── */
  .agr-qty-input {{
    width: 92%;
    max-width: 105px;
    padding: 3px 6px;
    border-radius: 5px;
    border: 1px solid rgba(148, 163, 184, 0.38);
    background: #131d2e;
    color: #e2e8f0;
    font-size: 0.76rem;
    font-weight: 700;
    text-align: center;
    outline: none;
    transition: border-color 0.15s ease;
  }}
  .agr-qty-input:focus {{
    border-color: #94a3b8;
    box-shadow: 0 0 0 2px rgba(148, 163, 184, 0.22);
  }}
  td.cell-est-cost {{
    background: rgba(47, 125, 87, 0.08);
  }}
  td.cell-est-cost .agr-est-val {{
    font-size: 0.78rem;
    font-weight: 800;
    color: #86efac;
    text-shadow: none;
  }}
  td.cell-add-action {{
    background: rgba(15, 23, 42, 0.35);
  }}
  .agr-add-btn {{
    width: 34px;
    height: 28px;
    border-radius: 7px;
    font-size: 0.98rem;
    font-weight: 900;
    color: #ffffff;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    line-height: 1;
    transition: transform 0.12s ease, background-color 0.18s ease, box-shadow 0.18s ease, border-color 0.18s ease;
    font-family: inherit;
    outline: none;
  }}
  .agr-add-btn-pending {{
    background: #dc2626;
    border: 1px solid #f87171;
    color: #ffffff;
    box-shadow: 0 2px 6px rgba(185, 28, 28, 0.42);
  }}
  .agr-add-btn-pending:hover {{
    background: #b91c1c;
    border-color: #fca5a5;
    color: #ffffff;
    transform: translateY(-1px);
    box-shadow: 0 3px 10px rgba(185, 28, 28, 0.52);
  }}
  .agr-add-btn-added {{
    background: #16a34a;
    border: 1px solid #4ade80;
    color: #ffffff;
    box-shadow: 0 2px 6px rgba(22, 163, 74, 0.40);
  }}
  .agr-add-btn-added:hover {{
    background: #15803d;
    border-color: #86efac;
    color: #ffffff;
    transform: translateY(-1px);
    box-shadow: 0 3px 10px rgba(22, 163, 74, 0.50);
  }}
  @keyframes agrBtnShake {{
    0%, 100% {{ transform: translateX(0); }}
    20% {{ transform: translateX(-4px); }}
    40% {{ transform: translateX(4px); }}
    60% {{ transform: translateX(-3px); }}
    80% {{ transform: translateX(3px); }}
  }}
  .agr-btn-shake {{
    animation: agrBtnShake 0.32s ease;
  }}

  /* ── Mouse Resize Handles ── */
  .col-resizer {{
    position: absolute;
    top: 0;
    bottom: 0;
    right: -5px;
    width: 10px;
    cursor: col-resize;
    z-index: 50;
    background: transparent;
    transition: background-color 0.15s ease;
  }}
  .col-resizer:hover,
  .col-resizer.active-resize {{
    background: rgba(249, 115, 22, 0.85);
    box-shadow: 0 0 8px rgba(249, 115, 22, 0.9);
  }}
  .row-resizer {{
    position: absolute;
    left: 0;
    right: 0;
    bottom: -4px;
    height: 8px;
    cursor: row-resize;
    z-index: 30;
    background: transparent;
    transition: background-color 0.15s ease;
  }}
  .row-resizer:hover,
  .row-resizer.active-resize {{
    background: rgba(56, 189, 248, 0.85);
    box-shadow: 0 0 8px rgba(56, 189, 248, 0.9);
  }}
  body.is-resizing-col,
  body.is-resizing-col * {{
    cursor: col-resize !important;
    user-select: none !important;
  }}
  body.is-resizing-row,
  body.is-resizing-row * {{
    cursor: row-resize !important;
    user-select: none !important;
  }}
</style>
</head>
<body>
<div id="agr-root-container" dir="ltr">
  <div class="agr-top-banner">
    <div class="agr-top-flex">
      <div class="agr-title-group">
        <span class="agr-main-title">📋 Agreement Items Table (Excel Sheet Order — LTR)</span>
        <span class="agr-sub-badge">
          Showing <span id="agr-showing-count">{len(filtered_df)}</span> item(s) • Drag column borders (⟷) or row borders (↕) with mouse to resize widths &amp; heights
        </span>
      </div>
      <div class="agr-actions-group">
        <span id="agr-save-indicator" class="agr-save-status">💾 Synced</span>
        <button type="button" id="agr-empty-sel-btn" class="agr-empty-btn" title="Clear all selected items from the Work Order cart"{' disabled' if len(cart) == 0 else ''}>
          🗑️ Empty all Selection
        </button>
        <button type="button" id="agr-reset-dims-btn" class="agr-reset-btn" title="Reset column widths and row heights to defaults">
          ↺ Reset Table Dimensions
        </button>
      </div>
    </div>
  </div>

  <div class="agr-table-wrapper" id="agr-table-wrapper">
    <table id="agr-items-table" dir="ltr">
      <colgroup>
        {colgroup_html}
      </colgroup>
      <thead class="agr-thead">
        <tr class="agr-header-row" id="agr-header-tr" data-row-idx="header">
          {thead_row_html}
        </tr>
      </thead>
      <tbody id="agr-tbody">
        {tbody_joined}
      </tbody>
    </table>
  </div>
</div>

<script>
(function() {{
  const COL_STORAGE_KEY = '{col_storage_key}';
  const ROW_STORAGE_KEY = '{row_storage_key}';
  const N_COLS = {n_cols};
  const DEFAULT_RATIOS = {default_ratios_json};
  const MIN_COL_WIDTHS = {min_widths_json};
  let knownCartCount = {len(cart)};

  const table = document.getElementById('agr-items-table');
  const wrapper = document.getElementById('agr-table-wrapper');
  const rootContainer = document.getElementById('agr-root-container');
  const cols = [];
  for (let i = 0; i < N_COLS; i++) {{
    cols.push(document.getElementById('agr-col-' + i));
  }}

  let hasInitializedVisibleWidth = false;

  function updateIframeHeight() {{
    try {{
      if (!rootContainer) return;
      const rect = rootContainer.getBoundingClientRect();
      const contentH = Math.ceil(rect.height || rootContainer.scrollHeight || rootContainer.offsetHeight || 0);
      if (contentH < 120) return;
      const h = contentH + 8;
      if (window.frameElement) {{
        window.frameElement.style.height = h + 'px';
        window.frameElement.style.minHeight = h + 'px';
        window.frameElement.style.maxHeight = h + 'px';
        window.frameElement.setAttribute('height', String(h));
        let p = window.frameElement.parentElement;
        let depth = 0;
        while (p && depth < 5) {{
          const testId = (p.getAttribute && p.getAttribute('data-testid')) || '';
          const cls = (typeof p.className === 'string') ? p.className : '';
          if (
            testId === 'stVerticalBlock' || testId === 'stVerticalBlockBorderWrapper' ||
            testId === 'stExpander' || testId === 'stExpanderDetails' ||
            testId === 'stColumn' || testId === 'stMainBlockContainer' ||
            cls.indexOf('stExpander') !== -1 ||
            p.tagName === 'DETAILS' || p.tagName === 'SECTION' || p.tagName === 'MAIN' || p.tagName === 'BODY'
          ) break;
          p.style.height = h + 'px';
          p.style.minHeight = h + 'px';
          p.style.maxHeight = h + 'px';
          p = p.parentElement;
          depth++;
        }}
      }}
    }} catch (e) {{}}
  }}

  if (typeof ResizeObserver !== 'undefined' && rootContainer) {{
    const ro = new ResizeObserver(function() {{
      if (wrapper && wrapper.clientWidth > 350 && !hasInitializedVisibleWidth) {{
        hasInitializedVisibleWidth = true;
        initColumnWidths(false);
        initRowHeights(false);
      }}
      updateIframeHeight();
    }});
    ro.observe(rootContainer);
    if (wrapper) ro.observe(wrapper);
  }}

  function initColumnWidths(forceDefault) {{
    let savedWidths = null;
    if (!forceDefault) {{
      try {{
        const raw = localStorage.getItem(COL_STORAGE_KEY);
        if (raw) {{
          const parsed = JSON.parse(raw);
          if (Array.isArray(parsed) && parsed.length === N_COLS && parsed.every(x => typeof x === 'number' && x >= 30)) {{
            savedWidths = parsed;
          }}
        }}
      }} catch (e) {{}}
    }}
    if (savedWidths) {{
      const totalW = savedWidths.reduce((a, b) => a + b, 0);
      if (totalW > 0) {{
        for (let i = 0; i < N_COLS; i++) {{
          if (cols[i]) cols[i].style.width = ((savedWidths[i] / totalW) * 100).toFixed(2) + '%';
        }}
      }}
    }} else {{
      for (let i = 0; i < N_COLS; i++) {{
        if (cols[i]) cols[i].style.width = (DEFAULT_RATIOS[i] * 100).toFixed(2) + '%';
      }}
    }}
    table.style.width = '100%';
    updateIframeHeight();
  }}

  function initRowHeights(forceDefault) {{
    if (forceDefault) {{
      const hdrTr = document.getElementById('agr-header-tr');
      if (hdrTr) hdrTr.style.height = '';
      document.querySelectorAll('tr.agr-row').forEach(tr => {{ tr.style.height = ''; }});
      updateIframeHeight();
      return;
    }}
    try {{
      const raw = localStorage.getItem(ROW_STORAGE_KEY);
      if (!raw) return;
      const savedRows = JSON.parse(raw);
      if (savedRows && typeof savedRows === 'object') {{
        if (savedRows['header']) {{
          const hdrTr = document.getElementById('agr-header-tr');
          if (hdrTr) hdrTr.style.height = savedRows['header'] + 'px';
        }}
        document.querySelectorAll('tr.agr-row').forEach(tr => {{
          const rIdx = tr.getAttribute('data-row-idx');
          if (rIdx && savedRows[rIdx]) {{
            tr.style.height = savedRows[rIdx] + 'px';
          }}
        }});
      }}
    }} catch (e) {{}}
    updateIframeHeight();
  }}

  function saveColumnWidths() {{
    try {{
      const ths = table.querySelectorAll('thead th.agr-th');
      const arr = Array.from(ths).map(th => Math.round(th.getBoundingClientRect().width));
      if (arr.length === N_COLS) {{
        localStorage.setItem(COL_STORAGE_KEY, JSON.stringify(arr));
      }}
    }} catch (e) {{}}
  }}

  function saveRowHeight(rowKey, hPx) {{
    try {{
      let savedRows = {{}};
      const raw = localStorage.getItem(ROW_STORAGE_KEY);
      if (raw) savedRows = JSON.parse(raw) || {{}};
      savedRows[rowKey] = Math.round(hPx);
      localStorage.setItem(ROW_STORAGE_KEY, JSON.stringify(savedRows));
    }} catch (e) {{}}
  }}

  initColumnWidths(false);
  initRowHeights(false);

  // ── Column Width Mouse-Drag Resizing (LTR) ──
  let activeColIdx = null;
  let colStartX = 0;
  let colStartW = 0;
  let nextColStartW = 0;
  let activeColHandle = null;

  document.querySelectorAll('.col-resizer').forEach(handle => {{
    handle.addEventListener('mousedown', function(e) {{
      e.preventDefault();
      e.stopPropagation();
      const cIdx = parseInt(handle.getAttribute('data-col'), 10);
      if (isNaN(cIdx) || cIdx < 0 || cIdx >= N_COLS - 1) return;

      const ths = table.querySelectorAll('thead th.agr-th');
      const curWidths = Array.from(ths).map(th => th.getBoundingClientRect().width);
      for (let i = 0; i < N_COLS; i++) {{
        if (cols[i]) cols[i].style.width = Math.round(curWidths[i]) + 'px';
      }}

      activeColIdx = cIdx;
      colStartX = e.clientX;
      colStartW = curWidths[cIdx];
      nextColStartW = curWidths[cIdx + 1];
      activeColHandle = handle;
      handle.classList.add('active-resize');
      document.body.classList.add('is-resizing-col');
    }});
  }});

  // ── Row Height Mouse-Drag Resizing ──
  let activeRowTr = null;
  let activeRowKey = null;
  let rowStartY = 0;
  let rowStartH = 0;
  let activeRowHandle = null;

  document.querySelectorAll('.row-resizer').forEach(handle => {{
    handle.addEventListener('mousedown', function(e) {{
      e.preventDefault();
      e.stopPropagation();
      const rKey = handle.getAttribute('data-row');
      const tr = handle.closest('tr');
      if (!tr) return;

      activeRowTr = tr;
      activeRowKey = rKey;
      rowStartY = e.clientY;
      rowStartH = tr.getBoundingClientRect().height;
      activeRowHandle = handle;
      handle.classList.add('active-resize');
      document.body.classList.add('is-resizing-row');
    }});
  }});

  window.addEventListener('mousemove', function(e) {{
    if (activeColIdx !== null) {{
      e.preventDefault();
      const deltaRight = e.clientX - colStartX;
      const minCur = MIN_COL_WIDTHS[activeColIdx] || 46;
      const minNext = MIN_COL_WIDTHS[activeColIdx + 1] || 46;

      let newCurW = Math.max(minCur, colStartW + deltaRight);
      let actualDelta = newCurW - colStartW;
      let newNextW = nextColStartW - actualDelta;

      if (newNextW < minNext) {{
        newNextW = minNext;
        actualDelta = nextColStartW - minNext;
        newCurW = colStartW + actualDelta;
      }}

      const tblW = table.getBoundingClientRect().width || (wrapper ? wrapper.clientWidth : 1000) || 1000;
      if (cols[activeColIdx]) cols[activeColIdx].style.width = ((newCurW / tblW) * 100).toFixed(2) + '%';
      if (cols[activeColIdx + 1]) cols[activeColIdx + 1].style.width = ((newNextW / tblW) * 100).toFixed(2) + '%';

      table.style.width = '100%';
      updateIframeHeight();
      return;
    }}

    if (activeRowTr !== null) {{
      e.preventDefault();
      const deltaY = e.clientY - rowStartY;
      const minH = (activeRowKey === 'header') ? 34 : 28;
      const newH = Math.max(minH, Math.round(rowStartH + deltaY));
      activeRowTr.style.height = newH + 'px';
      updateIframeHeight();
      return;
    }}
  }});

  window.addEventListener('mouseup', function() {{
    if (activeColIdx !== null) {{
      saveColumnWidths();
      activeColIdx = null;
      if (activeColHandle) {{
        activeColHandle.classList.remove('active-resize');
        activeColHandle = null;
      }}
      document.body.classList.remove('is-resizing-col');
      updateIframeHeight();
    }}
    if (activeRowTr !== null) {{
      const finalH = activeRowTr.getBoundingClientRect().height;
      if (activeRowKey) saveRowHeight(activeRowKey, finalH);
      activeRowTr = null;
      activeRowKey = null;
      if (activeRowHandle) {{
        activeRowHandle.classList.remove('active-resize');
        activeRowHandle = null;
      }}
      document.body.classList.remove('is-resizing-row');
      updateIframeHeight();
    }}
  }});

  // Reset Dimensions button
  const resetBtn = document.getElementById('agr-reset-dims-btn');
  if (resetBtn) {{
    resetBtn.addEventListener('click', function() {{
      try {{
        localStorage.removeItem(COL_STORAGE_KEY);
        localStorage.removeItem(ROW_STORAGE_KEY);
      }} catch (e) {{}}
      initColumnWidths(true);
      initRowHeights(true);
    }});
  }}

  // ── Live Estimated cost calculation + stateful إضافة (Add ✓) validation & sync ──
  function formatMoney(num) {{
    const n = Number(num) || 0;
    return n.toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
  }}

  function showParentToast(message, variant) {{
    try {{
      const targetDoc = (window.parent && window.parent.document) ? window.parent.document : document;
      const TOAST_ID = 'agr-action-validation-toast';
      const old = targetDoc.getElementById(TOAST_ID);
      if (old) old.remove();

      const palette = variant === 'success'
        ? {{ bg: 'linear-gradient(135deg,#065f46 0%,#064e3b 100%)', bdr: '#28a745', clr: '#ecfdf5', shadow: 'rgba(40,167,69,0.45)' }}
        : variant === 'info'
        ? {{ bg: 'linear-gradient(135deg,#0c4a6e 0%,#0f172a 100%)', bdr: '#38bdf8', clr: '#e0f2fe', shadow: 'rgba(56,189,248,0.40)' }}
        : {{ bg: 'linear-gradient(135deg,#7f1d1d 0%,#450a0a 100%)', bdr: '#f59e0b', clr: '#fef3c7', shadow: 'rgba(220,53,69,0.50)' }};

      const box = targetDoc.createElement('div');
      box.id = TOAST_ID;
      box.style.cssText =
        'position:fixed;top:24px;left:50%;transform:translateX(-50%);z-index:9999999;' +
        'background:' + palette.bg + ';border:2px solid ' + palette.bdr + ';border-radius:12px;' +
        'padding:12px 20px;min-width:320px;max-width:640px;color:' + palette.clr + ';' +
        'font-family:Segoe UI,Tahoma,sans-serif;font-size:0.92rem;font-weight:800;line-height:1.5;' +
        'box-shadow:0 14px 36px ' + palette.shadow + ';display:flex;align-items:center;gap:12px;' +
        'transition:opacity 0.3s ease;direction:ltr;text-align:left;';

      const txt = targetDoc.createElement('div');
      txt.style.cssText = 'flex:1;';
      txt.textContent = message;

      const closeBtn = targetDoc.createElement('button');
      closeBtn.type = 'button';
      closeBtn.textContent = '✕';
      closeBtn.style.cssText = 'background:transparent;border:none;color:' + palette.clr + ';font-size:1rem;font-weight:900;cursor:pointer;padding:0 4px;';
      closeBtn.addEventListener('click', function() {{ try {{ box.remove(); }} catch (e) {{}} }});

      box.appendChild(txt);
      box.appendChild(closeBtn);
      targetDoc.body.appendChild(box);

      setTimeout(function() {{
        try {{
          box.style.opacity = '0';
          setTimeout(function() {{ try {{ box.remove(); }} catch (e) {{}} }}, 320);
        }} catch (e) {{}}
      }}, 3400);
    }} catch (e) {{}}
  }}

  function collectAllDrafts() {{
    const drafts = {{}};
    document.querySelectorAll('#agr-tbody tr.agr-row[data-rk]').forEach(tr => {{
      const rk = tr.getAttribute('data-rk');
      if (!rk) return;
      const activeChk = tr.querySelector('.agr-price-chk:checked');
      const qtyInp = tr.querySelector('.agr-qty-input');
      const selPcol = activeChk ? (activeChk.getAttribute('data-pcol') || '') : '';
      const qty = qtyInp ? Math.max(0, parseFloat(qtyInp.value) || 0) : 0;
      if (selPcol || qty > 0) {{
        drafts[rk] = {{ selected_price_col: selPcol, qty: qty }};
      }}
    }});
    return drafts;
  }}

  function recomputeRowLive(tr) {{
    if (!tr) return {{ selPcol: '', selPrice: 0, qty: 0, estCost: 0 }};
    const activeChk = tr.querySelector('.agr-price-chk:checked');
    const qtyInp = tr.querySelector('.agr-qty-input');
    const estSpan = tr.querySelector('.agr-est-val');

    const qty = qtyInp ? Math.max(0, parseFloat(qtyInp.value) || 0) : 0;
    const selPcol = activeChk ? (activeChk.getAttribute('data-pcol') || '') : '';
    const selPrice = activeChk ? (parseFloat(activeChk.getAttribute('data-price')) || 0) : 0;
    const estCost = (selPcol && qty > 0) ? (qty * selPrice) : 0;

    if (estSpan) estSpan.textContent = formatMoney(estCost);
    updateEmptySelBtnState();
    return {{ selPcol, selPrice, qty, estCost }};
  }}

  function dispatchCartPayload(payload) {{
    const jsonStr = JSON.stringify(payload);
    try {{
      if (window.parent && window.parent.document) {{
        const pDoc = window.parent.document;
        const input = pDoc.querySelector('input[aria-label="agr_cart_sync_payload"]');
        if (input) {{
          const proto = (window.parent.HTMLInputElement || window.HTMLInputElement).prototype;
          const desc = Object.getOwnPropertyDescriptor(proto, 'value');
          if (desc && desc.set) desc.set.call(input, jsonStr);
          else input.value = jsonStr;
          if (input._valueTracker) input._valueTracker.setValue('');
          input.dispatchEvent(new Event('input', {{ bubbles: true }}));
          input.dispatchEvent(new Event('change', {{ bubbles: true }}));
          input.dispatchEvent(new KeyboardEvent('keydown', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
          input.dispatchEvent(new KeyboardEvent('keyup', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
          input.dispatchEvent(new Event('blur', {{ bubbles: true }}));
        }}
      }}
    }} catch (err) {{
      console.warn('Agreement cart sync error:', err);
    }}
  }}

  function flashSavedIndicator() {{
    const badge = document.getElementById('agr-save-indicator');
    if (badge) {{
      badge.style.display = 'inline-flex';
      setTimeout(() => {{ badge.style.display = 'none'; }}, 2000);
    }}
  }}

  function setAddBtnState(btn, tr, isAdded, pcol, qty) {{
    if (!btn) return;
    btn.setAttribute('data-added', isAdded ? '1' : '0');
    btn.setAttribute('data-added-pcol', isAdded ? (pcol || '') : '');
    btn.setAttribute('data-added-qty', isAdded ? (Number(qty) || 0).toFixed(2) : '0.00');
    btn.classList.toggle('agr-add-btn-added', Boolean(isAdded));
    btn.classList.toggle('agr-add-btn-pending', !isAdded);
    btn.title = isAdded
      ? 'Added to Work Order Items (change rate/quantity and click again to update)'
      : 'Add item to Work Order Items (requires Rate Selection and Quantity > 0)';
    if (tr) tr.classList.toggle('agr-row-selected', Boolean(isAdded));
  }}

  const emptySelBtn = document.getElementById('agr-empty-sel-btn');

  function updateEmptySelBtnState() {{
    if (!emptySelBtn) return;
    const anyChecked = document.querySelectorAll('.agr-price-chk:checked').length > 0;
    const anyAdded = document.querySelectorAll('.agr-add-btn[data-added="1"]').length > 0;
    emptySelBtn.disabled = !(anyChecked || anyAdded || knownCartCount > 0);
  }}

  function playEmptySelectionBeep() {{
    try {{
      const pWin = window.parent || window;
      const AudioCtx = pWin.AudioContext || pWin.webkitAudioContext || window.AudioContext || window.webkitAudioContext;
      if (!AudioCtx) return;
      const ctx = pWin.__agrBoqBeepCtx || new AudioCtx();
      pWin.__agrBoqBeepCtx = ctx;
      if (ctx.state === 'suspended') ctx.resume().catch(function() {{}});
      const now = ctx.currentTime;
      [0, 0.14].forEach(function(offset, idx) {{
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'triangle';
        osc.frequency.setValueAtTime(idx === 0 ? 920 : 680, now + offset);
        gain.gain.setValueAtTime(0.001, now + offset);
        gain.gain.exponentialRampToValueAtTime(0.28, now + offset + 0.015);
        gain.gain.exponentialRampToValueAtTime(0.001, now + offset + 0.12);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(now + offset);
        osc.stop(now + offset + 0.13);
      }});
    }} catch (e) {{}}
  }}

  function showEmptySelectionConfirmModal() {{
    const targetDoc = (window.parent && window.parent.document) ? window.parent.document : document;
    const MODAL_ID = 'agr-empty-sel-confirm-modal';
    const existing = targetDoc.getElementById(MODAL_ID);
    if (existing) existing.remove();

    const openDialogHost =
      targetDoc.querySelector('[data-testid="stDialog"] [role="dialog"]')
      || targetDoc.querySelector('[role="dialog"]');
    const mountHost = openDialogHost || targetDoc.body;

    const backdrop = targetDoc.createElement('div');
    backdrop.id = MODAL_ID;
    backdrop.setAttribute('dir', 'rtl');
    backdrop.style.cssText = 'position:fixed;inset:0;background:rgba(2,6,23,0.72);backdrop-filter:blur(4px);z-index:9999999;pointer-events:auto;display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Cairo,Tahoma,sans-serif;';

    const card = targetDoc.createElement('div');
    card.style.cssText = 'width:100%;max-width:480px;background:linear-gradient(145deg,#0f172a 0%,#1e293b 100%);border:2px solid #ef4444;border-radius:14px;padding:22px 24px;box-shadow:0 20px 50px rgba(0,0,0,0.65),0 0 24px rgba(239,68,68,0.28);color:#f8fafc;text-align:right;pointer-events:auto;';

    const hdr = targetDoc.createElement('div');
    hdr.style.cssText = 'display:flex;align-items:center;gap:10px;font-size:1.15rem;font-weight:900;color:#fca5a5;margin-bottom:12px;';
    hdr.textContent = '⚠️ تأكيد إلغاء جميع التحديدات (Empty all Selection)';

    const msg = targetDoc.createElement('div');
    msg.style.cssText = 'font-size:1.03rem;font-weight:700;color:#f1f5f9;line-height:1.7;margin-bottom:20px;background:rgba(239,68,68,0.10);border:1px solid rgba(239,68,68,0.35);border-radius:10px;padding:12px 14px;';
    msg.textContent = 'هل أنت متأكد من إفراغ جميع البنود المحددة وتصفير الكميات في جدول أمر الشغل (W.O)؟';

    const btnsRow = targetDoc.createElement('div');
    btnsRow.style.cssText = 'display:flex;gap:12px;justify-content:flex-start;';

    const btnConfirm = targetDoc.createElement('button');
    btnConfirm.type = 'button';
    btnConfirm.textContent = '✅ تأكيد الإفراغ';
    btnConfirm.style.cssText = 'flex:1;padding:10px 16px;border-radius:9px;border:1.5px solid #ef4444;background:linear-gradient(135deg,#dc2626 0%,#b91c1c 100%);color:#ffffff;font-size:1rem;font-weight:900;cursor:pointer;pointer-events:auto;box-shadow:0 4px 12px rgba(220,38,38,0.4);';

    const btnCancel = targetDoc.createElement('button');
    btnCancel.type = 'button';
    btnCancel.textContent = '❌ إلغاء';
    btnCancel.style.cssText = 'flex:1;padding:10px 16px;border-radius:9px;border:1.5px solid #475569;background:#1e293b;color:#e2e8f0;font-size:1rem;font-weight:800;cursor:pointer;pointer-events:auto;';

    function onKeyDown(ev) {{
      if (ev.key === 'Escape') {{
        ev.preventDefault();
        ev.stopPropagation();
        closeModal();
      }}
    }}

    function closeModal() {{
      try {{ targetDoc.removeEventListener('keydown', onKeyDown, true); }} catch (e) {{}}
      try {{ backdrop.remove(); }} catch (e) {{}}
    }}

    targetDoc.addEventListener('keydown', onKeyDown, true);
    btnCancel.addEventListener('click', function(ev) {{
      ev.preventDefault();
      ev.stopPropagation();
      closeModal();
    }});
    backdrop.addEventListener('click', function(ev) {{
      ev.stopPropagation();
      if (ev.target === backdrop) closeModal();
    }});
    btnConfirm.addEventListener('click', function(ev) {{
      ev.preventDefault();
      ev.stopPropagation();
      btnConfirm.disabled = true;
      btnConfirm.textContent = '⏳ جارٍ الإفراغ...';
      closeModal();
      knownCartCount = 0;
      document.querySelectorAll('.agr-price-chk').forEach(c => {{ c.checked = false; }});
      document.querySelectorAll('.agr-qty-input').forEach(inp => {{ inp.value = '0'; }});
      document.querySelectorAll('.agr-est-val').forEach(sp => {{ sp.textContent = '0.00'; }});
      document.querySelectorAll('.agr-add-btn').forEach(btn => {{
        setAddBtnState(btn, btn.closest('tr'), false, '', 0);
      }});
      updateEmptySelBtnState();
      dispatchCartPayload({{ ts: Date.now(), action: 'clear_all_selection' }});
    }});

    btnsRow.appendChild(btnConfirm);
    btnsRow.appendChild(btnCancel);
    card.appendChild(hdr);
    card.appendChild(msg);
    card.appendChild(btnsRow);
    backdrop.appendChild(card);
    mountHost.appendChild(backdrop);
  }}

  if (emptySelBtn) {{
    emptySelBtn.addEventListener('click', function() {{
      if (emptySelBtn.disabled) return;
      playEmptySelectionBeep();
      showEmptySelectionConfirmModal();
    }});
  }}

  function playValidationWarningBeep() {{
    try {{
      const pWin = window.parent || window;
      const AudioCtx = pWin.AudioContext || pWin.webkitAudioContext || window.AudioContext || window.webkitAudioContext;
      if (!AudioCtx) return;
      const ctx = pWin.__agrValidationBeepCtx || new AudioCtx();
      pWin.__agrValidationBeepCtx = ctx;
      if (ctx.state === 'suspended') ctx.resume().catch(function() {{}});
      const now = ctx.currentTime;
      [
        {{ freq: 1480.0, start: 0.0, dur: 0.14 }},
        {{ freq: 1046.5, start: 0.17, dur: 0.20 }}
      ].forEach(function(tone) {{
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'sawtooth';
        osc.frequency.setValueAtTime(tone.freq, now + tone.start);
        gain.gain.setValueAtTime(0.0001, now + tone.start);
        gain.gain.linearRampToValueAtTime(0.24, now + tone.start + 0.012);
        gain.gain.exponentialRampToValueAtTime(0.0001, now + tone.start + tone.dur);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(now + tone.start);
        osc.stop(now + tone.start + tone.dur + 0.01);
      }});
    }} catch (e) {{}}
  }}

  function showCenteredValidationModal(enMsg, arMsg) {{
    try {{
      const targetDoc = (window.parent && window.parent.document) ? window.parent.document : document;
      const MODAL_ID = 'agr-rate-qty-validation-modal';
      const existing = targetDoc.getElementById(MODAL_ID);
      if (existing) existing.remove();
      const oldToast = targetDoc.getElementById('agr-action-validation-toast');
      if (oldToast) oldToast.remove();

      const openDialogHost =
        targetDoc.querySelector('[data-testid="stDialog"] [role="dialog"]')
        || targetDoc.querySelector('[role="dialog"]');
      const mountHost = openDialogHost || targetDoc.body;

      const backdrop = targetDoc.createElement('div');
      backdrop.id = MODAL_ID;
      backdrop.style.cssText =
        'position:fixed;inset:0;background:rgba(2,6,23,0.74);backdrop-filter:blur(4px);' +
        'z-index:9999999;pointer-events:auto;display:flex;align-items:center;justify-content:center;padding:18px;' +
        'font-family:Segoe UI,Cairo,Tahoma,sans-serif;';

      const card = targetDoc.createElement('div');
      card.style.cssText =
        'width:100%;max-width:500px;background:linear-gradient(145deg,#dc3545 0%,#991b1b 100%);' +
        'border:2.5px solid #fca5a5;border-radius:16px;padding:24px 26px;' +
        'box-shadow:0 24px 64px rgba(220,53,69,0.58),0 0 0 1px rgba(254,202,202,0.28);' +
        'color:#ffffff;text-align:center;pointer-events:auto;';

      const iconEl = targetDoc.createElement('div');
      iconEl.style.cssText = 'font-size:2.1rem;line-height:1;margin-bottom:10px;';
      iconEl.textContent = '⚠️';

      const titleEl = targetDoc.createElement('div');
      titleEl.style.cssText = 'font-size:1.12rem;font-weight:900;color:#fef2f2;margin-bottom:12px;letter-spacing:0.01em;';
      titleEl.textContent = 'Validation Required — تنبيه هام';

      const msgBox = targetDoc.createElement('div');
      msgBox.style.cssText =
        'background:rgba(0,0,0,0.24);border:1.5px solid rgba(254,202,202,0.40);' +
        'border-radius:10px;padding:14px 16px;margin-bottom:20px;';

      const arEl = targetDoc.createElement('div');
      arEl.setAttribute('dir', 'auto');
      arEl.style.cssText = 'font-size:1.08rem;font-weight:800;color:#ffffff;line-height:1.7;margin-bottom:8px;';
      arEl.textContent = arMsg;

      const enEl = targetDoc.createElement('div');
      enEl.setAttribute('dir', 'auto');
      enEl.style.cssText = 'font-size:0.96rem;font-weight:700;color:#fee2e2;line-height:1.55;';
      enEl.textContent = enMsg;

      msgBox.appendChild(arEl);
      msgBox.appendChild(enEl);

      const okBtn = targetDoc.createElement('button');
      okBtn.type = 'button';
      okBtn.textContent = 'OK / موافق';
      okBtn.style.cssText =
        'min-width:165px;padding:10px 26px;border-radius:10px;border:1.5px solid #ffffff;' +
        'background:rgba(15,23,42,0.86);color:#ffffff;font-size:1rem;font-weight:900;' +
        'cursor:pointer;pointer-events:auto;box-shadow:0 6px 18px rgba(0,0,0,0.35);transition:transform 0.12s ease,background-color 0.15s ease;';

      function onKeyDown(ev) {{
        if (ev.key === 'Escape' || ev.key === 'Enter') {{
          ev.preventDefault();
          ev.stopPropagation();
          closeModal();
        }}
      }}
      function closeModal() {{
        try {{ targetDoc.removeEventListener('keydown', onKeyDown, true); }} catch (e) {{}}
        try {{ backdrop.remove(); }} catch (e) {{}}
      }}

      targetDoc.addEventListener('keydown', onKeyDown, true);
      okBtn.addEventListener('click', function(ev) {{
        ev.preventDefault();
        ev.stopPropagation();
        closeModal();
      }});
      backdrop.addEventListener('click', function(ev) {{
        ev.stopPropagation();
        if (ev.target === backdrop) closeModal();
      }});

      card.appendChild(iconEl);
      card.appendChild(titleEl);
      card.appendChild(msgBox);
      card.appendChild(okBtn);
      backdrop.appendChild(card);
      mountHost.appendChild(backdrop);
      setTimeout(function() {{ try {{ okBtn.focus(); }} catch (e) {{}} }}, 30);
    }} catch (e) {{}}
  }}

  // Stateful إضافة (✓) button click handler with strict Rate & Quantity validation
  document.querySelectorAll('.agr-add-btn').forEach(btn => {{
    btn.addEventListener('click', function() {{
      const rk = btn.getAttribute('data-rk');
      const tr = btn.closest('tr');
      if (!tr || !rk) return;

      const rowState = recomputeRowLive(tr);
      const hasRate = Boolean(rowState.selPcol);
      const hasQty = rowState.qty > 0;

      if (!hasRate || !hasQty) {{
        setAddBtnState(btn, tr, false, '', 0);
        btn.classList.remove('agr-btn-shake');
        void btn.offsetWidth;
        btn.classList.add('agr-btn-shake');
        playValidationWarningBeep();
        if (!hasRate && !hasQty) {{
          showCenteredValidationModal(
            'Please select a rate type (Supply & Apply or Manpower) and enter a valid quantity (> 0) before adding this item.',
            'يرجى اختيار نوع السعر وإدخال الكمية أولاً قبل إضافة هذا البند.'
          );
        }} else if (!hasRate) {{
          showCenteredValidationModal(
            'Please select a rate type (Supply & Apply or Manpower) before adding this item.',
            'يرجى اختيار نوع السعر (Supply & Apply أو Manpower) أولاً.'
          );
        }} else {{
          showCenteredValidationModal(
            'Please enter a valid quantity greater than 0 before adding this item.',
            'يرجى إدخال كمية صحيحة أكبر من الصفر أولاً.'
          );
        }}
        return;
      }}

      const alreadyAdded = btn.getAttribute('data-added') === '1';
      const prevPcol = btn.getAttribute('data-added-pcol') || '';
      const prevQty = parseFloat(btn.getAttribute('data-added-qty') || '0') || 0;

      if (alreadyAdded && prevPcol === rowState.selPcol && Math.abs(prevQty - rowState.qty) < 0.005) {{
        showParentToast(
          'ℹ️ This item is already added to Work Order Items with the same rate and quantity.',
          'info'
        );
        return;
      }}

      // Valid -> immediately turn button green and sync to Work Order Items
      setAddBtnState(btn, tr, true, rowState.selPcol, rowState.qty);
      knownCartCount = Math.max(knownCartCount, document.querySelectorAll('.agr-add-btn[data-added="1"]').length);
      updateEmptySelBtnState();
      flashSavedIndicator();
      dispatchCartPayload({{
        ts: Date.now(),
        action: 'add_item',
        rk: rk,
        selected_price_col: rowState.selPcol,
        qty: rowState.qty,
        drafts: collectAllDrafts(),
      }});
    }});
  }});

  // Mutually exclusive Select checkboxes per row (no premature auto-add; unchecking an added row reverts ✓ to red)
  document.querySelectorAll('.agr-price-chk').forEach(chk => {{
    chk.addEventListener('change', function() {{
      const rk = chk.getAttribute('data-rk');
      const tr = chk.closest('tr');
      if (chk.checked && tr) {{
        tr.querySelectorAll('.agr-price-chk').forEach(other => {{
          if (other !== chk) other.checked = false;
        }});
      }}
      const rowState = recomputeRowLive(tr);
      const addBtn = tr ? tr.querySelector('.agr-add-btn') : null;
      if (addBtn && addBtn.getAttribute('data-added') === '1' && !rowState.selPcol) {{
        setAddBtnState(addBtn, tr, false, '', 0);
        dispatchCartPayload({{
          ts: Date.now(),
          action: 'remove_item',
          rk: rk,
          reset_draft: false,
          drafts: collectAllDrafts(),
        }});
      }}
    }});
  }});

  // Req. Quantity live calculation (no auto-check of rate; resetting an added row's qty to 0 reverts ✓ to red)
  document.querySelectorAll('.agr-qty-input').forEach(inp => {{
    inp.addEventListener('input', function() {{
      const tr = inp.closest('tr');
      if (!tr) return;
      recomputeRowLive(tr);
    }});
    inp.addEventListener('change', function() {{
      const rk = inp.getAttribute('data-rk');
      const tr = inp.closest('tr');
      if (!tr) return;
      const rowState = recomputeRowLive(tr);
      const addBtn = tr.querySelector('.agr-add-btn');
      if (addBtn && addBtn.getAttribute('data-added') === '1' && rowState.qty <= 0) {{
        setAddBtnState(addBtn, tr, false, '', 0);
        dispatchCartPayload({{
          ts: Date.now(),
          action: 'remove_item',
          rk: rk,
          reset_draft: false,
          drafts: collectAllDrafts(),
        }});
      }}
    }});
    inp.addEventListener('keydown', function(e) {{
      if (e.key === 'Enter') inp.blur();
    }});
  }});

  // ── Instant Live Search ──
  const CURRENT_SECTION = {json.dumps(str(selected_section or "Show all"))};
  function applyLiveSearch(rawQuery) {{
    const q = String(rawQuery || '').trim().toLowerCase();
    const tokens = q ? q.split(/\\s+/).filter(Boolean) : [];
    const rows = Array.from(document.querySelectorAll('#agr-tbody tr.agr-row'));
    let visibleCount = 0;
    let visibleItemCount = 0;
    rows.forEach(tr => {{
      const isSecRow = tr.classList.contains('agr-section-row');
      if (!tokens.length) {{
        tr.style.display = '';
        visibleCount++;
        if (!isSecRow) visibleItemCount++;
        return;
      }}
      const hay = ((tr.getAttribute('data-search') || '') + ' ' + (tr.textContent || '')).toLowerCase();
      const matched = tokens.every(tok => hay.indexOf(tok) !== -1);
      tr.style.display = matched ? '' : 'none';
      if (matched) {{
        visibleCount++;
        if (!isSecRow) visibleItemCount++;
      }}
    }});
    const cntEl = document.getElementById('agr-showing-count');
    if (cntEl) cntEl.textContent = String(visibleCount);
    const noMatchRow = document.getElementById('agr-no-match-row');
    if (noMatchRow) {{
      noMatchRow.style.display = (rows.length > 0 && visibleCount === 0) ? '' : 'none';
    }}
    try {{
      if (window.parent && window.parent.document) {{
        const pDoc = window.parent.document;
        const IS_POPUP_TBL = {"true" if (in_popup or preview_only) else "false"};
        const srchWrap = pDoc.querySelector(IS_POPUP_TBL ? '.st-key-agr_prev_search_query' : '.st-key-agr_search_query');
        const srchLblP = srchWrap
          ? (srchWrap.querySelector('[data-testid="stWidgetLabel"] p') || srchWrap.querySelector('label p') || srchWrap.querySelector('label'))
          : null;
        if (srchLblP) {{
          const badgeId = IS_POPUP_TBL ? 'agr-prev-live-search-count-badge' : 'agr-live-search-count-badge';
          let badge = pDoc.getElementById(badgeId);
          if (!badge) {{
            badge = pDoc.createElement('span');
            badge.id = badgeId;
            badge.style.marginLeft = '0.5cm';
            badge.style.fontWeight = '900';
            badge.style.color = IS_POPUP_TBL ? '#fef08a' : '#064e3b';
            badge.style.whiteSpace = 'nowrap';
            srchLblP.appendChild(badge);
          }} else {{
            badge.style.marginLeft = '0.5cm';
            badge.style.color = IS_POPUP_TBL ? '#fef08a' : '#064e3b';
            if (badge.parentElement !== srchLblP) {{
              srchLblP.appendChild(badge);
            }}
          }}
          if (tokens.length > 0) {{
            badge.textContent = '(Total ' + visibleItemCount + ')';
            badge.style.display = 'inline';
          }} else {{
            badge.textContent = '';
            badge.style.display = 'none';
          }}
        }}
      }}
    }} catch (e) {{}}
    updateIframeHeight();
  }}

  function bindParentLiveSearch() {{
    try {{
      if (!window.parent || !window.parent.document) return;
      const pDoc = window.parent.document;
      const IS_POPUP_TBL = {"true" if (in_popup or preview_only) else "false"};
      const sInp = IS_POPUP_TBL
        ? pDoc.querySelector('.st-key-agr_prev_search_query input')
        : (
          pDoc.querySelector('.st-key-agr_search_query input')
          || pDoc.querySelector('input[aria-label="🔎 Search (Item, Description, Unit...) and create W.O"]')
          || pDoc.querySelector('input[aria-label*="Search (Item"]')
          || pDoc.querySelector('input[placeholder*="C.009"]')
        );
      if (!sInp) return;
      // Prevent browser autofill history (such as W.O names) from popping up in Agreement Search box
      if (!window.parent._agrSearchNameNonce) {{
        window.parent._agrSearchNameNonce = 'agr_item_srch_' + Date.now();
      }}
      sInp.setAttribute('autocomplete', 'off');
      sInp.setAttribute('autocorrect', 'off');
      sInp.setAttribute('autocapitalize', 'off');
      sInp.setAttribute('spellcheck', 'false');
      sInp.setAttribute('aria-autocomplete', 'none');
      sInp.setAttribute('name', window.parent._agrSearchNameNonce);

      // When user changes Category filter, clear any stale search query in DOM so the category's items always show
      const secTrackProp = IS_POPUP_TBL ? '_agrPrevLastSelectedSection' : '_agrLastSelectedSection';
      if (window.parent[secTrackProp] !== undefined && window.parent[secTrackProp] !== CURRENT_SECTION) {{
        window.parent[secTrackProp] = CURRENT_SECTION;
        if (sInp.value) {{
          try {{
            const nativeSetter = Object.getOwnPropertyDescriptor(window.parent.HTMLInputElement.prototype, 'value').set;
            nativeSetter.call(sInp, '');
            sInp.dispatchEvent(new Event('input', {{ bubbles: true }}));
          }} catch (e) {{
            sInp.value = '';
          }}
        }}
      }} else if (window.parent[secTrackProp] === undefined) {{
        window.parent[secTrackProp] = CURRENT_SECTION;
      }}

      // Update Category Filter count badge next to "📂 Filter (Category):" without adding any extra Streamlit element
      const fltWrap = pDoc.querySelector(IS_POPUP_TBL ? '.st-key-agr_prev_section_filter' : '.st-key-agr_section_filter');
      const fltLblP = fltWrap
        ? (fltWrap.querySelector('[data-testid="stWidgetLabel"] p') || fltWrap.querySelector('label p') || fltWrap.querySelector('label'))
        : null;
      if (fltLblP) {{
        const catBadgeId = IS_POPUP_TBL ? 'agr-prev-cat-filter-count-badge' : 'agr-cat-filter-count-badge';
        let catBadge = pDoc.getElementById(catBadgeId);
        if (!catBadge) {{
          catBadge = pDoc.createElement('span');
          catBadge.id = catBadgeId;
          catBadge.style.marginLeft = '0.5cm';
          catBadge.style.fontWeight = '900';
          catBadge.style.color = IS_POPUP_TBL ? '#fef08a' : '#064e3b';
          catBadge.style.whiteSpace = 'nowrap';
          fltLblP.appendChild(catBadge);
        }} else {{
          catBadge.style.marginLeft = '0.5cm';
          catBadge.style.color = IS_POPUP_TBL ? '#fef08a' : '#064e3b';
          if (catBadge.parentElement !== fltLblP) {{
            fltLblP.appendChild(catBadge);
          }}
        }}
        if (CURRENT_SECTION && CURRENT_SECTION !== 'Show all') {{
          const catCount = document.querySelectorAll('#agr-tbody tr.agr-row:not(.agr-section-row)').length;
          catBadge.textContent = '(Total ' + catCount + ')';
          catBadge.style.display = 'inline';
        }} else {{
          catBadge.textContent = '';
          catBadge.style.display = 'none';
        }}
      }}

      if (sInp._agrLiveSearchHandler) {{
        sInp.removeEventListener('input', sInp._agrLiveSearchHandler);
        sInp.removeEventListener('keyup', sInp._agrLiveSearchHandler);
        sInp.removeEventListener('change', sInp._agrLiveSearchHandler);
      }}
      const handler = function() {{
        applyLiveSearch(sInp.value);
      }};
      sInp._agrLiveSearchHandler = handler;
      sInp.addEventListener('input', handler);
      sInp.addEventListener('keyup', handler);
      sInp.addEventListener('change', handler);
      applyLiveSearch(sInp.value);
    }} catch (e) {{}}
  }}

  bindParentLiveSearch();
  window.addEventListener('load', function() {{
    bindParentLiveSearch();
    updateIframeHeight();
  }});
  window.addEventListener('resize', updateIframeHeight);
  setTimeout(function() {{ bindParentLiveSearch(); updateIframeHeight(); }}, 80);
  setTimeout(function() {{ bindParentLiveSearch(); updateIframeHeight(); }}, 300);
  setTimeout(function() {{ bindParentLiveSearch(); updateIframeHeight(); }}, 800);
}})();
</script>
</body>
</html>"""


# ═════════════════════════════════════════════════════════════════════════════
# Unified Work Order Items Table Builder (Below Agreement Items & Cost Plus Items)
# ═════════════════════════════════════════════════════════════════════════════

def _build_work_order_items_table_html(
    cart: Dict[str, Dict[str, Any]],
    cost_plus_items: Optional[List[Dict[str, Any]]] = None,
    draft_qty_map: Optional[Dict[str, float]] = None,
    editor_ver: int = 0,
    allow_qty_edit: bool = True,
) -> str:
    """
    Build the unified 'Work Order Items' table rendered below both 'Agreement Items Table'
    and 'Cost Plus Items'. Combines validated Agreement items and active Cost Plus items
    with original RULE_06 colors/headers, no sorting/reordering, direct inline Quantity editing
    (strictly gated to Stage 1 'create' mode via `allow_qty_edit`), live Total (EGP) recalculation,
    and synced draft/snapshot state.
    """
    rows_html: List[str] = []
    agr_subtotal = 0.0
    cp_subtotal = 0.0
    pending_modified_count = 0
    draft_map = draft_qty_map if (allow_qty_edit and isinstance(draft_qty_map, dict)) else {}

    valid_agr_entries = [
        (rk, it) for rk, it in cart.items()
        if isinstance(it, dict) and round(clean_float(it.get("qty", 0.0), 0.0), 2) > 0
    ]
    active_cp_entries = _get_active_cost_plus_items(cost_plus_items)

    agr_count = len(valid_agr_entries)
    cp_count = len(active_cp_entries)
    total_count = agr_count + cp_count

    if total_count == 0:
        rows_html.append(
            '<tr><td colspan="9" class="woi-empty-td">'
            'No items added yet. Select items from <strong>Agreement Items Table</strong> '
            '(choose a rate type, enter <strong>Quantity &gt; 0</strong>, and click <strong>✓</strong> in <strong>إضافة</strong>) '
            'or enter items in <strong>Cost Plus Items</strong> above.'
            '</td></tr>'
        )
    else:
        seq_idx = 0

        if valid_agr_entries:
            rows_html.append(
                f'<tr class="woi-group-row woi-group-agr">'
                f'<td colspan="9" class="woi-group-td woi-group-td-agr" dir="auto">'
                f'📋 بنود Agreement Items &nbsp;•&nbsp; ({agr_count} item{"s" if agr_count != 1 else ""})'
                f'</td></tr>'
            )
            for rk, it in valid_agr_entries:
                seq_idx += 1
                row_id = f"agr::{rk}"
                row_id_esc = html.escape(row_id, quote=True)
                rk_esc = html.escape(str(rk), quote=True)
                code_val = html.escape(clean_cell_str(it.get("Item_Code", "")) or "—")
                desc_val = html.escape(clean_cell_str(it.get("Description", "")))
                unit_val = html.escape(clean_cell_str(it.get("Unit", "")) or "—")
                rate_type_raw = clean_cell_str(it.get("selected_price_col", "")) or "—"
                rate_type_esc = html.escape(rate_type_raw)
                is_manpower = "manpower" in rate_type_raw.lower()
                badge_cls = "woi-rate-badge woi-rate-manpower" if is_manpower else "woi-rate-badge woi-rate-supply"

                u_price = round(clean_float(it.get("Unit_Price", 0.0), 0.0), 2)
                orig_qty = round(clean_float(it.get("qty", 0.0), 0.0), 2)
                eff_qty = round(max(0.0, clean_float(draft_map.get(row_id, orig_qty), orig_qty)), 2)
                is_mod = abs(eff_qty - orig_qty) >= 0.005
                if is_mod:
                    pending_modified_count += 1
                tot = round(eff_qty * u_price, 2)
                agr_subtotal += tot

                zebra_cls = "woi-even-row" if (seq_idx % 2 == 1) else "woi-odd-row"
                mod_cls = " woi-qty-modified" if is_mod else ""
                qty_cell_inner = (
                    f'<input type="number" class="woi-qty-input{mod_cls}" value="{eff_qty:.2f}" '
                    f'data-orig-qty="{orig_qty:.2f}" data-unit-price="{u_price:.2f}" '
                    f'data-source="agreement" data-row-id="{row_id_esc}" min="0" step="0.01" '
                    f'aria-label="Quantity for {code_val}" title="Edit Quantity directly" />'
                    if allow_qty_edit
                    else f'{orig_qty:,.2f}'
                )
                rows_html.append(
                    f'<tr class="woi-row {zebra_cls}" data-source="agreement" data-rk="{rk_esc}" data-row-id="{row_id_esc}">'
                    f'<td class="woi-td woi-td-idx">{seq_idx}</td>'
                    f'<td class="woi-td woi-td-code">{code_val}</td>'
                    f'<td class="woi-td woi-td-desc"><div class="woi-desc-wrap" dir="auto">{desc_val}</div></td>'
                    f'<td class="woi-td woi-td-unit">{unit_val}</td>'
                    f'<td class="woi-td woi-td-rate-type"><span class="{badge_cls}">{rate_type_esc}</span></td>'
                    f'<td class="woi-td woi-td-price">{u_price:,.2f}</td>'
                    f'<td class="woi-td woi-td-qty">{qty_cell_inner}</td>'
                    f'<td class="woi-td woi-td-total">{tot:,.2f}</td>'
                    f'<td class="woi-td woi-td-rm">'
                    f'<button type="button" class="woi-rm-btn" data-source="agreement" data-rk="{rk_esc}" '
                    f'title="Remove Agreement item from Work Order Items (reverts إضافة button to red)">✕</button>'
                    f'</td>'
                    f'</tr>'
                )

        if valid_agr_entries and active_cp_entries:
            rows_html.append(
                '<tr class="woi-orange-divider-row">'
                '<td colspan="9" class="woi-orange-divider-td"></td>'
                '</tr>'
            )

        if active_cp_entries:
            rows_html.append(
                f'<tr class="woi-group-row woi-group-cp">'
                f'<td colspan="9" class="woi-group-td woi-group-td-cp" dir="auto">'
                f'➕ Cost Plus Items &nbsp;•&nbsp; ({cp_count} item{"s" if cp_count != 1 else ""})'
                f'</td></tr>'
            )
            for cp in active_cp_entries:
                seq_idx += 1
                cp_idx = int(cp.get("index") or 0)
                row_id = f"cp::{cp_idx}"
                row_id_esc = html.escape(row_id, quote=True)
                code_val = html.escape(f"CP-{cp_idx}" if cp_idx > 0 else "Cost Plus")
                desc_raw = clean_cell_str(cp.get("Description", "")) or f"Cost Plus Item #{cp_idx}"
                desc_val = html.escape(desc_raw)
                unit_val = html.escape(clean_cell_str(cp.get("Unit", "")) or "—")

                u_price = round(clean_float(cp.get("Unit_Cost", 0.0), 0.0), 2)
                orig_qty = round(clean_float(cp.get("Quantity", 0.0), 0.0), 2)
                eff_qty = round(max(0.0, clean_float(draft_map.get(row_id, orig_qty), orig_qty)), 2)
                is_mod = abs(eff_qty - orig_qty) >= 0.005
                if is_mod:
                    pending_modified_count += 1
                tot = round(eff_qty * u_price, 2)
                cp_subtotal += tot

                zebra_cls = "woi-even-row" if (seq_idx % 2 == 1) else "woi-odd-row"
                mod_cls = " woi-qty-modified" if is_mod else ""
                cp_qty_cell_inner = (
                    f'<input type="number" class="woi-qty-input{mod_cls}" value="{eff_qty:.2f}" '
                    f'data-orig-qty="{orig_qty:.2f}" data-unit-price="{u_price:.2f}" '
                    f'data-source="cost_plus" data-row-id="{row_id_esc}" min="0" step="0.01" '
                    f'aria-label="Quantity for {code_val}" title="Edit Quantity directly" />'
                    if allow_qty_edit
                    else f'{orig_qty:,.2f}'
                )
                rows_html.append(
                    f'<tr class="woi-row woi-row-costplus {zebra_cls}" data-source="cost_plus" data-cp-idx="{cp_idx}" data-row-id="{row_id_esc}">'
                    f'<td class="woi-td woi-td-idx">{seq_idx}</td>'
                    f'<td class="woi-td woi-td-code woi-td-code-cp">{code_val}</td>'
                    f'<td class="woi-td woi-td-desc"><div class="woi-desc-wrap" dir="auto">{desc_val}</div></td>'
                    f'<td class="woi-td woi-td-unit">{unit_val}</td>'
                    f'<td class="woi-td woi-td-rate-type"><span class="woi-rate-badge woi-rate-costplus">Cost Plus</span></td>'
                    f'<td class="woi-td woi-td-price">{u_price:,.2f}</td>'
                    f'<td class="woi-td woi-td-qty">{cp_qty_cell_inner}</td>'
                    f'<td class="woi-td woi-td-total">{tot:,.2f}</td>'
                    f'<td class="woi-td woi-td-rm">'
                    f'<button type="button" class="woi-rm-btn" data-source="cost_plus" data-cp-idx="{cp_idx}" '
                    f'title="Remove Cost Plus item #{cp_idx} from Cost Plus Items &amp; Work Order Items">✕</button>'
                    f'</td>'
                    f'</tr>'
                )

    agr_subtotal = round(agr_subtotal, 2)
    cp_subtotal = round(cp_subtotal, 2)
    grand_total = round(agr_subtotal + cp_subtotal, 2)

    tfoot_html = ""
    if total_count > 0:
        sub_rows = ""
        if agr_count > 0 and cp_count > 0:
            sub_rows = (
                '<tr class="woi-subtotal-row">'
                f'<td colspan="7" class="woi-subtotal-lbl">Agreement Items Subtotal ({agr_count} item{"s" if agr_count != 1 else ""})</td>'
                f'<td id="woi-tfoot-agr" class="woi-subtotal-val woi-subtotal-agr">{agr_subtotal:,.2f}</td>'
                '<td class="woi-total-spacer"></td>'
                '</tr>'
                '<tr class="woi-subtotal-row">'
                f'<td colspan="7" class="woi-subtotal-lbl">Cost Plus Items Subtotal ({cp_count} item{"s" if cp_count != 1 else ""})</td>'
                f'<td id="woi-tfoot-cp" class="woi-subtotal-val woi-subtotal-cp">{cp_subtotal:,.2f}</td>'
                '<td class="woi-total-spacer"></td>'
                '</tr>'
            )
        tfoot_html = (
            '<tfoot>'
            f'{sub_rows}'
            '<tr class="woi-total-row">'
            '<td colspan="7" class="woi-total-lbl">Combined Grand Total (EGP)</td>'
            f'<td id="woi-tfoot-grand" class="woi-total-val">{grand_total:,.2f}</td>'
            '<td class="woi-total-spacer"></td>'
            '</tr></tfoot>'
        )

    tbody_joined = "".join(rows_html)
    confirm_bar_display = "flex" if pending_modified_count > 0 else "none"
    draft_badge_display = "inline-block" if pending_modified_count > 0 else "none"
    confirm_count_text = f"{pending_modified_count} item{'s' if pending_modified_count != 1 else ''} modified"

    note_banner_html = (
        '<div class="woi-qty-note">'
        '<span>✏️</span>'
        '<span><strong>Note (Pre-Creation Draft):</strong> The <strong>Quantity</strong> column is editable directly inside this table while creating a new Work Order (all other columns are read-only, and <strong>Total (EGP)</strong> recalculates automatically). &nbsp;|&nbsp; <span dir="rtl">ملاحظة: عمود <strong>Quantity</strong> قابل للتعديل المباشر أثناء إنشاء أمر العمل الجديد.</span></span>'
        '</div>'
        if allow_qty_edit
        else '<div class="woi-qty-note" style="background:rgba(245,158,11,0.14); border-color:rgba(251,191,36,0.52); color:#fef3c7;">'
        '<span>🔒</span>'
        '<span><strong>Read-Only (Manager Edit Active):</strong> Editing a saved Work Order is active inside <strong>Work Orders Manager</strong> below. Pre-creation Quantity editing is paused until Manager Edit finishes.</span>'
        '</div>'
    )

    return f"""<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
<meta charset="utf-8" />
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  html, body {{
    background: transparent;
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    color: #f8fafc;
    direction: ltr;
    overflow: hidden;
  }}
  #woi-root-container {{
    width: 100%;
    direction: ltr;
    padding: 6px 6px 6px 6px;
  }}
  .woi-top-banner {{
    background: linear-gradient(135deg, #162032 0%, #1d2a3d 100%);
    border: 1px solid rgba(148, 163, 184, 0.32);
    border-radius: 10px;
    padding: 8px 12px;
    margin-bottom: 10px;
    box-sizing: border-box;
    box-shadow: 0 3px 12px rgba(0, 0, 0, 0.24);
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }}
  .woi-title-group {{
    display: flex;
    flex-direction: column;
    gap: 2px;
  }}
  .woi-main-title {{
    font-size: 0.94rem;
    font-weight: 800;
    color: #7dd3fc;
    letter-spacing: 0.01em;
  }}
  .woi-sub-badge {{
    font-size: 0.73rem;
    font-weight: 600;
    color: #94a3b8;
  }}
  .woi-actions-group {{
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
  }}
  .woi-pill {{
    padding: 4px 9px;
    border-radius: 7px;
    background: rgba(51, 65, 85, 0.55);
    border: 1px solid rgba(148, 163, 184, 0.32);
    color: #cbd5e1;
    font-size: 0.74rem;
    font-weight: 700;
    white-space: nowrap;
  }}
  .woi-pill-agr {{
    background: rgba(30, 58, 95, 0.45);
    border: 1px solid rgba(125, 211, 252, 0.32);
    color: #bae6fd;
  }}
  .woi-pill-cp {{
    background: rgba(71, 60, 48, 0.48);
    border: 1px solid rgba(214, 180, 138, 0.35);
    color: #e7d3b8;
  }}
  .woi-pill-grand {{
    background: rgba(30, 64, 54, 0.50);
    border: 1px solid rgba(110, 185, 148, 0.40);
    color: #a7f3d0;
  }}
  .woi-clear-btn {{
    padding: 4px 11px;
    border-radius: 7px;
    border: 1px solid rgba(185, 110, 118, 0.50);
    background: rgba(127, 57, 66, 0.28);
    color: #e2c2c6;
    font-size: 0.74rem;
    font-weight: 700;
    cursor: pointer;
    transition: all 0.15s ease;
    font-family: inherit;
  }}
  .woi-clear-btn:hover:not(:disabled) {{
    background: rgba(159, 74, 84, 0.48);
    border-color: rgba(212, 142, 150, 0.65);
    color: #ffffff;
  }}
  .woi-clear-btn:disabled {{
    opacity: 0.40;
    cursor: not-allowed;
  }}
  .woi-table-wrapper {{
    width: 100%;
    max-height: 400px;
    border: 1px solid rgba(148, 163, 184, 0.32);
    border-radius: 10px;
    background: #0f172a;
    box-sizing: border-box;
    box-shadow: 0 5px 16px rgba(0, 0, 0, 0.30);
    overflow-x: auto;
    overflow-y: auto;
  }}
  table#woi-items-table {{
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    background: #0f172a;
    direction: ltr;
  }}
  thead.woi-thead {{
    position: sticky;
    top: 0;
    z-index: 20;
    background: #0f172a;
  }}
  th.woi-th {{
    padding: 7px 5px;
    font-size: 0.72rem;
    font-weight: 800;
    text-align: center;
    vertical-align: middle;
    border-bottom: 1.5px solid rgba(148, 163, 184, 0.35);
    border-right: 1px solid rgba(148, 163, 184, 0.20);
  }}
  th.woi-th:last-child {{ border-right: none; }}
  th.woi-th-orange {{
    background: #1e293b;
    color: #7dd3fc;
  }}
  th.woi-th-blue {{
    background: #1b2a3d;
    color: #7dd3fc;
  }}
  th.woi-th-green {{
    background: #1a2b2c;
    color: #a7f3d0;
  }}
  tr.woi-even-row {{ background: #0f172a; }}
  tr.woi-odd-row {{ background: #162032; }}
  tr.woi-row-costplus {{ background-image: linear-gradient(90deg, rgba(148, 163, 184, 0.06) 0%, transparent 18%); }}
  tr.woi-row:hover {{ background: rgba(51, 65, 85, 0.50); }}
  td.woi-td {{
    padding: 6px 5px;
    vertical-align: middle;
    text-align: center;
    font-size: 0.75rem;
    border-bottom: 1px solid rgba(148, 163, 184, 0.16);
    border-right: 1px solid rgba(148, 163, 184, 0.14);
    word-wrap: break-word;
  }}
  td.woi-td:last-child {{ border-right: none; }}
  td.woi-td-idx {{ font-weight: 700; color: #94a3b8; }}
  tr.woi-group-row td.woi-group-td {{
    padding: 8px 14px;
    font-size: 0.84rem;
    font-weight: 800;
    letter-spacing: 0.015em;
    text-align: center;
    border-top: 1px solid rgba(148, 163, 184, 0.25);
    border-bottom: 1px solid rgba(148, 163, 184, 0.25);
  }}
  td.woi-group-td-agr {{
    background: #1b2838;
    color: #cbd5e1;
    border-bottom: 1px solid rgba(148, 163, 184, 0.30) !important;
  }}
  td.woi-group-td-cp {{
    background: #222633;
    color: #dfd5c5;
    border-bottom: 1px solid rgba(180, 160, 130, 0.30) !important;
  }}
  tr.woi-orange-divider-row td.woi-orange-divider-td {{
    padding: 0 !important;
    height: 3px !important;
    background: rgba(148, 163, 184, 0.32) !important;
    border: none !important;
    box-shadow: none;
  }}
  td.woi-td-code {{ font-weight: 800; color: #cbd5e1; }}
  td.woi-td-code-cp {{ color: #d8c7ae; }}
  td.woi-td-desc {{ text-align: left; background: rgba(148, 163, 184, 0.02); }}
  .woi-desc-wrap {{
    font-size: 0.74rem;
    font-weight: 600;
    color: #e2e8f0;
    line-height: 1.4;
    white-space: normal;
    word-wrap: break-word;
    overflow-wrap: break-word;
  }}
  td.woi-td-unit {{ font-weight: 700; color: #cbd5e1; }}
  .woi-rate-badge {{
    display: inline-block;
    padding: 2px 7px;
    border-radius: 6px;
    font-size: 0.70rem;
    font-weight: 700;
    white-space: nowrap;
  }}
  .woi-rate-supply {{
    background: rgba(56, 139, 189, 0.16);
    border: 1px solid rgba(125, 185, 224, 0.35);
    color: #bae6fd;
  }}
  .woi-rate-manpower {{
    background: rgba(139, 115, 175, 0.18);
    border: 1px solid rgba(176, 156, 209, 0.35);
    color: #ddd6fe;
  }}
  .woi-rate-costplus {{
    background: rgba(168, 134, 96, 0.18);
    border: 1px solid rgba(196, 166, 130, 0.35);
    color: #e7d3b8;
  }}
  td.woi-td-price {{ font-weight: 800; color: #93c5fd; }}
  td.woi-td-qty {{ font-weight: 900; color: #ffffff; padding: 4px 4px; }}
  .woi-qty-input {{
    width: 100%;
    min-width: 62px;
    padding: 4px 5px;
    border-radius: 6px;
    border: 1.5px solid rgba(56, 189, 248, 0.55);
    background: rgba(15, 23, 42, 0.90);
    color: #ffffff;
    font-family: inherit;
    font-size: 0.76rem;
    font-weight: 900;
    text-align: center;
    outline: none;
    transition: border-color 0.14s ease, background 0.14s ease, box-shadow 0.14s ease;
  }}
  .woi-qty-input:focus {{
    border-color: #38bdf8;
    box-shadow: 0 0 0 2px rgba(56, 189, 248, 0.28);
  }}
  .woi-qty-input.woi-qty-modified {{
    border-color: #fbbf24;
    background: rgba(120, 53, 15, 0.45);
    color: #fef3c7;
    box-shadow: 0 0 0 2px rgba(251, 191, 36, 0.24);
  }}
  .woi-pill-draft {{
    background: rgba(245, 158, 11, 0.24);
    border: 1.5px solid rgba(251, 191, 36, 0.80);
    color: #fde68a;
  }}
  .woi-qty-note {{
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 6px 11px;
    margin-bottom: 8px;
    border-radius: 8px;
    background: rgba(14, 165, 233, 0.14);
    border: 1px solid rgba(56, 189, 248, 0.48);
    color: #e0f2fe;
    font-size: 0.76rem;
    font-weight: 700;
    line-height: 1.4;
  }}
  .woi-confirm-bar {{
    margin-top: 8px;
    padding: 9px 12px;
    border-radius: 10px;
    background: linear-gradient(135deg, rgba(120, 53, 15, 0.78) 0%, rgba(146, 64, 14, 0.56) 100%);
    border: 1.5px solid rgba(251, 191, 36, 0.80);
    color: #fef3c7;
    font-size: 0.79rem;
    font-weight: 800;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
  }}
  .woi-confirm-actions {{
    display: flex;
    align-items: center;
    gap: 8px;
    flex-shrink: 0;
  }}
  .woi-save-btn {{
    padding: 6px 14px;
    border-radius: 8px;
    border: 1.5px solid #86efac;
    background: linear-gradient(135deg, #16a34a 0%, #15803d 100%);
    color: #ffffff;
    font-family: inherit;
    font-size: 0.78rem;
    font-weight: 900;
    cursor: pointer;
    box-shadow: 0 3px 10px rgba(22, 163, 74, 0.35);
    transition: all 0.14s ease;
  }}
  .woi-save-btn:hover:not(:disabled) {{
    filter: brightness(1.10);
    transform: translateY(-1px);
  }}
  .woi-cancel-btn {{
    padding: 6px 14px;
    border-radius: 8px;
    border: 1.5px solid rgba(148, 163, 184, 0.70);
    background: rgba(30, 41, 59, 0.92);
    color: #f1f5f9;
    font-family: inherit;
    font-size: 0.78rem;
    font-weight: 800;
    cursor: pointer;
    transition: all 0.14s ease;
  }}
  .woi-cancel-btn:hover:not(:disabled) {{
    background: rgba(51, 65, 85, 0.96);
    border-color: #cbd5e1;
    color: #ffffff;
  }}
  td.woi-td-total {{
    font-weight: 800;
    color: #86efac;
    background: rgba(47, 125, 87, 0.08);
  }}
  .woi-rm-btn {{
    width: 28px;
    height: 26px;
    border-radius: 6px;
    border: 1.5px solid #f87171;
    background: #dc3545;
    color: #ffffff;
    font-size: 0.82rem;
    font-weight: 900;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    transition: all 0.14s ease;
  }}
  .woi-rm-btn:hover {{
    background: #b91c1c;
    transform: translateY(-1px);
    box-shadow: 0 3px 10px rgba(220, 53, 69, 0.55);
  }}
  .woi-empty-td {{
    padding: 20px 14px;
    text-align: center;
    color: #94a3b8;
    font-size: 0.82rem;
    font-weight: 600;
    line-height: 1.5;
  }}
  tr.woi-subtotal-row td {{
    padding: 5px 10px;
    background: #131c2e;
    border-top: 1px solid rgba(148, 163, 184, 0.22);
  }}
  td.woi-subtotal-lbl {{
    text-align: right;
    font-size: 0.76rem;
    font-weight: 800;
    color: #cbd5e1;
    padding-right: 12px;
  }}
  td.woi-subtotal-val {{
    text-align: center;
    font-size: 0.78rem;
    font-weight: 800;
  }}
  td.woi-subtotal-agr {{ color: #93c5fd; }}
  td.woi-subtotal-cp {{ color: #e7d3b8; }}
  tr.woi-total-row td {{
    padding: 8px 10px;
    background: #1a2b2d;
    border-top: 1.5px solid rgba(110, 185, 148, 0.40);
  }}
  td.woi-total-lbl {{
    text-align: right;
    font-size: 0.82rem;
    font-weight: 800;
    color: #cbd5e1;
    padding-right: 14px;
  }}
  td.woi-total-val {{
    text-align: center;
    font-size: 0.86rem;
    font-weight: 800;
    color: #a7f3d0;
  }}
</style>
</head>
<body>
<div id="woi-root-container" dir="ltr" data-editor-ver="{editor_ver}">
  <div class="woi-table-wrapper">
    <table id="woi-items-table" dir="ltr">
      <colgroup>
        <col style="width: 4.2%;" />
        <col style="width: 9.0%;" />
        <col style="width: 35.8%;" />
        <col style="width: 6.5%;" />
        <col style="width: 12.5%;" />
        <col style="width: 9.5%;" />
        <col style="width: 8.0%;" />
        <col style="width: 10.0%;" />
        <col style="width: 4.5%;" />
      </colgroup>
      <thead class="woi-thead">
        <tr>
          <th class="woi-th woi-th-orange">#</th>
          <th class="woi-th woi-th-orange">Item Code</th>
          <th class="woi-th woi-th-orange">Description</th>
          <th class="woi-th woi-th-orange">Unit</th>
          <th class="woi-th woi-th-orange">Rate Type</th>
          <th class="woi-th woi-th-orange">Unit Rate</th>
          <th class="woi-th woi-th-orange" style="color: #ffffff;">Quantity</th>
          <th class="woi-th woi-th-green">Total (EGP)</th>
          <th class="woi-th woi-th-orange">Remove</th>
        </tr>
      </thead>
      <tbody>
        {tbody_joined}
      </tbody>
      {tfoot_html}
    </table>
  </div>
</div>

<script>
(function() {{
  const rootContainer = document.getElementById('woi-root-container');

  function updateIframeHeight() {{
    try {{
      if (!rootContainer) return;
      const rect = rootContainer.getBoundingClientRect();
      const contentH = Math.ceil(rect.height || rootContainer.scrollHeight || rootContainer.offsetHeight || 0);
      if (contentH < 80) return;
      const h = contentH + 2;
      if (window.frameElement) {{
        window.frameElement.style.height = h + 'px';
        window.frameElement.style.minHeight = h + 'px';
        window.frameElement.style.maxHeight = h + 'px';
        window.frameElement.setAttribute('height', String(h));
        let p = window.frameElement.parentElement;
        let depth = 0;
        while (p && depth < 5) {{
          const testId = (p.getAttribute && p.getAttribute('data-testid')) || '';
          const cls = (typeof p.className === 'string') ? p.className : '';
          if (
            testId === 'stVerticalBlock' || testId === 'stVerticalBlockBorderWrapper' ||
            testId === 'stExpander' || testId === 'stExpanderDetails' ||
            testId === 'stColumn' || testId === 'stMainBlockContainer' ||
            cls.indexOf('stExpander') !== -1 ||
            p.tagName === 'DETAILS' || p.tagName === 'SECTION' || p.tagName === 'MAIN' || p.tagName === 'BODY'
          ) break;
          p.style.height = h + 'px';
          p.style.minHeight = h + 'px';
          p.style.maxHeight = h + 'px';
          p = p.parentElement;
          depth++;
        }}
      }}
    }} catch (e) {{}}
  }}

  if (typeof ResizeObserver !== 'undefined' && rootContainer) {{
    const ro = new ResizeObserver(updateIframeHeight);
    ro.observe(rootContainer);
  }}

  function dispatchCartPayload(payload) {{
    const jsonStr = JSON.stringify(payload);
    try {{
      if (window.parent && window.parent.document) {{
        const pDoc = window.parent.document;
        const input = pDoc.querySelector('input[aria-label="agr_cart_sync_payload"]');
        if (input) {{
          const proto = (window.parent.HTMLInputElement || window.HTMLInputElement).prototype;
          const desc = Object.getOwnPropertyDescriptor(proto, 'value');
          if (desc && desc.set) desc.set.call(input, jsonStr);
          else input.value = jsonStr;
          if (input._valueTracker) input._valueTracker.setValue('');
          input.dispatchEvent(new Event('input', {{ bubbles: true }}));
          input.dispatchEvent(new Event('change', {{ bubbles: true }}));
          input.dispatchEvent(new KeyboardEvent('keydown', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
          input.dispatchEvent(new KeyboardEvent('keyup', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
          input.dispatchEvent(new Event('blur', {{ bubbles: true }}));
        }}
      }}
    }} catch (err) {{
      console.warn('Work Order Items sync error:', err);
    }}
  }}

  document.querySelectorAll('.woi-rm-btn').forEach(btn => {{
    btn.addEventListener('click', function() {{
      const src = btn.getAttribute('data-source') || 'agreement';
      if (src === 'cost_plus') {{
        const cpIdx = parseInt(btn.getAttribute('data-cp-idx') || '0', 10);
        if (!cpIdx || cpIdx < 1) return;
        btn.disabled = true;
        dispatchCartPayload({{
          ts: Date.now(),
          action: 'remove_cost_plus_item',
          cp_idx: cpIdx,
        }});
        return;
      }}
      const rk = btn.getAttribute('data-rk');
      if (!rk) return;
      btn.disabled = true;
      dispatchCartPayload({{
        ts: Date.now(),
        action: 'remove_item',
        rk: rk,
        reset_draft: true,
        confirm: true,
      }});
    }});
  }});

  const clearBtn = document.getElementById('woi-clear-all-btn');
  if (clearBtn) {{
    clearBtn.addEventListener('click', function() {{
      if (clearBtn.disabled) return;
      clearBtn.disabled = true;
      dispatchCartPayload({{
        ts: Date.now(),
        action: 'clear_all_selection',
      }});
    }});
  }}

  function fmtNum(val) {{
    const n = Number.isFinite(val) ? val : 0;
    return n.toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
  }}

  function collectQtyEdits() {{
    const edits = {{}};
    document.querySelectorAll('.woi-qty-input').forEach(inp => {{
      const rid = inp.getAttribute('data-row-id');
      if (!rid) return;
      let q = parseFloat(inp.value);
      if (!Number.isFinite(q) || q < 0) q = 0;
      edits[rid] = Math.round(q * 100) / 100;
    }});
    return edits;
  }}

  function recalcAllTotals() {{
    let agrSub = 0;
    let cpSub = 0;
    let modCount = 0;

    document.querySelectorAll('.woi-qty-input').forEach(inp => {{
      const origQ = parseFloat(inp.getAttribute('data-orig-qty') || '0') || 0;
      const uPrice = parseFloat(inp.getAttribute('data-unit-price') || '0') || 0;
      const src = inp.getAttribute('data-source') || 'agreement';
      let curQ = parseFloat(inp.value);
      if (!Number.isFinite(curQ) || curQ < 0) curQ = 0;
      curQ = Math.round(curQ * 100) / 100;

      const rowTot = Math.round(curQ * uPrice * 100) / 100;
      const tr = inp.closest('tr');
      if (tr) {{
        const totCell = tr.querySelector('.woi-td-total');
        if (totCell) totCell.textContent = fmtNum(rowTot);
      }}

      if (Math.abs(curQ - origQ) >= 0.005) {{
        inp.classList.add('woi-qty-modified');
        modCount++;
      }} else {{
        inp.classList.remove('woi-qty-modified');
      }}

      if (src === 'cost_plus') cpSub += rowTot;
      else agrSub += rowTot;
    }});

    agrSub = Math.round(agrSub * 100) / 100;
    cpSub = Math.round(cpSub * 100) / 100;
    const grand = Math.round((agrSub + cpSub) * 100) / 100;

    const pillAgr = document.getElementById('woi-pill-agr');
    const pillCp = document.getElementById('woi-pill-cp');
    const pillGrand = document.getElementById('woi-pill-grand');
    const pillDraft = document.getElementById('woi-pill-draft');
    const tfAgr = document.getElementById('woi-tfoot-agr');
    const tfCp = document.getElementById('woi-tfoot-cp');
    const tfGrand = document.getElementById('woi-tfoot-grand');
    const confirmBar = document.getElementById('woi-qty-confirm-bar');
    const confirmCount = document.getElementById('woi-confirm-count');

    if (pillAgr) pillAgr.textContent = 'Agreement: ' + fmtNum(agrSub) + ' EGP';
    if (pillCp) pillCp.textContent = 'Cost Plus: ' + fmtNum(cpSub) + ' EGP';
    if (pillGrand) pillGrand.textContent = 'Grand Total: ' + fmtNum(grand) + ' EGP';
    if (tfAgr) tfAgr.textContent = fmtNum(agrSub);
    if (tfCp) tfCp.textContent = fmtNum(cpSub);
    if (tfGrand) tfGrand.textContent = fmtNum(grand);

    if (modCount > 0) {{
      if (pillDraft) pillDraft.style.display = 'inline-block';
      if (confirmBar) confirmBar.style.display = 'flex';
      if (confirmCount) confirmCount.textContent = modCount + ' item' + (modCount === 1 ? '' : 's') + ' modified';
    }} else {{
      if (pillDraft) pillDraft.style.display = 'none';
      if (confirmBar) confirmBar.style.display = 'none';
    }}
    updateIframeHeight();
  }}

  document.querySelectorAll('.woi-qty-input').forEach(inp => {{
    inp.addEventListener('input', recalcAllTotals);
    inp.addEventListener('change', function() {{
      let q = parseFloat(inp.value);
      if (!Number.isFinite(q) || q < 0) q = 0;
      inp.value = (Math.round(q * 100) / 100).toFixed(2);
      recalcAllTotals();
      dispatchCartPayload({{
        ts: Date.now(),
        action: 'update_woi_qty_draft',
        edits: collectQtyEdits(),
      }});
    }});
  }});

  const saveQtyBtn = document.getElementById('woi-save-qty-btn');
  if (saveQtyBtn) {{
    saveQtyBtn.addEventListener('click', function() {{
      if (saveQtyBtn.disabled) return;
      saveQtyBtn.disabled = true;
      dispatchCartPayload({{
        ts: Date.now(),
        action: 'commit_woi_qty_edits',
        edits: collectQtyEdits(),
      }});
    }});
  }}

  const cancelQtyBtn = document.getElementById('woi-cancel-qty-btn');
  if (cancelQtyBtn) {{
    cancelQtyBtn.addEventListener('click', function() {{
      if (cancelQtyBtn.disabled) return;
      cancelQtyBtn.disabled = true;
      document.querySelectorAll('.woi-qty-input').forEach(inp => {{
        const origQ = parseFloat(inp.getAttribute('data-orig-qty') || '0') || 0;
        inp.value = origQ.toFixed(2);
      }});
      recalcAllTotals();
      dispatchCartPayload({{
        ts: Date.now(),
        action: 'cancel_woi_qty_edits',
      }});
    }});
  }}

  window.addEventListener('load', updateIframeHeight);
  window.addEventListener('resize', updateIframeHeight);
  setTimeout(updateIframeHeight, 60);
  setTimeout(updateIframeHeight, 250);
}})();
</script>
</body>
</html>"""


# ═════════════════════════════════════════════════════════════════════════════
# Work Order Items — Inline Quantity Editing (Draft / Snapshot / Confirm Helpers)
# ═════════════════════════════════════════════════════════════════════════════

def _build_wo_items_records(
    cart: Dict[str, Dict[str, Any]],
    cost_plus_items: Optional[List[Dict[str, Any]]] = None,
) -> List[Dict[str, Any]]:
    """Build canonical ordered Work Order Items records combining Agreement and Cost Plus items."""
    records: List[Dict[str, Any]] = []
    seq = 0

    for rk, it in cart.items():
        if not isinstance(it, dict):
            continue
        qty = round(clean_float(it.get("qty", 0.0), 0.0), 2)
        if qty <= 0.0:
            continue
        seq += 1
        u_price = round(clean_float(it.get("Unit_Price", 0.0), 0.0), 2)
        records.append({
            "_row_id": f"agr::{rk}",
            "_source": "Agreement",
            "_rk": str(rk),
            "_cp_idx": 0,
            "#": seq,
            "Source": "Agreement",
            "Item Code": clean_cell_str(it.get("Item_Code", "")) or "—",
            "Description": clean_cell_str(it.get("Description", "")),
            "Unit": clean_cell_str(it.get("Unit", "")) or "—",
            "Rate Type": clean_cell_str(it.get("selected_price_col", "")) or "—",
            "Unit Price": u_price,
            "Quantity": qty,
            "Total Price": round(qty * u_price, 2),
        })

    for cp in _get_active_cost_plus_items(cost_plus_items):
        seq += 1
        cp_idx = int(cp.get("index") or 0)
        u_price = round(clean_float(cp.get("Unit_Cost", 0.0), 0.0), 2)
        qty = round(clean_float(cp.get("Quantity", 0.0), 0.0), 2)
        records.append({
            "_row_id": f"cp::{cp_idx}",
            "_source": "Cost Plus",
            "_rk": "",
            "_cp_idx": cp_idx,
            "#": seq,
            "Source": "Cost Plus",
            "Item Code": f"CP-{cp_idx}" if cp_idx > 0 else "Cost Plus",
            "Description": clean_cell_str(cp.get("Description", "")) or f"Cost Plus Item #{cp_idx}",
            "Unit": clean_cell_str(cp.get("Unit", "")) or "—",
            "Rate Type": "Cost Plus",
            "Unit Price": u_price,
            "Quantity": qty,
            "Total Price": round(qty * u_price, 2),
        })

    return records


def _compute_wo_items_signature(rows: List[Dict[str, Any]]) -> str:
    """Compute a stable signature of committed Work Order Items to detect external state changes."""
    parts: List[str] = []
    for r in rows:
        parts.append(
            "|".join([
                str(r.get("_row_id", "")),
                str(r.get("Item Code", "")),
                str(r.get("Description", "")),
                str(r.get("Unit", "")),
                str(r.get("Rate Type", "")),
                f"{round(clean_float(r.get('Unit Price', 0.0), 0.0), 2):.2f}",
                f"{round(clean_float(r.get('Quantity', 0.0), 0.0), 2):.2f}",
            ])
        )
    return hashlib.md5("||".join(parts).encode("utf-8")).hexdigest()


def _sync_wo_items_state(committed_rows: List[Dict[str, Any]]) -> None:
    """Sync `wo_items_snapshot` and `wo_items_draft` whenever the underlying committed items change."""
    new_sig = _compute_wo_items_signature(committed_rows)
    prev_sig = str(st.session_state.get("wo_items_source_sig", "") or "")
    snap = st.session_state.get("wo_items_snapshot")
    if (
        prev_sig != new_sig
        or not isinstance(snap, list)
        or len(snap) != len(committed_rows)
    ):
        st.session_state["wo_items_snapshot"] = copy.deepcopy(committed_rows)
        st.session_state["wo_items_draft"] = copy.deepcopy(committed_rows)
        st.session_state["wo_items_source_sig"] = new_sig
        st.session_state["has_pending_qty_edits"] = False
        st.session_state["show_woi_qty_confirm_popup"] = False
        st.session_state["play_woi_qty_confirm_beep"] = False
        st.session_state["wo_items_editor_ver"] = int(st.session_state.get("wo_items_editor_ver", 0)) + 1


def _detect_pending_qty_edits(
    snapshot_rows: List[Dict[str, Any]],
    draft_rows: List[Dict[str, Any]],
) -> tuple[bool, int]:
    """Return (has_pending_qty_edits, modified_count) comparing draft vs snapshot quantities."""
    if len(snapshot_rows) != len(draft_rows):
        return (False, 0)
    modified_count = 0
    for s_row, d_row in zip(snapshot_rows, draft_rows):
        s_qty = round(clean_float(s_row.get("Quantity", 0.0), 0.0), 2)
        d_qty = round(clean_float(d_row.get("Quantity", 0.0), 0.0), 2)
        if abs(d_qty - s_qty) >= 0.005:
            modified_count += 1
    return (modified_count > 0, modified_count)


def _commit_wo_items_draft_quantities(draft_rows: List[Dict[str, Any]]) -> int:
    """Commit edited Quantity values from `wo_items_draft` into Agreement cart and Cost Plus state."""
    snapshot_rows: List[Dict[str, Any]] = st.session_state.get("wo_items_snapshot") or []
    cart: Dict[str, Dict[str, Any]] = dict(st.session_state.get("agr_cart", {}))
    agr_draft: Dict[str, Dict[str, Any]] = dict(st.session_state.get("agr_draft", {}))
    cp_items: List[Dict[str, Any]] = list(st.session_state.get("agr_cost_plus_items", []))
    pending_cp_updates: Dict[int, float] = dict(st.session_state.get("_agr_pending_cp_qty_updates") or {})

    agr_changed = False
    changed_count = 0

    for idx_r, d_row in enumerate(draft_rows):
        s_qty = (
            round(clean_float(snapshot_rows[idx_r].get("Quantity", 0.0), 0.0), 2)
            if idx_r < len(snapshot_rows)
            else 0.0
        )
        new_qty = round(max(0.0, clean_float(d_row.get("Quantity", 0.0), 0.0)), 2)
        if abs(new_qty - s_qty) < 0.005:
            continue

        changed_count += 1
        src = str(d_row.get("_source", ""))
        if src == "Agreement":
            rk = str(d_row.get("_rk", ""))
            if rk and rk in cart and isinstance(cart[rk], dict):
                if new_qty <= 0.0:
                    cart.pop(rk, None)
                    agr_draft.pop(rk, None)
                else:
                    u_price = round(clean_float(cart[rk].get("Unit_Price", 0.0), 0.0), 2)
                    cart[rk]["qty"] = new_qty
                    cart[rk]["Total_Price"] = round(new_qty * u_price, 2)
                    if rk in agr_draft and isinstance(agr_draft[rk], dict):
                        agr_draft[rk]["qty"] = new_qty
                    else:
                        agr_draft[rk] = {
                            "selected_price_col": str(cart[rk].get("selected_price_col") or ""),
                            "qty": new_qty,
                        }
                agr_changed = True
        elif src == "Cost Plus":
            cp_idx = int(d_row.get("_cp_idx") or 0)
            if cp_idx >= 1:
                pending_cp_updates[cp_idx] = new_qty
                for cp_it in cp_items:
                    if isinstance(cp_it, dict) and int(cp_it.get("index") or 0) == cp_idx:
                        u_cost = round(clean_float(cp_it.get("Unit_Cost", 0.0), 0.0), 2)
                        cp_it["Quantity"] = new_qty
                        cp_it["Total"] = round(new_qty * u_cost, 2)
                        break

    if agr_changed:
        st.session_state["agr_cart"] = cart
        st.session_state["agr_draft"] = agr_draft
        st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1

    if pending_cp_updates:
        st.session_state["_agr_pending_cp_qty_updates"] = pending_cp_updates
        st.session_state["agr_cost_plus_items"] = cp_items

    refreshed_rows = _build_wo_items_records(cart, cp_items)
    st.session_state["wo_items_snapshot"] = copy.deepcopy(refreshed_rows)
    st.session_state["wo_items_draft"] = copy.deepcopy(refreshed_rows)
    st.session_state["wo_items_source_sig"] = _compute_wo_items_signature(refreshed_rows)
    st.session_state["has_pending_qty_edits"] = False
    st.session_state["show_woi_qty_confirm_popup"] = False
    st.session_state["play_woi_qty_confirm_beep"] = False
    st.session_state["wo_items_editor_ver"] = int(st.session_state.get("wo_items_editor_ver", 0)) + 1
    return changed_count


def _cancel_wo_items_draft_quantities() -> None:
    """Discard pending Quantity edits and restore the snapshot values cleanly."""
    snap = st.session_state.get("wo_items_snapshot")
    st.session_state["wo_items_draft"] = copy.deepcopy(snap if isinstance(snap, list) else [])
    st.session_state["has_pending_qty_edits"] = False
    st.session_state["show_woi_qty_confirm_popup"] = False
    st.session_state["play_woi_qty_confirm_beep"] = False
    st.session_state["wo_items_editor_ver"] = int(st.session_state.get("wo_items_editor_ver", 0)) + 1


@st.dialog(
    "⚠️ تأكيد تعديل الكميات — Unsaved Quantity Changes",
    width="small",
    dismissible=False,
)
def _show_woi_qty_confirm_dialog() -> None:
    """Centered confirmation pop-up modal (with warning beep) for saving or canceling Quantity edits."""
    snap_rows: List[Dict[str, Any]] = st.session_state.get("wo_items_snapshot") or []
    draft_rows: List[Dict[str, Any]] = st.session_state.get("wo_items_draft") or []
    has_edits, mod_cnt = _detect_pending_qty_edits(snap_rows, draft_rows)
    if not has_edits:
        st.session_state["show_woi_qty_confirm_popup"] = False
        st.session_state["play_woi_qty_confirm_beep"] = False
        return

    changed_items_html: List[str] = []
    for s_row, d_row in zip(snap_rows, draft_rows):
        s_q = round(clean_float(s_row.get("Quantity", 0.0), 0.0), 2)
        d_q = round(clean_float(d_row.get("Quantity", 0.0), 0.0), 2)
        if abs(d_q - s_q) >= 0.005:
            code_txt = html.escape(str(d_row.get("Item Code", "—")))
            changed_items_html.append(
                f'<div style="display:flex; justify-content:space-between; gap:10px; padding:4px 10px; '
                f'border-radius:6px; background:rgba(15,23,42,0.45); border:1px solid rgba(254,243,199,0.28); '
                f'font-size:0.86rem; font-weight:800; color:#fef3c7;">'
                f'<span>{code_txt}</span>'
                f'<span dir="ltr">{s_q:,.2f} &rarr; <strong style="color:#4ade80;">{d_q:,.2f}</strong></span>'
                f'</div>'
            )

    summary_list_html = (
        '<div style="display:flex; flex-direction:column; gap:5px; margin:10px 0 14px 0; max-height:150px; overflow-y:auto;">'
        + "".join(changed_items_html)
        + "</div>"
    )
    item_word = "item" if mod_cnt == 1 else "items"

    st.markdown(
        (
            '<div class="woi-qty-dialog-marker" style="display:none;"></div>'
            '<div style="text-align:center; padding:4px 4px 10px 4px; color:#ffffff;">'
            f'<div dir="ltr" style="font-size:0.96rem; font-weight:800; line-height:1.55; color:#fef3c7;">'
            f'⚠️ Unsaved <strong>Quantity</strong> changes ({mod_cnt} {item_word} modified). '
            f'Click <strong>Save</strong> to commit or <strong>Cancel</strong> to restore previous values.'
            f'</div>'
            '<div dir="rtl" style="font-size:1.02rem; font-weight:900; line-height:1.65; color:#ffffff; margin-top:8px;">'
            'توجد تعديلات غير محفوظة في الكميات — اضغط <strong>حفظ</strong> للتأكيد أو <strong>إلغاء</strong> للاستعادة.'
            '</div>'
            f'{summary_list_html}'
            '</div>'
        ),
        unsafe_allow_html=True,
    )

    c_save, c_cancel = st.columns(2, gap="medium")
    with c_save:
        if st.button("💾 Save (حفظ التعديلات)", key="woi_popup_save_btn", width="stretch"):
            changed_cnt = _commit_wo_items_draft_quantities(draft_rows)
            if changed_cnt > 0:
                show_success_banner("تم حفظ تعديلات الكميات في بنود أمر العمل بنجاح", scope="screen")
            st.rerun()
    with c_cancel:
        if st.button("✖️ Cancel (إلغاء)", key="woi_popup_cancel_btn", width="stretch"):
            _cancel_wo_items_draft_quantities()
            st.rerun()


# ═════════════════════════════════════════════════════════════════════════════
# Stage 2 — Post-Creation Work Orders Manager Quantity Editing & Centered Modal
# ═════════════════════════════════════════════════════════════════════════════

def _enter_manager_qty_edit_mode(sel_rec: Dict[str, Any]) -> None:
    """Enter Stage 2 ('manage_edit') for a saved Work Order inside Work Orders Manager."""
    wo_id = str(sel_rec.get("id") or "").strip()
    raw_items = sel_rec.get("items") or []
    staged_items: List[Dict[str, Any]] = []
    for it in raw_items:
        if not isinstance(it, dict):
            continue
        it_copy = copy.deepcopy(it)
        q_v = round(max(0.0, clean_float(it_copy.get("W.O Qty", 0.0), 0.0)), 2)
        up_v = round(clean_float(it_copy.get("Unit_Price", 0.0), 0.0), 2)
        it_copy["W.O Qty"] = q_v
        it_copy["Unit_Price"] = up_v
        it_copy["Total_Price"] = round(q_v * up_v, 2)
        staged_items.append(it_copy)

    _init_type_val = str(sel_rec.get("type") or sel_rec.get("classification") or "").strip()
    if _init_type_val == _WO_TYPE_NONE_OPTION:
        _init_type_val = ""
    meta_snap: Dict[str, Any] = {
        "wo_number": str(sel_rec.get("wo_number") or "").strip(),
        "issue_date": str(sel_rec.get("issue_date") or "").strip(),
        "duration": str(sel_rec.get("duration") or "").strip(),
        "project_site": str(sel_rec.get("project_site") or "").strip(),
        "contractor": str(sel_rec.get("contractor") or "").strip(),
        "location": str(sel_rec.get("location") or "").strip(),
        "type": _init_type_val,
        "work_description": str(sel_rec.get("work_description") or "").strip(),
        "actual_work_order_value": parse_actual_wo_value(sel_rec.get("actual_work_order_value")),
        "items": copy.deepcopy(staged_items),
    }

    next_ver = int(st.session_state.get("manager_edit_version", st.session_state.get("manager_qty_editor_ver", 0))) + 1
    st.session_state["wo_lifecycle_mode"] = "manage_edit"
    st.session_state["manager_edit_wo_id"] = wo_id
    st.session_state["is_editing_wo"] = True
    st.session_state["is_creating_wo"] = False
    st.session_state["agr_wo_copy_panel_open"] = False
    st.session_state["wo_manager_expanded"] = True
    st.session_state["_agr_pending_collapse_mode"] = "edit"
    st.session_state["manager_edit_snapshot"] = copy.deepcopy(meta_snap)
    st.session_state["manager_edit_draft"] = copy.deepcopy(meta_snap)
    st.session_state["manager_qty_snapshot"] = copy.deepcopy(staged_items)
    st.session_state["manager_qty_draft"] = copy.deepcopy(staged_items)
    st.session_state["show_mgr_qty_confirm_popup"] = False
    st.session_state["play_mgr_qty_confirm_beep"] = False
    st.session_state["show_woi_qty_confirm_popup"] = False
    st.session_state["play_woi_qty_confirm_beep"] = False
    st.session_state["manager_edit_version"] = next_ver
    st.session_state["manager_qty_editor_ver"] = next_ver


def _exit_manager_qty_edit_mode() -> None:
    """Exit Stage 2 ('manage_edit') and deterministically clear all Edit-Mode flags, locks, and temporary draft keys."""
    next_ver = int(st.session_state.get("manager_edit_version", st.session_state.get("manager_qty_editor_ver", 0))) + 1
    st.session_state["wo_lifecycle_mode"] = "create"
    st.session_state["manager_edit_wo_id"] = ""
    st.session_state["is_editing_wo"] = False
    st.session_state["wo_edit_mode"] = False
    st.session_state["agr_wo_editing_id"] = ""
    st.session_state["agr_wo_editing_number"] = ""
    st.session_state["manager_edit_snapshot"] = {}
    st.session_state["manager_edit_draft"] = {}
    st.session_state["manager_qty_snapshot"] = []
    st.session_state["manager_qty_draft"] = []
    st.session_state["show_mgr_qty_confirm_popup"] = False
    st.session_state["play_mgr_qty_confirm_beep"] = False
    st.session_state["pending_delete_mgr_item_idx"] = None
    st.session_state["wo_backdated_pending"] = False
    st.session_state["wo_backdated_payload"] = None
    st.session_state["play_wo_backdated_beep"] = False
    st.session_state["show_agr_excel_preview"] = False
    st.session_state["agr_popup_select_mode"] = False
    st.session_state["show_cost_plus_modal"] = False
    st.session_state["cp_popup_confirm_close"] = False
    st.session_state["agr_wo_mgr_pending_del_rec"] = None
    st.session_state["agr_wo_mgr_preview_rec"] = None
    st.session_state["agr_wo_copy_panel_open"] = False
    st.session_state["_agr_live_dup_wo_modal"] = ""
    st.session_state["_agr_live_wo_rule03_modal"] = None
    st.session_state["_agr_pending_collapse_mode"] = ""
    st.session_state["agr_popup_target_mode"] = "create"
    st.session_state["cp_popup_target_mode"] = "create"
    st.session_state["mgr_agr_draft"] = {}
    st.session_state["mgr_cp_popup_items"] = []
    st.session_state["manager_edit_version"] = next_ver
    st.session_state["manager_qty_editor_ver"] = next_ver
    st.session_state["_agr_clear_wo_dup_lock_js"] = True
    for _stale_k in [str(k) for k in list(st.session_state.keys()) if str(k).startswith("mgr_ed_")]:
        st.session_state.pop(_stale_k, None)


def _on_mgr_end_edit_click(cur_wo_id: str = "") -> None:
    """
    Button on_click callback for 'End Edit' in Work Orders Manager.
    Executes before any widgets or confirm dialogs render on the rerun so Edit Mode
    tears down immediately (whether edits were made or not), resets the selector
    dropdown to the unselected default option (hiding Selected Work Order Detail),
    and scrolls Work Orders Manager cleanly to the top of the viewport.
    """
    _exit_manager_qty_edit_mode()
    st.session_state["opened_wo_key"] = None
    st.session_state.pop("_agr_reselect_wo_id", None)
    st.session_state["agr_wo_mgr_select"] = _WO_NONE_OPTION
    st.session_state["_agr_reset_wo_mgr_select"] = True
    st.session_state["agr_wo_mgr_error"] = ""
    st.session_state["agr_wo_mgr_notice"] = ""
    st.session_state.pop("_agr_pin_wo_mgr_scroll", None)
    st.session_state["wo_manager_expanded"] = True
    st.session_state["prev_wo_manager_expanded"] = True
    if _EXPANDER_SUPPORTS_ON_CHANGE:
        st.session_state[_exp_key("agr_hist_exp")] = True
    st.session_state["_agr_scroll_target"] = "wo_mgr_top"


def _detect_manager_qty_edits(
    snap_items: List[Dict[str, Any]],
    draft_items: List[Dict[str, Any]],
) -> tuple[bool, int]:
    """Return (has_edits, modified_count) comparing manager_qty_draft vs manager_qty_snapshot."""
    if len(snap_items) != len(draft_items):
        return (False, 0)
    mod_count = 0
    for s_it, d_it in zip(snap_items, draft_items):
        s_q = round(clean_float(s_it.get("W.O Qty", 0.0), 0.0), 2)
        d_q = round(clean_float(d_it.get("W.O Qty", 0.0), 0.0), 2)
        if abs(d_q - s_q) >= 0.005:
            mod_count += 1
    return (mod_count > 0, mod_count)


_MGR_META_FIELDS: List[tuple[str, str]] = [
    ("wo_number", "W.O No."),
    ("issue_date", "Issued Date"),
    ("duration", "Duration"),
    ("project_site", "Project Name"),
    ("contractor", "Contractor"),
    ("location", "Location"),
    ("type", "Type"),
    ("work_description", "Work Description"),
]


def _detect_manager_all_edits(
    edit_snap: Dict[str, Any],
    edit_draft: Dict[str, Any],
    qty_snap: List[Dict[str, Any]],
    qty_draft: List[Dict[str, Any]],
) -> tuple[bool, List[tuple[str, str, str]], int]:
    """
    Detect all diffs across metadata, Work Description, and Required Quantity.
    Returns (has_any_diff, meta_diffs[(label, old_val, new_val)], qty_mod_count).
    """
    meta_diffs: List[tuple[str, str, str]] = []
    if isinstance(edit_snap, dict) and isinstance(edit_draft, dict):
        for f_key, f_lbl in _MGR_META_FIELDS:
            old_v = str(edit_snap.get(f_key, "") or "").strip()
            new_v = str(edit_draft.get(f_key, "") or "").strip()
            if old_v != new_v:
                meta_diffs.append((f_lbl, old_v, new_v))
        old_av = parse_actual_wo_value(edit_snap.get("actual_work_order_value"))
        new_av = parse_actual_wo_value(edit_draft.get("actual_work_order_value"))
        av_changed = (
            (old_av is None) != (new_av is None)
            or (old_av is not None and new_av is not None and abs(new_av - old_av) >= 0.005)
        )
        if av_changed:
            meta_diffs.append(
                (
                    "Actual Work Order Value (القيمة الفعلية لأمر الشغل)",
                    format_actual_wo_value(old_av, unset_text="غير محدد"),
                    format_actual_wo_value(new_av, unset_text="غير محدد"),
                )
            )
    has_qty, qty_cnt = _detect_manager_qty_edits(qty_snap, qty_draft)
    return (bool(meta_diffs) or has_qty, meta_diffs, qty_cnt)


def _commit_manager_qty_edits(
    wo_id: str,
    draft_items: List[Dict[str, Any]],
    edit_draft: Optional[Dict[str, Any]] = None,
) -> tuple[bool, str, str]:
    """
    Commit staged Stage 2 metadata, Work Description, and Quantity edits to the saved Work Order in history.
    Returns (ok, saved_wo_no, error_msg).
    """
    history = get_wo_history()
    target_idx = -1
    for idx_h, rec_h in enumerate(history):
        if isinstance(rec_h, dict) and str(rec_h.get("id", "")).strip() == str(wo_id).strip():
            target_idx = idx_h
            break
    if target_idx < 0:
        return (False, "", "Work Order record not found.")

    rec = copy.deepcopy(history[target_idx])
    meta = edit_draft if isinstance(edit_draft, dict) else {}

    orig_wo_no = str(rec.get("wo_number", "")).strip()
    new_wo_no_raw = str(meta.get("wo_number") if "wo_number" in meta else orig_wo_no).strip()
    if not new_wo_no_raw:
        return (False, "", "رقم أمر العمل (Work Order Number) مطلوب ولا يمكن تركه فارغاً.")

    segs_new = parse_wo_number_segments(new_wo_no_raw)
    if segs_new is not None:
        new_wo_no = format_wo_number_canonical(*segs_new)
        dup_full, dup_s = check_wo_number_uniqueness(
            new_wo_no,
            segs_new[3],
            history,
            exclude_wo_id=str(rec.get("id") or wo_id),
        )
        if dup_full:
            return (False, "", f"رقم أمر العمل '{new_wo_no}' مستخدم بالفعل في أمر عمل آخر — يرجى اختيار رقم مختلف.")
        if dup_s:
            return (
                False,
                "",
                f"السيريال العام (S = {segs_new[3]}) مستخدم بالفعل في أمر العمل '{dup_s}' — يجب أن يكون السيريال العام فريداً ولا يتكرر.",
            )
    else:
        if new_wo_no_raw.lower() != orig_wo_no.lower():
            return (
                False,
                "",
                "صيغة رقم أمر الشغل غير صالحة — يجب أن تتبع الصيغة D-MM-YYYY-S (مثال: 2-08-2026-20).",
            )
        new_wo_no = new_wo_no_raw
        # Prevent duplicate Work Order Number collision with any other saved Work Order
        for idx_h, rec_h in enumerate(history):
            if idx_h == target_idx or not isinstance(rec_h, dict):
                continue
            other_no = normalize_wo_number_canonical(rec_h.get("wo_number", ""))
            if other_no and other_no.lower() == new_wo_no.lower():
                return (False, "", f"رقم أمر العمل '{new_wo_no}' مستخدم بالفعل في أمر عمل آخر — يرجى اختيار رقم مختلف.")

    new_issue_date = str(meta.get("issue_date") if "issue_date" in meta else rec.get("issue_date") or "").strip()
    new_duration = str(meta.get("duration") if "duration" in meta else rec.get("duration") or "").strip()
    new_project_site = str(meta.get("project_site") if "project_site" in meta else rec.get("project_site") or "").strip()
    if new_project_site == _PROJECT_NONE_OPTION:
        new_project_site = ""
    new_contractor = str(meta.get("contractor") if "contractor" in meta else rec.get("contractor") or "").strip()
    new_location = str(meta.get("location") if "location" in meta else rec.get("location") or "").strip()
    new_type_raw = str(
        meta.get("type") if "type" in meta else (rec.get("type") or rec.get("classification") or "")
    ).strip()
    new_type = "" if new_type_raw == _WO_TYPE_NONE_OPTION else new_type_raw
    new_work_desc = str(
        meta.get("work_description") if "work_description" in meta else rec.get("work_description") or ""
    ).strip()

    is_dur_valid = bool(
        new_duration
        and new_duration.isascii()
        and new_duration.isdigit()
        and int(new_duration) > 0
    )

    mgr_missing_errs: List[str] = []
    if not new_issue_date:
        mgr_missing_errs.append("Issued Date (تاريخ الإصدار) مطلوب.")
    if not new_duration:
        mgr_missing_errs.append("Duration (مدة التنفيذ بالأيام) مطلوب.")
    elif not is_dur_valid:
        mgr_missing_errs.append("Duration (مدة التنفيذ بالأيام) — يجب إدخال رقم صحيح أكبر من الصفر.")
    if not new_project_site:
        mgr_missing_errs.append("Project Name (اسم المشروع) مطلوب.")
    if not new_contractor:
        mgr_missing_errs.append("Contractor (اسم المقاول) مطلوب.")
    if not new_location:
        mgr_missing_errs.append("Location (الموقع) مطلوب.")
    if not new_type:
        mgr_missing_errs.append("Type (نوع أمر الشغل) مطلوب.")
    if not new_work_desc:
        mgr_missing_errs.append("Work Description / Scope of Work (وصف الأعمال / نطاق العمل) مطلوب.")
    if not [it for it in (draft_items or []) if isinstance(it, dict)]:
        mgr_missing_errs.append("Work Order Items (بنود أمر العمل — يجب وجود بند واحد على الأقل).")
    if mgr_missing_errs:
        return (False, "", "\n".join(mgr_missing_errs))

    rec["wo_number"] = new_wo_no
    rec["issue_date"] = new_issue_date
    rec["duration"] = new_duration
    rec["project_site"] = new_project_site
    rec["contractor"] = new_contractor
    rec["location"] = new_location
    rec["type"] = new_type
    rec["work_description"] = new_work_desc
    if "actual_work_order_value" in meta:
        rec["actual_work_order_value"] = parse_actual_wo_value(meta.get("actual_work_order_value"))

    updated_items: List[Dict[str, Any]] = []
    agr_sum = 0.0
    cp_sum = 0.0
    for it in draft_items:
        if not isinstance(it, dict):
            continue
        it_c = copy.deepcopy(it)
        q_v = round(max(0.0, clean_float(it_c.get("W.O Qty", 0.0), 0.0)), 2)
        up_v = round(clean_float(it_c.get("Unit_Price", 0.0), 0.0), 2)
        tp_v = round(q_v * up_v, 2)
        it_c["W.O Qty"] = q_v
        it_c["Unit_Price"] = up_v
        it_c["Total_Price"] = tp_v
        updated_items.append(it_c)
        if str(it_c.get("Source", "")).strip().lower() == "cost plus":
            cp_sum += tp_v
        else:
            agr_sum += tp_v

    agr_sum = round(agr_sum, 2)
    cp_sum = round(cp_sum, 2)
    grand_tot = round(agr_sum + cp_sum, 2)
    rec["items"] = updated_items
    rec["items_count"] = len(updated_items)
    rec["agreement_total"] = agr_sum
    rec["cost_plus_total"] = cp_sum
    rec["grand_total"] = grand_tot
    rec["updated_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rec = migrate_wo_record(rec) or rec

    history[target_idx] = rec
    persist_wo_history(history)
    wo_no = str(rec.get("wo_number") or wo_id)
    st.session_state["_agr_reselect_wo_id"] = str(rec.get("id") or wo_id)

    # Refresh snapshot & draft from the newly saved record while staying in Edit Mode
    _ref_type_val = str(rec.get("type") or rec.get("classification") or "").strip()
    if _ref_type_val == _WO_TYPE_NONE_OPTION:
        _ref_type_val = ""
    refreshed_snap: Dict[str, Any] = {
        "wo_number": str(rec.get("wo_number") or "").strip(),
        "issue_date": str(rec.get("issue_date") or "").strip(),
        "duration": str(rec.get("duration") or "").strip(),
        "project_site": str(rec.get("project_site") or "").strip(),
        "contractor": str(rec.get("contractor") or "").strip(),
        "location": str(rec.get("location") or "").strip(),
        "type": _ref_type_val,
        "work_description": str(rec.get("work_description") or "").strip(),
        "actual_work_order_value": parse_actual_wo_value(rec.get("actual_work_order_value")),
        "items": copy.deepcopy(updated_items),
    }
    next_ver = int(st.session_state.get("manager_edit_version", st.session_state.get("manager_qty_editor_ver", 0))) + 1
    st.session_state["wo_lifecycle_mode"] = "manage_edit"
    st.session_state["manager_edit_wo_id"] = str(rec.get("id") or wo_id)
    st.session_state["manager_edit_snapshot"] = copy.deepcopy(refreshed_snap)
    st.session_state["manager_edit_draft"] = copy.deepcopy(refreshed_snap)
    st.session_state["manager_qty_snapshot"] = copy.deepcopy(updated_items)
    st.session_state["manager_qty_draft"] = copy.deepcopy(updated_items)
    st.session_state["show_mgr_qty_confirm_popup"] = False
    st.session_state["play_mgr_qty_confirm_beep"] = False
    st.session_state["manager_edit_version"] = next_ver
    st.session_state["manager_qty_editor_ver"] = next_ver
    st.session_state["_agr_pin_wo_mgr_scroll"] = True
    return (True, wo_no, "")


def _save_manager_wo_items_update(
    wo_id: str,
    new_items: List[Dict[str, Any]],
) -> tuple[bool, str, str]:
    """
    Persist updated items list to the currently edited Work Order in Work Orders Manager,
    recalculate totals, and refresh manager snapshot/draft while preserving unsaved metadata edits.
    """
    history = get_wo_history()
    target_idx = -1
    for idx_h, rec_h in enumerate(history):
        if isinstance(rec_h, dict) and str(rec_h.get("id", "")).strip() == str(wo_id).strip():
            target_idx = idx_h
            break
    if target_idx < 0:
        return (False, "", "Work Order record not found.")

    rec = copy.deepcopy(history[target_idx])
    updated_items: List[Dict[str, Any]] = []
    agr_sum = 0.0
    cp_sum = 0.0
    for it in new_items:
        if not isinstance(it, dict):
            continue
        it_c = copy.deepcopy(it)
        q_v = round(max(0.0, clean_float(it_c.get("W.O Qty", 0.0), 0.0)), 2)
        up_v = round(clean_float(it_c.get("Unit_Price", 0.0), 0.0), 2)
        tp_v = round(q_v * up_v, 2)
        it_c["W.O Qty"] = q_v
        it_c["Unit_Price"] = up_v
        it_c["Total_Price"] = tp_v
        updated_items.append(it_c)
        if str(it_c.get("Source", "")).strip().lower() == "cost plus":
            cp_sum += tp_v
        else:
            agr_sum += tp_v

    agr_sum = round(agr_sum, 2)
    cp_sum = round(cp_sum, 2)
    grand_tot = round(agr_sum + cp_sum, 2)
    rec["items"] = updated_items
    rec["items_count"] = len(updated_items)
    rec["agreement_total"] = agr_sum
    rec["cost_plus_total"] = cp_sum
    rec["grand_total"] = grand_tot
    rec["updated_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rec = migrate_wo_record(rec) or rec

    history[target_idx] = rec
    persist_wo_history(history)
    wo_no = str(rec.get("wo_number") or wo_id)
    st.session_state["_agr_reselect_wo_id"] = str(rec.get("id") or wo_id)

    e_snap = dict(st.session_state.get("manager_edit_snapshot") or {})
    e_draft = dict(st.session_state.get("manager_edit_draft") or {})
    e_snap["items"] = copy.deepcopy(updated_items)
    e_draft["items"] = copy.deepcopy(updated_items)
    st.session_state["manager_edit_snapshot"] = e_snap
    st.session_state["manager_edit_draft"] = e_draft
    st.session_state["manager_qty_snapshot"] = copy.deepcopy(updated_items)
    st.session_state["manager_qty_draft"] = copy.deepcopy(updated_items)
    st.session_state["manager_qty_editor_ver"] = int(st.session_state.get("manager_qty_editor_ver", 0)) + 1
    st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
    st.session_state["_agr_pin_wo_mgr_scroll"] = True
    return (True, wo_no, "")


def _find_mgr_agreement_item_index_by_rk(
    snap_items: List[Dict[str, Any]],
    rk: str,
    lookup: Optional[Dict[str, Dict[str, Any]]] = None,
) -> int:
    """Locate an Agreement item in manager_qty_snapshot by row_key (or fallback Item_Code)."""
    rk_s = str(rk or "").strip()
    if not rk_s or not isinstance(snap_items, list):
        return -1
    for idx_i, it in enumerate(snap_items):
        if not isinstance(it, dict):
            continue
        if str(it.get("Source", "")).strip().lower() == "cost plus":
            continue
        if str(it.get("row_key") or "").strip() == rk_s:
            return idx_i
    base_it = (lookup or {}).get(rk_s) if isinstance(lookup, dict) else None
    target_ic = clean_cell_str(base_it.get("Item_Code", "")) if isinstance(base_it, dict) else ""
    if target_ic:
        for idx_i, it in enumerate(snap_items):
            if not isinstance(it, dict):
                continue
            if str(it.get("Source", "")).strip().lower() == "cost plus":
                continue
            if clean_cell_str(it.get("Item_Code", "")) == target_ic:
                return idx_i
    return -1


def _build_mgr_agreement_cart_map(
    snap_items: List[Dict[str, Any]],
    lookup: Optional[Dict[str, Dict[str, Any]]] = None,
) -> Dict[str, Dict[str, Any]]:
    """Build a cart-shaped dict from the open Work Order's Agreement items for Pop-up Agreement items."""
    out: Dict[str, Dict[str, Any]] = {}
    if not isinstance(snap_items, list):
        return out
    code_to_rk: Dict[str, str] = {}
    if isinstance(lookup, dict):
        for l_rk, l_info in lookup.items():
            if isinstance(l_info, dict):
                ic = clean_cell_str(l_info.get("Item_Code", ""))
                if ic and ic not in code_to_rk:
                    code_to_rk[ic] = str(l_rk)
    for it in snap_items:
        if not isinstance(it, dict):
            continue
        if str(it.get("Source", "")).strip().lower() == "cost plus":
            continue
        rk = str(it.get("row_key") or "").strip()
        if not rk:
            ic = clean_cell_str(it.get("Item_Code", ""))
            rk = code_to_rk.get(ic, "")
        if not rk:
            continue
        q_v = round(clean_float(it.get("W.O Qty", 0.0), 0.0), 2)
        up_v = round(clean_float(it.get("Unit_Price", 0.0), 0.0), 2)
        out[rk] = {
            "Item_Code": clean_cell_str(it.get("Item_Code", rk)),
            "Description": clean_cell_str(it.get("Description", "")),
            "Unit": clean_cell_str(it.get("Unit", "")),
            "Unit_Price": up_v,
            "selected_price_col": clean_cell_str(it.get("Rate_Type", "")),
            "qty": q_v,
            "Total_Price": round(q_v * up_v, 2),
        }
    return out


def _upsert_agreement_item_in_manager_wo(
    wo_id: str,
    rk: str,
    new_item: Dict[str, Any],
) -> tuple[bool, bool]:
    """Add or update an Agreement item in the open saved Work Order during Manager Edit Mode."""
    snap_items: List[Dict[str, Any]] = copy.deepcopy(st.session_state.get("manager_qty_snapshot") or [])
    lookup: Dict[str, Dict[str, Any]] = st.session_state.get("agr_row_lookup", {})
    existing_idx = _find_mgr_agreement_item_index_by_rk(snap_items, rk, lookup)
    if existing_idx >= 0:
        cur = snap_items[existing_idx]
        if (
            str(cur.get("Rate_Type") or "") == str(new_item.get("Rate_Type") or "")
            and abs(round(clean_float(cur.get("W.O Qty", 0.0), 0.0), 2) - round(clean_float(new_item.get("W.O Qty", 0.0), 0.0), 2)) < 0.005
        ):
            return (True, False)
        snap_items[existing_idx] = copy.deepcopy(new_item)
    else:
        snap_items.append(copy.deepcopy(new_item))
    ok, _, _ = _save_manager_wo_items_update(wo_id, snap_items)
    return (ok, ok)


def _append_cost_plus_items_to_manager_wo(
    wo_id: str,
    cp_rows: List[Dict[str, Any]],
) -> tuple[bool, int]:
    """Append newly entered Cost Plus items to the open saved Work Order during Manager Edit Mode."""
    snap_items: List[Dict[str, Any]] = copy.deepcopy(st.session_state.get("manager_qty_snapshot") or [])
    max_cp_num = 0
    for it in snap_items:
        if not isinstance(it, dict):
            continue
        if str(it.get("Source", "")).strip().lower() == "cost plus":
            ic_s = clean_cell_str(it.get("Item_Code", ""))
            m_cp = re.match(r"^CP-(\d+)$", ic_s, flags=re.IGNORECASE)
            if m_cp:
                max_cp_num = max(max_cp_num, int(m_cp.group(1)))
            else:
                max_cp_num += 1
    added = 0
    for cp in cp_rows:
        if not isinstance(cp, dict):
            continue
        desc_s = clean_cell_str(cp.get("Description", ""))
        unit_s = clean_cell_str(cp.get("Unit", "")) or "—"
        q_v = round(clean_float(cp.get("Quantity", 0.0), 0.0), 2)
        p_v = round(clean_float(cp.get("Unit_Cost", 0.0), 0.0), 2)
        if not desc_s or q_v <= 0 or p_v <= 0:
            continue
        max_cp_num += 1
        snap_items.append(
            {
                "Source": "Cost Plus",
                "Item_Code": f"CP-{max_cp_num}",
                "Description": desc_s,
                "Unit": unit_s,
                "Rate_Type": "Cost Plus",
                "W.O Qty": q_v,
                "Unit_Price": p_v,
                "Total_Price": round(q_v * p_v, 2),
            }
        )
        added += 1
    if added <= 0:
        return (False, 0)
    ok, _, _ = _save_manager_wo_items_update(wo_id, snap_items)
    return (ok, added if ok else 0)


def _delete_item_from_manager_wo(
    wo_id: str,
    item_idx: int,
) -> tuple[bool, str]:
    """Remove an item by index from the open saved Work Order during Manager Edit Mode."""
    snap_items: List[Dict[str, Any]] = copy.deepcopy(st.session_state.get("manager_qty_snapshot") or [])
    if not (0 <= item_idx < len(snap_items)):
        return (False, "")
    snap_items.pop(item_idx)
    ok, wo_no, _ = _save_manager_wo_items_update(wo_id, snap_items)
    return (ok, wo_no)


@st.dialog(
    "⚠️ تأكيد تحديث أمر العمل — Confirm Work Order Update",
    width="small",
    dismissible=False,
)
def _show_manager_qty_confirm_dialog() -> None:
    """Stage 2 centered confirmation pop-up modal (with warning beep) for metadata, Work Description & Quantity edits."""
    wo_id = str(st.session_state.get("manager_edit_wo_id") or "").strip()
    edit_snap: Dict[str, Any] = st.session_state.get("manager_edit_snapshot") or {}
    edit_draft: Dict[str, Any] = st.session_state.get("manager_edit_draft") or {}
    snap_items: List[Dict[str, Any]] = st.session_state.get("manager_qty_snapshot") or []
    draft_items: List[Dict[str, Any]] = st.session_state.get("manager_qty_draft") or []

    has_any, meta_diffs, qty_mod_cnt = _detect_manager_all_edits(edit_snap, edit_draft, snap_items, draft_items)
    if not wo_id or not has_any:
        st.session_state["show_mgr_qty_confirm_popup"] = False
        st.session_state["play_mgr_qty_confirm_beep"] = False
        return

    wo_no_display = str(edit_snap.get("wo_number") or wo_id)
    orig_wo_no = str(edit_snap.get("wo_number") or "").strip()
    new_wo_no = str(edit_draft.get("wo_number") or "").strip()
    wo_hist_now = get_wo_history()

    # Check for empty, invalid D-MM-YYYY-S, duplicate normalized full number, or duplicate S
    dup_err_msg = ""
    segs_new = parse_wo_number_segments(new_wo_no)
    if not new_wo_no:
        dup_err_msg = "⚠️ رقم أمر العمل (Work Order Number) لا يمكن أن يكون فارغاً."
    elif segs_new is not None:
        canonical_new = format_wo_number_canonical(*segs_new)
        dup_full, dup_s = check_wo_number_uniqueness(
            canonical_new,
            segs_new[3],
            wo_hist_now,
            exclude_wo_id=wo_id,
        )
        if dup_full:
            dup_err_msg = f"⚠️ رقم أمر العمل '{canonical_new}' موجود بالفعل في أمر عمل آخر — لا يمكن التكرار."
        elif dup_s:
            dup_err_msg = f"⚠️ السيريال العام (S = {segs_new[3]}) مستخدم بالفعل في أمر العمل '{dup_s}' — لا يمكن التكرار."
    else:
        if new_wo_no.lower() != orig_wo_no.lower():
            dup_err_msg = "⚠️ صيغة رقم أمر الشغل غير صالحة — يجب أن تتبع الصيغة D-MM-YYYY-S."
        else:
            for rec_h in wo_hist_now:
                if not isinstance(rec_h, dict):
                    continue
                if str(rec_h.get("id", "")).strip() == wo_id:
                    continue
                if normalize_wo_number_canonical(rec_h.get("wo_number", "")).lower() == new_wo_no.lower():
                    dup_err_msg = f"⚠️ رقم أمر العمل '{new_wo_no}' موجود بالفعل في أمر عمل آخر — لا يمكن التكرار."
                    break

    old_grand = round(sum(round(clean_float(r.get("Total_Price", 0.0), 0.0), 2) for r in snap_items), 2)
    new_grand = round(sum(round(clean_float(r.get("Total_Price", 0.0), 0.0), 2) for r in draft_items), 2)

    changed_rows_html: List[str] = []
    for f_lbl, old_v, new_v in meta_diffs:
        old_disp = html.escape((old_v[:38] + "…") if len(old_v) > 38 else (old_v or "—"))
        new_disp = html.escape((new_v[:38] + "…") if len(new_v) > 38 else (new_v or "—"))
        changed_rows_html.append(
            f'<div style="display:flex; flex-direction:column; gap:2px; padding:5px 10px; '
            f'border-radius:6px; background:rgba(15,23,42,0.48); border:1px solid rgba(254,243,199,0.28); '
            f'font-size:0.82rem; font-weight:800; color:#fef3c7; text-align:left;">'
            f'<span style="color:#fbbf24;">✏️ {html.escape(f_lbl)}</span>'
            f'<span dir="auto">{old_disp} &rarr; <strong style="color:#4ade80;">{new_disp}</strong></span>'
            f'</div>'
        )
    for s_it, d_it in zip(snap_items, draft_items):
        s_q = round(clean_float(s_it.get("W.O Qty", 0.0), 0.0), 2)
        d_q = round(clean_float(d_it.get("W.O Qty", 0.0), 0.0), 2)
        if abs(d_q - s_q) >= 0.005:
            ic_txt = html.escape(clean_cell_str(d_it.get("Item_Code", "")) or "—")
            changed_rows_html.append(
                f'<div style="display:flex; justify-content:space-between; gap:10px; padding:4px 10px; '
                f'border-radius:6px; background:rgba(15,23,42,0.48); border:1px solid rgba(254,243,199,0.28); '
                f'font-size:0.84rem; font-weight:800; color:#fef3c7;">'
                f'<span>Qty ({ic_txt})</span>'
                f'<span dir="ltr">{s_q:,.2f} &rarr; <strong style="color:#4ade80;">{d_q:,.2f}</strong></span>'
                f'</div>'
            )

    summary_html = (
        '<div style="display:flex; flex-direction:column; gap:5px; margin:10px 0 10px 0; max-height:175px; overflow-y:auto;">'
        + "".join(changed_rows_html)
        + "</div>"
    )
    total_changes = len(meta_diffs) + qty_mod_cnt
    change_word = "change" if total_changes == 1 else "changes"
    grand_html = (
        f'<div dir="ltr" style="font-size:0.88rem; font-weight:900; color:#d1fae5; margin-top:4px;">'
        f'Grand Total: {old_grand:,.2f} &rarr; <span style="color:#4ade80;">{new_grand:,.2f} EGP</span>'
        f'</div>'
        if qty_mod_cnt > 0
        else ""
    )
    dup_html = (
        f'<div dir="rtl" style="margin-top:8px; padding:7px 10px; border-radius:8px; '
        f'background:rgba(220,38,38,0.38); border:1.5px solid #fca5a5; color:#ffffff; '
        f'font-size:0.86rem; font-weight:900;">{html.escape(dup_err_msg)}</div>'
        if dup_err_msg
        else ""
    )

    st.markdown(
        (
            '<div class="woi-qty-dialog-marker" style="display:none;"></div>'
            '<div style="text-align:center; padding:4px 4px 10px 4px; color:#ffffff;">'
            f'<div dir="ltr" style="font-size:0.95rem; font-weight:900; color:#fde68a; margin-bottom:6px;">'
            f'📋 Work Order: {html.escape(wo_no_display)}'
            f'</div>'
            f'<div dir="ltr" style="font-size:0.90rem; font-weight:800; line-height:1.5; color:#fef3c7;">'
            f'Confirm saving <strong>{total_changes} {change_word}</strong> to this saved Work Order?'
            f'</div>'
            '<div dir="rtl" style="font-size:0.96rem; font-weight:900; line-height:1.6; color:#ffffff; margin-top:6px;">'
            'هل تريد تأكيد حفظ التعديلات في أمر العمل المحفوظ؟'
            '</div>'
            f'{summary_html}'
            f'{grand_html}'
            f'{dup_html}'
            '</div>'
        ),
        unsafe_allow_html=True,
    )

    mc_cancel, mc_ok = st.columns(2, gap="medium")
    with mc_cancel:
        if st.button("✖️ Cancel (إلغاء)", key="mgr_qty_popup_cancel_btn", width="stretch"):
            next_v = int(st.session_state.get("manager_edit_version", st.session_state.get("manager_qty_editor_ver", 0))) + 1
            st.session_state["manager_edit_draft"] = copy.deepcopy(edit_snap)
            st.session_state["manager_qty_draft"] = copy.deepcopy(snap_items)
            st.session_state["show_mgr_qty_confirm_popup"] = False
            st.session_state["play_mgr_qty_confirm_beep"] = False
            st.session_state["manager_edit_version"] = next_v
            st.session_state["manager_qty_editor_ver"] = next_v
            st.session_state["_agr_pin_wo_mgr_scroll"] = True
            st.rerun()
    with mc_ok:
        if st.button(
            "✅ Confirm Update (تأكيد التحديث)",
            key="mgr_qty_popup_confirm_btn",
            disabled=bool(dup_err_msg),
            width="stretch",
        ):
            _wo_no_changed = new_wo_no.lower() != orig_wo_no.lower()
            if _wo_no_changed and segs_new is not None:
                is_bd, latest_ym, latest_wo = check_wo_backdated(
                    segs_new[1],
                    segs_new[2],
                    wo_hist_now,
                    exclude_wo_id=wo_id,
                )
                if is_bd and latest_ym is not None:
                    st.session_state["show_mgr_qty_confirm_popup"] = False
                    st.session_state["play_mgr_qty_confirm_beep"] = False
                    st.session_state["wo_backdated_pending"] = True
                    st.session_state["play_wo_backdated_beep"] = True
                    st.session_state["wo_backdated_payload"] = {
                        "mode": "manager_edit",
                        "wo_id": wo_id,
                        "draft_items": copy.deepcopy(draft_items),
                        "edit_draft": copy.deepcopy(edit_draft),
                        "entered_wo_no": format_wo_number_canonical(*segs_new),
                        "entered_mm": segs_new[1],
                        "entered_yyyy": segs_new[2],
                        "latest_mm": latest_ym[0],
                        "latest_yyyy": latest_ym[1],
                        "latest_wo_no": latest_wo,
                    }
                    st.rerun()

            ok_saved, saved_wo_no, err_msg = _commit_manager_qty_edits(wo_id, draft_items, edit_draft)
            if ok_saved:
                show_success_banner(f"تم حفظ تحديثات أمر العمل '{saved_wo_no}' بنجاح", scope="screen")
            elif err_msg:
                st.session_state["show_mgr_qty_confirm_popup"] = False
                st.session_state["play_mgr_qty_confirm_beep"] = False
                st.session_state["agr_wo_mgr_error"] = err_msg.replace("\n", " • ")
                st.session_state["_agr_live_wo_rule03_modal"] = {
                    "title": "⚠️ تنبيه — تحقق إلزامي في تعديل أمر الشغل (Rule_03)",
                    "messages": [m.strip() for m in str(err_msg).splitlines() if m.strip()],
                }
            st.rerun()


@st.dialog(
    "⚠️ تأكيد إلغاء إنشاء أمر الشغل — Cancel Work Order Creation",
    width="small",
    dismissible=False,
)
def _show_cancel_wo_creation_dialog() -> None:
    """Centered red confirmation modal (RULE_02 style) to confirm cancelling current Work Order creation or continuing."""
    if not st.session_state.get("show_cancel_wo_creation_modal", False):
        return

    st.markdown(
        (
            '<div class="cp-del-dialog-marker" style="display:none;"></div>'
            '<div dir="rtl" style="text-align:center; padding:8px 6px 18px 6px; color:#ffffff;">'
            '<div style="font-size:1.12rem; font-weight:900; line-height:1.7; text-shadow:0 1px 3px rgba(0,0,0,0.35);">'
            'هل أنت متأكد من إلغاء إنشاء أمر الشغل الحالي؟'
            '</div>'
            '<div dir="ltr" style="font-size:0.90rem; font-weight:800; color:#fef2f2; margin-top:6px;">'
            'Are you sure you want to cancel the current Work Order creation?'
            '</div>'
            '<div style="font-size:0.86rem; font-weight:700; color:#fee2e2; margin-top:10px; line-height:1.55;">'
            '⚠️ تحذير: سيتم مسح جميع البنود والبيانات المدخلة في أمر الشغل الحالي والعودة إلى الشاشة الرئيسية.'
            '</div>'
            '</div>'
        ),
        unsafe_allow_html=True,
    )

    cc_cont, cc_confirm = st.columns(2, gap="medium")
    with cc_cont:
        if st.button("استمرار (Continue)", key="cancel_wo_create_continue_btn", width="stretch"):
            st.session_state["show_cancel_wo_creation_modal"] = False
            st.session_state["play_cancel_wo_creation_beep"] = False
            st.rerun()
    with cc_confirm:
        if st.button("تأكيد الإلغاء (Confirm Cancel)", key="cancel_wo_create_confirm_btn", width="stretch"):
            st.session_state["show_cancel_wo_creation_modal"] = False
            st.session_state["play_cancel_wo_creation_beep"] = False
            st.session_state["wo_package_panel_open"] = False
            st.session_state["is_creating_wo"] = False
            st.session_state["_agr_pending_wo_reset_after_save"] = True
            show_success_banner("تم إلغاء إنشاء أمر الشغل ومسح البيانات بنجاح", scope="screen")
            st.rerun()


def _build_manager_edit_items_table_html(
    wo_no: str,
    snap_items: List[Dict[str, Any]],
    draft_items: List[Dict[str, Any]],
    editor_ver: int = 0,
) -> str:
    """
    Build the Stage 2 Work Orders Manager editable Quantity table as pure HTML (zero three-dots
    column menus, zero sort/statistics/format/autosize controls), preserving exact `.wo-sel-items-table`
    formatting, highlighting the editable Quantity column in warm amber/gold, recalculating Total Price
    and Grand Total live (#,##0.00), and opening the centered confirmation Pop-up modal on Save.
    """
    rows_html: List[str] = []
    grand_total = 0.0
    mod_count = 0

    for idx_m, s_it in enumerate(snap_items):
        d_it = draft_items[idx_m] if idx_m < len(draft_items) else s_it
        src_val = clean_cell_str(s_it.get("Source", "")) or "Agreement"
        ic_val = clean_cell_str(s_it.get("Item_Code", "")) or "—"
        desc_val = clean_cell_str(s_it.get("Description", "")) or "—"
        unit_val = clean_cell_str(s_it.get("Unit", "")) or "—"
        rt_val = clean_cell_str(s_it.get("Rate_Type", "")) or "—"

        orig_q = round(clean_float(s_it.get("W.O Qty", 0.0), 0.0), 2)
        eff_q = round(max(0.0, clean_float(d_it.get("W.O Qty", orig_q), orig_q)), 2)
        u_price = round(clean_float(s_it.get("Unit_Price", 0.0), 0.0), 2)
        tot_p = round(eff_q * u_price, 2)
        grand_total += tot_p

        is_mod = abs(eff_q - orig_q) >= 0.005
        if is_mod:
            mod_count += 1

        src_badge = (
            '<span class="mgr-badge mgr-badge-cp">Cost Plus</span>'
            if src_val.lower() == "cost plus"
            else '<span class="mgr-badge mgr-badge-agr">Agreement</span>'
        )
        mod_cls = " mgr-qty-modified" if is_mod else ""
        rows_html.append(
            "<tr>"
            f'<td class="sel-compact">{src_badge}</td>'
            f'<td class="sel-compact" dir="auto">{html.escape(ic_val)}</td>'
            f'<td class="sel-desc" dir="auto">{html.escape(desc_val).replace(chr(10), "<br/>")}</td>'
            f'<td class="sel-compact" dir="auto">{html.escape(unit_val)}</td>'
            f'<td class="sel-compact" dir="auto">{html.escape(rt_val)}</td>'
            f'<td class="mgr-qty-td">'
            f'<input type="number" class="mgr-qty-input{mod_cls}" value="{eff_q:.2f}" '
            f'data-idx="{idx_m}" data-orig-qty="{orig_q:.2f}" data-unit-price="{u_price:.2f}" '
            f'min="0" step="0.01" aria-label="Required Quantity row {idx_m + 1}" title="Edit Quantity directly" />'
            f'</td>'
            f'<td class="sel-num">{u_price:,.2f}</td>'
            f'<td class="sel-num mgr-tot-cell">{tot_p:,.2f}</td>'
            f'<td class="mgr-del-td">'
            f'<button type="button" class="mgr-del-btn" data-idx="{idx_m}" '
            f'aria-label="Delete row {idx_m + 1}" title="حذف البند من أمر الشغل">✕</button>'
            f'</td>'
            "</tr>"
        )

    if not rows_html:
        rows_html.append(
            '<tr><td colspan="9" class="mgr-empty-td" dir="auto">'
            'لا توجد بنود في أمر الشغل حالياً — استخدم أزرار <strong>Add Agreement Items</strong> أو <strong>Add Cost Plus Items</strong> أعلاه لإضافة بنود.'
            '</td></tr>'
        )

    grand_total = round(grand_total, 2)
    save_disabled = "" if mod_count > 0 else " disabled"
    mod_badge_txt = f" ({mod_count} modified — unsaved)" if mod_count > 0 else ""
    wo_no_esc = html.escape(str(wo_no or ""))

    return f"""<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
<meta charset="utf-8" />
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  html, body {{
    background: #FFFFFF;
    font-family: "Segoe UI", Tahoma, Arial, sans-serif;
    color: #111827;
    direction: ltr;
    overflow: hidden;
  }}
  #mgr-edit-root {{
    width: 100%;
    padding: 2px 0;
    background: #FFFFFF;
  }}
  .mgr-edit-note {{
    padding: 8px 12px;
    margin-bottom: 8px;
    border-radius: 8px;
    background: #F9FAFB;
    border: 1px solid #D1D5DB;
    color: #111827;
    font-size: 0.82rem;
    font-weight: 700;
    line-height: 1.45;
  }}
  .mgr-tbl-wrap {{
    width: 100%;
    overflow-x: auto;
    border-radius: 10px;
    border: 1px solid #D1D5DB;
    background: #FFFFFF;
  }}
  table.mgr-tbl {{
    width: 100%;
    border-collapse: collapse;
    font-size: 0.84rem;
    color: #111827;
    background: #FFFFFF;
  }}
  table.mgr-tbl thead th {{
    background: #F3F4F6;
    color: #111827;
    font-weight: 800;
    font-size: 0.80rem;
    padding: 8px 9px;
    border-bottom: 1.5px solid #D1D5DB;
    text-align: center;
    white-space: normal;
    line-height: 1.25;
  }}
  table.mgr-tbl thead th.mgr-th-qty {{
    background: #F3F4F6;
    color: #111827;
    border-bottom: 1.5px solid #D1D5DB;
  }}
  table.mgr-tbl thead th.mgr-th-del {{
    background: #F3F4F6;
    color: #111827;
    border-bottom: 1.5px solid #D1D5DB;
    width: 48px;
    min-width: 48px;
    text-align: center;
  }}
  td.mgr-del-td {{
    text-align: center;
    vertical-align: middle !important;
    padding: 5px 4px !important;
    width: 48px;
  }}
  .mgr-del-btn {{
    width: 30px;
    height: 30px;
    border-radius: 7px;
    border: 1.5px solid #fca5a5;
    background: linear-gradient(135deg, #dc2626 0%, #991b1b 100%);
    color: #ffffff;
    font-family: inherit;
    font-size: 0.90rem;
    font-weight: 900;
    line-height: 1;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    box-shadow: 0 2px 8px rgba(220, 38, 38, 0.38);
    transition: transform 0.12s ease, filter 0.12s ease, box-shadow 0.12s ease;
  }}
  .mgr-del-btn:hover {{
    filter: brightness(1.14);
    transform: scale(1.06);
    box-shadow: 0 4px 12px rgba(239, 68, 68, 0.55);
  }}
  .mgr-del-btn:active {{
    transform: scale(0.95);
  }}
  td.mgr-empty-td {{
    text-align: center;
    padding: 18px 12px !important;
    color: #111827;
    font-weight: 800;
    font-size: 0.88rem;
  }}
  table.mgr-tbl tbody tr td {{
    padding: 7px 9px;
    border-bottom: 1px solid #D1D5DB;
    vertical-align: top;
    line-height: 1.45;
    color: #111827;
  }}
  table.mgr-tbl tbody tr:nth-child(even) {{
    background: #F9FAFB;
  }}
  table.mgr-tbl tbody tr:hover {{
    background: #F3F4F6;
  }}
  td.sel-compact {{
    text-align: center;
    white-space: nowrap;
  }}
  td.sel-desc {{
    white-space: normal;
    word-break: break-word;
    overflow-wrap: anywhere;
    text-align: start;
    min-width: 240px;
    max-width: 460px;
  }}
  td.sel-num {{
    text-align: right;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
    font-weight: 700;
  }}
  td.mgr-tot-cell {{
    color: #065F46;
    font-weight: 900;
  }}
  td.mgr-qty-td {{
    background: #FFFFFF !important;
    text-align: center;
    padding: 5px 6px !important;
    min-width: 105px;
  }}
  .mgr-qty-input {{
    width: 96px;
    padding: 5px 6px;
    border-radius: 7px;
    border: 1px solid #9CA3AF;
    background: #E5E7EB;
    color: #000000;
    font-family: inherit;
    font-size: 0.84rem;
    font-weight: 800;
    text-align: center;
    outline: none;
    transition: all 0.14s ease;
  }}
  .mgr-qty-input::placeholder {{
    color: #4B5563;
    opacity: 1;
  }}
  .mgr-qty-input:focus {{
    background: #DCE1E7;
    border-color: #374151;
    box-shadow: 0 0 0 2px rgba(55, 65, 81, 0.22);
  }}
  .mgr-qty-input:disabled,
  .mgr-qty-input[readonly] {{
    background: #D1D5DB;
    color: #374151;
    border-color: #9CA3AF;
  }}
  .mgr-qty-input.mgr-qty-modified {{
    border-color: #16A34A;
    background: #DCFCE7;
    color: #14532D;
    box-shadow: 0 0 0 2px rgba(22, 163, 74, 0.24);
  }}
  .mgr-badge {{
    display: inline-block;
    padding: 2px 7px;
    border-radius: 6px;
    font-size: 0.74rem;
    font-weight: 800;
  }}
  .mgr-badge-agr {{
    background: #EFF6FF;
    border: 1px solid #93C5FD;
    color: #1E3A8A;
  }}
  .mgr-badge-cp {{
    background: #ECFDF5;
    border: 1px solid #6EE7B7;
    color: #065F46;
  }}
  .mgr-totals-bar {{
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    padding: 8px 13px;
    margin-top: 8px;
    border-radius: 8px;
    background: #F9FAFB;
    border: 1px solid #D1D5DB;
    color: #111827;
    font-size: 0.86rem;
    font-weight: 800;
  }}
  .mgr-actions-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    margin-top: 8px;
  }}
  .mgr-btn-save {{
    flex: 1.4;
    min-width: 220px;
    min-height: 40px;
    padding: 8px 14px;
    border-radius: 9px;
    border: 1.5px solid #86efac;
    background: linear-gradient(135deg, #16a34a 0%, #15803d 100%);
    color: #ffffff;
    font-family: inherit;
    font-size: 0.88rem;
    font-weight: 900;
    cursor: pointer;
    box-shadow: 0 4px 14px rgba(22, 163, 74, 0.35);
    transition: all 0.14s ease;
  }}
  .mgr-btn-save:hover:not(:disabled) {{
    filter: brightness(1.10);
    transform: translateY(-1px);
  }}
  .mgr-btn-save:disabled {{
    opacity: 0.45;
    cursor: not-allowed;
    filter: grayscale(0.35);
  }}
  .mgr-btn-cancel {{
    flex: 1.0;
    min-width: 170px;
    min-height: 40px;
    padding: 8px 14px;
    border-radius: 9px;
    border: 1.5px solid rgba(148, 163, 184, 0.65);
    background: rgba(30, 41, 59, 0.92);
    color: #f1f5f9;
    font-family: inherit;
    font-size: 0.86rem;
    font-weight: 800;
    cursor: pointer;
    transition: all 0.14s ease;
  }}
  .mgr-btn-cancel:hover:not(:disabled) {{
    background: rgba(51, 65, 85, 0.96);
    border-color: #cbd5e1;
    color: #ffffff;
  }}
</style>
</head>
<body>
<div id="mgr-edit-root" data-ver="{editor_ver}">
  <div class="mgr-edit-note" dir="auto">
    ✏️ <strong>Manager Edit Mode — {wo_no_esc}:</strong>
    Edit <strong>Required Quantity</strong> directly in the highlighted amber cells below (all other columns are read-only; <strong>Total Price</strong> recalculates automatically). Press <strong>Enter</strong> or click outside the cell to confirm via the centered pop-up.
    &nbsp;|&nbsp; <span dir="rtl">وضع تعديل الكميات: الخانة المظللة باللون الذهبي قابلة للتعديل، وعند الانتهاء من تعديل الرقم ستظهر نافذة التأكيد في منتصف الشاشة.</span>
  </div>

  <div class="mgr-tbl-wrap">
    <table class="mgr-tbl">
      <thead>
        <tr>
          <th>Source</th>
          <th>Item Code</th>
          <th>Description</th>
          <th>Unit</th>
          <th>Rate Type</th>
          <th class="mgr-th-qty">✏️ Required Quantity</th>
          <th>Unit Price</th>
          <th>Total Price</th>
          <th class="mgr-th-del" title="حذف البند">✕</th>
        </tr>
      </thead>
      <tbody>
        {"".join(rows_html)}
      </tbody>
    </table>
  </div>

  <div class="mgr-totals-bar">
    <span>Staged Items: {len(snap_items)}<span id="mgr-mod-badge" style="color:#fde68a;">{mod_badge_txt}</span></span>
    <span style="color:#4ade80;">Recalculated Grand Total: <span id="mgr-grand-val">{grand_total:,.2f}</span> EGP</span>
  </div>
</div>

<script>
(function() {{
  const root = document.getElementById('mgr-edit-root');
  function updateHeight() {{
    try {{
      if (!root || !window.frameElement) return;
      const h = Math.ceil(root.getBoundingClientRect().height || root.scrollHeight || 0) + 4;
      if (h < 80) return;
      window.frameElement.style.height = h + 'px';
      window.frameElement.style.minHeight = h + 'px';
      window.frameElement.style.maxHeight = h + 'px';
      window.frameElement.setAttribute('height', String(h));
      let p = window.frameElement.parentElement;
      let d = 0;
      while (p && d < 5) {{
        const tid = (p.getAttribute && p.getAttribute('data-testid')) || '';
        if (tid === 'stVerticalBlock' || tid === 'stExpanderDetails' || tid === 'stColumn' || p.tagName === 'DETAILS' || p.tagName === 'SECTION') break;
        p.style.height = h + 'px';
        p.style.minHeight = h + 'px';
        p.style.maxHeight = h + 'px';
        p = p.parentElement;
        d++;
      }}
    }} catch (e) {{}}
  }}
  if (typeof ResizeObserver !== 'undefined' && root) {{
    new ResizeObserver(updateHeight).observe(root);
  }}

  function getParentScroller() {{
    try {{
      const pWin = window.parent || window;
      const pDoc = (pWin && pWin.document) ? pWin.document : document;
      const sc = pDoc.querySelector('section[data-testid="stMain"]')
        || pDoc.querySelector('[data-testid="stAppViewContainer"]')
        || pDoc.scrollingElement
        || pDoc.documentElement;
      return {{ pWin, pDoc, sc }};
    }} catch (e) {{
      return null;
    }}
  }}

  function saveParentScrollTop() {{
    const info = getParentScroller();
    if (!info) return;
    try {{
      const pWin = info.pWin;
      const pDoc = info.pDoc;
      const sc = info.sc;
      if (pDoc.querySelector('div[data-testid="stDialog"]')) return;
      const top = (sc && sc !== pDoc.documentElement && sc !== pDoc.body)
        ? sc.scrollTop
        : (pWin.scrollY || pDoc.documentElement.scrollTop || 0);
      pWin.__agrMgrEditScrollTop = top;
    }} catch (e) {{}}
  }}

  (function bindScrollTracker() {{
    const info = getParentScroller();
    if (!info) return;
    try {{
      const pWin = info.pWin;
      const pDoc = info.pDoc;
      const sc = info.sc;
      const target = (sc && sc !== pDoc.documentElement && sc !== pDoc.body) ? sc : pWin;
      if (target && !target.__agrMgrScrollTracked) {{
        target.__agrMgrScrollTracked = true;
        target.addEventListener('scroll', function() {{
          try {{
            if (pDoc.querySelector('div[data-testid="stDialog"]')) return;
            const curTop = (sc && sc !== pDoc.documentElement && sc !== pDoc.body)
              ? sc.scrollTop
              : (pWin.scrollY || pDoc.documentElement.scrollTop || 0);
            pWin.__agrMgrEditScrollTop = curTop;
          }} catch (e) {{}}
        }}, {{ passive: true }});
      }}
      saveParentScrollTop();
    }} catch (e) {{}}
  }})();

  function dispatchPayload(payload) {{
    saveParentScrollTop();
    try {{
      if (window.parent && window.parent.document) {{
        const input = window.parent.document.querySelector('input[aria-label="agr_cart_sync_payload"]');
        if (input) {{
          const proto = (window.parent.HTMLInputElement || window.HTMLInputElement).prototype;
          const desc = Object.getOwnPropertyDescriptor(proto, 'value');
          const jsonStr = JSON.stringify(payload);
          if (desc && desc.set) desc.set.call(input, jsonStr);
          else input.value = jsonStr;
          if (input._valueTracker) input._valueTracker.setValue('');
          input.dispatchEvent(new Event('input', {{ bubbles: true }}));
          input.dispatchEvent(new Event('change', {{ bubbles: true }}));
          input.dispatchEvent(new KeyboardEvent('keydown', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
          input.dispatchEvent(new KeyboardEvent('keyup', {{ bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }}));
          input.dispatchEvent(new Event('blur', {{ bubbles: true }}));
        }}
      }}
    }} catch (err) {{}}
  }}

  function fmtNum(v) {{
    return (Number.isFinite(v) ? v : 0).toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
  }}

  function collectEdits() {{
    const edits = {{}};
    document.querySelectorAll('.mgr-qty-input').forEach(inp => {{
      const idx = inp.getAttribute('data-idx');
      let q = parseFloat(inp.value);
      if (!Number.isFinite(q) || q < 0) q = 0;
      edits[idx] = Math.round(q * 100) / 100;
    }});
    return edits;
  }}

  function recalc() {{
    let grand = 0;
    let modCnt = 0;
    document.querySelectorAll('.mgr-qty-input').forEach(inp => {{
      const origQ = parseFloat(inp.getAttribute('data-orig-qty') || '0') || 0;
      const uPrice = parseFloat(inp.getAttribute('data-unit-price') || '0') || 0;
      let curQ = parseFloat(inp.value);
      if (!Number.isFinite(curQ) || curQ < 0) curQ = 0;
      curQ = Math.round(curQ * 100) / 100;
      const tot = Math.round(curQ * uPrice * 100) / 100;
      grand += tot;
      const tr = inp.closest('tr');
      if (tr) {{
        const tc = tr.querySelector('.mgr-tot-cell');
        if (tc) tc.textContent = fmtNum(tot);
      }}
      if (Math.abs(curQ - origQ) >= 0.005) {{
        inp.classList.add('mgr-qty-modified');
        modCnt++;
      }} else {{
        inp.classList.remove('mgr-qty-modified');
      }}
    }});
    grand = Math.round(grand * 100) / 100;
    const gEl = document.getElementById('mgr-grand-val');
    if (gEl) gEl.textContent = fmtNum(grand);
    const bEl = document.getElementById('mgr-mod-badge');
    if (bEl) bEl.textContent = modCnt > 0 ? (' (' + modCnt + ' modified — unsaved)') : '';
    updateHeight();
    return modCnt;
  }}

  document.querySelectorAll('.mgr-qty-input').forEach(inp => {{
    inp.addEventListener('input', recalc);
    inp.addEventListener('change', function() {{
      let q = parseFloat(inp.value);
      if (!Number.isFinite(q) || q < 0) q = 0;
      inp.value = (Math.round(q * 100) / 100).toFixed(2);
      const modCnt = recalc();
      if (modCnt > 0) {{
        dispatchPayload({{
          ts: Date.now(),
          action: 'open_mgr_qty_confirm_popup',
          edits: collectEdits(),
        }});
      }} else {{
        dispatchPayload({{
          ts: Date.now(),
          action: 'update_mgr_qty_draft',
          edits: collectEdits(),
        }});
      }}
    }});
  }});

  document.querySelectorAll('.mgr-del-btn').forEach(btn => {{
    btn.addEventListener('click', function(ev) {{
      ev.preventDefault();
      ev.stopPropagation();
      const idxVal = parseInt(btn.getAttribute('data-idx') || '-1', 10);
      if (Number.isInteger(idxVal) && idxVal >= 0) {{
        dispatchPayload({{
          ts: Date.now(),
          action: 'request_delete_mgr_item',
          idx: idxVal,
        }});
      }}
    }});
  }});

  window.addEventListener('load', updateHeight);
  window.addEventListener('resize', updateHeight);
  setTimeout(updateHeight, 60);
  setTimeout(updateHeight, 220);
}})();
</script>
</body>
</html>"""


def _handle_woi_row_remove(btn_key: str) -> None:
    """Handle per-row Remove button clicks from `st.data_editor` ButtonColumn (triggers RULE_02 modal)."""
    click_info = st.session_state.get(btn_key)
    if not isinstance(click_info, dict) or "row" not in click_info:
        return
    try:
        row_idx = int(click_info["row"])
    except (TypeError, ValueError):
        return
    snap = st.session_state.get("wo_items_snapshot") or []
    if not (0 <= row_idx < len(snap)):
        return
    row_meta = snap[row_idx]
    if str(row_meta.get("_source", "")) == "Cost Plus":
        cp_idx = int(row_meta.get("_cp_idx") or 0)
        if cp_idx >= 1:
            _request_delete_cost_plus(cp_idx)
    else:
        rk = str(row_meta.get("_rk") or "").strip()
        if rk:
            st.session_state["pending_delete_agr_rk"] = rk
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["pending_delete_action"] = None
            st.session_state["play_delete_cost_plus_beep"] = True


# ═════════════════════════════════════════════════════════════════════════════
# Cost Plus Row Delete Helpers & Red Centered Confirmation Dialog
# ═════════════════════════════════════════════════════════════════════════════

def _request_delete_cost_plus(row_idx: int) -> None:
    """Queue a Cost Plus item row for deletion confirmation and trigger the warning beep."""
    st.session_state["pending_delete_cost_plus_idx"] = int(row_idx)
    st.session_state["pending_delete_agr_rk"] = None
    st.session_state["play_delete_cost_plus_beep"] = True


def _dismiss_delete_cost_plus_modal() -> None:
    """Cancel and close the item deletion confirmation modal."""
    st.session_state["pending_delete_cost_plus_idx"] = None
    st.session_state["pending_delete_agr_rk"] = None
    st.session_state["pending_delete_mgr_item_idx"] = None
    st.session_state["pending_delete_action"] = None
    st.session_state["play_delete_cost_plus_beep"] = False


def _execute_delete_cost_plus_row(del_idx: int) -> None:
    """
    Remove Cost Plus row `del_idx` (1-based), shift subsequent rows down without
    losing any entered values, and decrement `agr_cost_plus_count` (or `cp_dlg_count` in Manager Edit Mode) by 1.
    Must run before Cost Plus widgets are instantiated in the current rerun.
    """
    is_mgr_cp = str(st.session_state.get("cp_popup_target_mode") or "create") == "manage_edit"
    list_key = "mgr_cp_popup_items" if is_mgr_cp else "agr_cost_plus_items"
    saved_items = [
        dict(it) for it in (st.session_state.get(list_key) or [])
        if isinstance(it, dict)
    ]
    cur_count = max(
        int(st.session_state.get("cp_dlg_count" if is_mgr_cp else "agr_cost_plus_count", 0)),
        len(saved_items),
    )
    if cur_count <= 0 or del_idx < 1 or del_idx > cur_count:
        return

    # Update canonical list and re-index 1..N
    if saved_items:
        new_items: List[Dict[str, Any]] = []
        for idx_i, item in enumerate(saved_items, start=1):
            item_num = int(item.get("index", idx_i) or idx_i)
            if item_num == del_idx:
                continue
            cp_copy = dict(item)
            cp_copy["index"] = len(new_items) + 1
            new_items.append(cp_copy)
        st.session_state[list_key] = new_items

    field_prefixes = (
        ("cp_dlg_desc_", "cp_dlg_unit_", "cp_dlg_qty_", "cp_dlg_rate_")
        if is_mgr_cp
        else (
            "agr_cp_desc_",
            "cost_plus_unit_",
            "agr_cp_qty_",
            "agr_cp_rate_",
            "cp_dlg_desc_",
            "cp_dlg_unit_",
            "cp_dlg_qty_",
            "cp_dlg_rate_",
        )
    )
    for j in range(del_idx, cur_count):
        for prefix in field_prefixes:
            src_key = f"{prefix}{j + 1}"
            dst_key = f"{prefix}{j}"
            if src_key in st.session_state:
                st.session_state[dst_key] = st.session_state[src_key]
            else:
                st.session_state.pop(dst_key, None)

    for prefix in field_prefixes:
        st.session_state.pop(f"{prefix}{cur_count}", None)

    new_count = max(0, cur_count - 1)
    if not is_mgr_cp:
        st.session_state["agr_cost_plus_count"] = new_count
    st.session_state["cp_dlg_count"] = new_count
    st.session_state["_cp_dlg_force_rehydrate"] = True
    st.session_state["_agr_suppress_cp_add_toast_once"] = True


@st.dialog(
    "⚠️ تأكيد الحذف",
    width="small",
    dismissible=False,
    on_dismiss=_dismiss_delete_cost_plus_modal,
)
def _show_delete_cost_plus_dialog() -> None:
    """RULE_02: Centered red blocking confirmation modal for deleting items, clearing selections, or removing uploaded Excel."""
    del_idx = st.session_state.get("pending_delete_cost_plus_idx")
    del_rk = st.session_state.get("pending_delete_agr_rk")
    del_mgr_idx = st.session_state.get("pending_delete_mgr_item_idx")
    del_action = str(st.session_state.get("pending_delete_action") or "").strip()
    if del_idx is None and not del_rk and del_mgr_idx is None and not del_action:
        return

    item_display_name = "العنصر المحدد"
    if del_mgr_idx is not None:
        _mgr_snap = st.session_state.get("manager_qty_snapshot") or []
        _m_idx = int(del_mgr_idx)
        if isinstance(_mgr_snap, list) and 0 <= _m_idx < len(_mgr_snap):
            _m_it = _mgr_snap[_m_idx] if isinstance(_mgr_snap[_m_idx], dict) else {}
            _m_ic = clean_cell_str(_m_it.get("Item_Code", ""))
            _m_ds = clean_cell_str(_m_it.get("Description", ""))
            item_display_name = (
                f"{_m_ic} — {_m_ds[:60]}"
                if (_m_ic and _m_ds)
                else (_m_ds[:60] or _m_ic or f"البند #{_m_idx + 1}")
            )
    elif del_idx is not None:
        cp_desc = str(
            st.session_state.get(f"cp_dlg_desc_{int(del_idx)}")
            or st.session_state.get(f"agr_cp_desc_{int(del_idx)}")
            or ""
        ).strip()
        if not cp_desc:
            _cp_src_list = (
                st.session_state.get("mgr_cp_popup_items")
                if str(st.session_state.get("cp_popup_target_mode") or "create") == "manage_edit"
                else st.session_state.get("agr_cost_plus_items")
            )
            for _cp_it in (_cp_src_list or []):
                if isinstance(_cp_it, dict) and int(_cp_it.get("index", 0) or 0) == int(del_idx):
                    cp_desc = str(_cp_it.get("Description") or "").strip()
                    break
        item_display_name = f"بند Cost Plus #{int(del_idx)}" + (f" — {cp_desc[:60]}" if cp_desc else "")
    elif del_rk:
        cart_entry = st.session_state.get("agr_cart", {}).get(str(del_rk), {})
        ic = clean_cell_str(cart_entry.get("Item_Code", "")) if isinstance(cart_entry, dict) else ""
        ds = clean_cell_str(cart_entry.get("Description", "")) if isinstance(cart_entry, dict) else ""
        item_display_name = (f"{ic} — {ds[:60]}" if (ic and ds) else (ds[:60] or ic or str(del_rk)))
    elif del_action == "clear_all_selection":
        item_display_name = "جميع البنود المختارة (Agreement + Cost Plus)"
    elif del_action == "remove_uploaded_file":
        _meta = load_upload_meta() or {}
        _fn = str(_meta.get("filename") or "ملف الإكسل المرفوع")
        item_display_name = f"ملف الإكسل: {_fn}"

    st.markdown(
        f"""
        <div class="cp-del-dialog-marker" style="display:none;"></div>
        <div dir="rtl" style="text-align:center; padding:8px 6px 18px 6px; color:#ffffff;">
            <div style="font-size:1.15rem; font-weight:900; line-height:1.7;
                text-shadow:0 1px 3px rgba(0,0,0,0.35);">
                هل أنت متأكد من حذف العنصر التالي؟
            </div>
            <div dir="auto" style="display:inline-block; margin-top:8px; padding:6px 14px;
                border-radius:8px; background:rgba(0,0,0,0.28); border:1px solid rgba(255,255,255,0.45);
                font-size:0.98rem; font-weight:800; color:#ffffff; max-width:100%; word-break:break-word;">
                {html.escape(item_display_name)}
            </div>
            <div style="font-size:0.86rem; font-weight:700; color:#fee2e2; margin-top:10px;">
                ⚠️ تحذير: لا يمكن التراجع عن الحذف بعد التأكيد.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_cancel, c_ok = st.columns(2, gap="medium")
    with c_cancel:
        if st.button("إلغاء", key="cp_del_cancel_btn", **_BTN_STRETCH_KWARGS):
            if del_mgr_idx is not None:
                st.session_state["_agr_pin_wo_mgr_scroll"] = True
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["pending_delete_agr_rk"] = None
            st.session_state["pending_delete_mgr_item_idx"] = None
            st.session_state["pending_delete_action"] = None
            st.session_state["play_delete_cost_plus_beep"] = False
            st.rerun()
    with c_ok:
        if st.button("تأكيد الحذف", key="cp_del_confirm_btn", **_BTN_STRETCH_KWARGS):
            if del_mgr_idx is not None:
                _mgr_wo_id = str(st.session_state.get("manager_edit_wo_id") or "").strip()
                ok_del, _ = _delete_item_from_manager_wo(_mgr_wo_id, int(del_mgr_idx))
                if ok_del:
                    show_success_banner(f"تم حذف البند ({item_display_name}) بنجاح", scope="screen")
                st.session_state["_agr_pin_wo_mgr_scroll"] = True
            elif del_idx is not None:
                st.session_state["_agr_commit_delete_cost_plus_idx"] = int(del_idx)
                show_success_banner(f"تم حذف {item_display_name} بنجاح", scope="screen")
            elif del_rk:
                cart_cur = dict(st.session_state.get("agr_cart", {}))
                draft_cur = dict(st.session_state.get("agr_draft", {}))
                cart_cur.pop(str(del_rk), None)
                draft_cur.pop(str(del_rk), None)
                st.session_state["agr_cart"] = cart_cur
                st.session_state["agr_draft"] = draft_cur
                st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
                show_success_banner(f"تم حذف البند ({item_display_name}) بنجاح", scope="screen")
            elif del_action == "clear_all_selection":
                st.session_state["agr_cart"] = {}
                st.session_state["agr_draft"] = {}
                _execute_clear_all_cost_plus()
                st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
                show_success_banner("تم مسح جميع البنود المختارة بنجاح", scope="screen")
            elif del_action == "remove_uploaded_file":
                st.session_state["agr_uploader_had_file"] = False
                st.session_state["agr_last_processed_upload_token"] = None
                st.session_state["agr_df"] = pd.DataFrame()
                st.session_state["agr_sheet_name"] = ""
                st.session_state["agr_has_uploaded"] = False
                st.session_state["agr_last_file_sig"] = None
                st.session_state["agr_cart"] = {}
                st.session_state["agr_draft"] = {}
                st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
                st.session_state["agr_sync_status"] = (
                    "⚠️ No uploaded Agreement Excel file — please upload a valid Excel file (.xlsx) below."
                )
                try:
                    if os.path.exists(UPLOAD_META_PATH):
                        os.remove(UPLOAD_META_PATH)
                except Exception:
                    pass
                show_success_banner("تم إزالة ملف الإكسل المرفوع بنجاح", scope="screen")
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["pending_delete_agr_rk"] = None
            st.session_state["pending_delete_mgr_item_idx"] = None
            st.session_state["pending_delete_action"] = None
            st.session_state["play_delete_cost_plus_beep"] = False
            st.rerun()


# ═════════════════════════════════════════════════════════════════════════════
# Saved Work Orders Manager — Delete Confirmation & Preview Modals
# ═════════════════════════════════════════════════════════════════════════════

_WO_NONE_OPTION = "لم يتم اختيار Work Order"
_WO_DISPLAY_COLS = [
    "Source", "Item_Code", "Description", "Unit",
    "Rate_Type", "W.O Qty", "Unit_Price", "Total_Price",
]


def _dismiss_delete_wo_modal() -> None:
    """Cancel and close the Saved Work Order deletion confirmation modal."""
    st.session_state["agr_wo_mgr_pending_del_rec"] = None
    st.session_state["play_delete_wo_beep"] = False


@st.dialog(
    "⚠️ تأكيد حذف الـ Work Order",
    width="small",
    dismissible=True,
    on_dismiss=_dismiss_delete_wo_modal,
)
def _show_delete_wo_dialog() -> None:
    """Centered red warning modal asking the user to confirm permanently deleting a saved Work Order."""
    del_rec = st.session_state.get("agr_wo_mgr_pending_del_rec")
    if not isinstance(del_rec, dict) or not del_rec.get("id"):
        return

    sel_id = str(del_rec.get("id") or "")
    sel_no = str(del_rec.get("wo_number") or "WorkOrder")
    sel_site = str(del_rec.get("project_site") or "").strip()
    site_line = (
        f'<div dir="auto" style="font-size:0.94rem; font-weight:700; color:#fef2f2; opacity:0.95; margin-top:4px;">'
        f'الموقع: {html.escape(sel_site)}</div>'
        if sel_site
        else ""
    )

    st.markdown(
        f"""
        <style>
        /* Force Vivid Red Background on Delete Work Order Confirmation Dialog */
        [data-testid="stDialog"]:has(.wo-del-dialog-marker) [role="dialog"],
        [role="dialog"]:has(.wo-del-dialog-marker),
        [data-testid="stDialog"]:has(.wo-del-dialog-marker) > div:has([role="dialog"]) {{
            background: linear-gradient(145deg, #dc3545 0%, #b91c1c 100%) !important;
            background-color: #dc2626 !important;
            border: 2.5px solid #fca5a5 !important;
            border-radius: 16px !important;
            box-shadow: 0 24px 64px rgba(220, 53, 69, 0.58), 0 0 0 1px rgba(254, 202, 202, 0.30) !important;
            color: #ffffff !important;
        }}
        [data-testid="stDialog"]:has(.wo-del-dialog-marker) [role="dialog"] > div,
        [role="dialog"]:has(.wo-del-dialog-marker) > div {{
            background: transparent !important;
        }}
        [role="dialog"]:has(.wo-del-dialog-marker) [slot="title"],
        [role="dialog"]:has(.wo-del-dialog-marker) [slot="title"] *,
        [role="dialog"]:has(.wo-del-dialog-marker) h1,
        [role="dialog"]:has(.wo-del-dialog-marker) h2,
        [role="dialog"]:has(.wo-del-dialog-marker) h3,
        [role="dialog"]:has(.wo-del-dialog-marker) [data-testid="stDialogHeader"],
        [role="dialog"]:has(.wo-del-dialog-marker) header {{
            color: #ffffff !important;
            font-weight: 900 !important;
            background: transparent !important;
        }}
        [role="dialog"]:has(.wo-del-dialog-marker) button[aria-label="Close"] {{
            color: #ffffff !important;
        }}
        [role="dialog"]:has(.wo-del-dialog-marker) button[aria-label="Close"] svg {{
            fill: #ffffff !important;
            color: #ffffff !important;
        }}
        /* Hide any lingering hover tooltips whenever a dialog is open */
        div[data-baseweb="tooltip"],
        [data-testid="stTooltipContent"] {{
            display: none !important;
            visibility: hidden !important;
            opacity: 0 !important;
            pointer-events: none !important;
        }}
        </style>
        <div class="wo-del-dialog-marker" style="display:none;"></div>
        <div dir="auto" style="text-align:center; padding:8px 6px 18px 6px; color:#ffffff;">
            <div style="font-size:1.18rem; font-weight:900; line-height:1.7;
                text-shadow:0 1px 3px rgba(0,0,0,0.35);">
                هل أنت متأكد من حذف أمر العمل نهائياً؟
            </div>
            <div dir="ltr" style="display:inline-block; margin-top:8px; padding:5px 14px;
                border-radius:8px; background:rgba(0,0,0,0.28); border:1px solid rgba(255,255,255,0.45);
                font-size:1.02rem; font-weight:900; color:#ffffff;">
                {html.escape(sel_no)}
            </div>
            {site_line}
            <div style="font-size:0.86rem; font-weight:700; color:#fee2e2; margin-top:10px;">
                ⚠️ تحذير: لا يمكن التراجع عن الحذف بعد التأكيد.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_cancel, c_confirm = st.columns(2, gap="medium")
    with c_cancel:
        if st.button("إلغاء", key="wo_del_cancel_btn", **_BTN_STRETCH_KWARGS):
            st.session_state["agr_wo_mgr_pending_del_rec"] = None
            st.session_state["play_delete_wo_beep"] = False
            st.rerun()
    with c_confirm:
        if st.button("تأكيد الحذف", key="wo_del_confirm_btn", **_BTN_STRETCH_KWARGS):
            cur_hist = get_wo_history()
            new_hist = [h for h in cur_hist if str(h.get("id", "")) != sel_id]
            persist_wo_history(new_hist)
            if str(st.session_state.get("agr_wo_editing_id") or "") == sel_id:
                st.session_state["agr_wo_editing_id"] = ""
                st.session_state["agr_wo_editing_number"] = ""
                st.session_state["wo_edit_mode"] = False
                st.session_state["editing_wo_original_key"] = None
            if str(st.session_state.get("opened_wo_key") or "") == sel_id:
                st.session_state["opened_wo_key"] = None
            if isinstance(st.session_state.get("agr_last_wo"), dict) and str(st.session_state["agr_last_wo"].get("id", "")) == sel_id:
                st.session_state["agr_last_wo"] = None
            st.session_state["agr_wo_mgr_pending_del_rec"] = None
            st.session_state["play_delete_wo_beep"] = False
            st.session_state["_agr_reset_wo_mgr_select"] = True
            _del_ok_msg = f"تم حذف أمر العمل '{sel_no}' بنجاح"
            st.session_state["agr_wo_mgr_notice"] = f"✅ {_del_ok_msg}"
            show_success_banner(_del_ok_msg, scope="screen")
            st.rerun()


def _dismiss_copy_wo_modal() -> None:
    """Close the Copy Work Order popup dialog cleanly."""
    st.session_state["agr_wo_copy_panel_open"] = False


@st.dialog(
    "📋 نسخ أمر شغل (Copy Work Order)",
    width="medium",
    dismissible=True,
    on_dismiss=_dismiss_copy_wo_modal,
)
def _show_copy_wo_dialog() -> None:
    """Centered popup dialog for copying a saved Work Order with default S + 1 and Rule_03/Rule_01."""
    if not st.session_state.get("agr_wo_copy_panel_open", False):
        return
    history = get_wo_history()
    if not history:
        st.session_state["agr_wo_copy_panel_open"] = False
        st.info("ℹ️ لا توجد أوامر شغل محفوظة للنسخ منها حالياً.")
        return

    rev_history = list(reversed(history))
    copy_src_options: List[str] = []
    wo_by_label: Dict[str, Dict[str, Any]] = {}
    for _idx_r, _rec_r in enumerate(rev_history):
        _wno = str(_rec_r.get("wo_number") or f"WO-{_idx_r + 1}").strip()
        _site = str(_rec_r.get("project_site") or "—").strip() or "—"
        _dt = str(_rec_r.get("issue_date") or "—").strip() or "—"
        _loc = str(_rec_r.get("location") or "—").strip() or "—"
        _wtype_raw = str(_rec_r.get("type") or _rec_r.get("classification") or "").strip()
        _wtype = "—" if (not _wtype_raw or _wtype_raw == _WO_TYPE_NONE_OPTION) else _wtype_raw
        _gt = round(clean_float(_rec_r.get("grand_total", 0.0)), 2)
        _wdesc_raw = re.sub(r"\s+", " ", str(_rec_r.get("work_description") or "").strip())
        if _wdesc_raw:
            _lbl = f"Work Order {_wno}  |  {_site}  |  {_dt}  |  {_loc}  |  {_wtype}  |  {_gt:,.2f} EGP  -  {_wdesc_raw}"
        else:
            _lbl = f"Work Order {_wno}  |  {_site}  |  {_dt}  |  {_loc}  |  {_wtype}  |  {_gt:,.2f} EGP"
        if _lbl in wo_by_label:
            _lbl = f"{_lbl}  [{_rec_r.get('id', _idx_r)[-4:]}]"
        copy_src_options.append(_lbl)
        wo_by_label[_lbl] = _rec_r

    if st.session_state.get("agr_wo_copy_src_select") not in copy_src_options:
        _cur_mgr_lbl = str(st.session_state.get("agr_wo_mgr_select") or "")
        st.session_state["agr_wo_copy_src_select"] = (
            _cur_mgr_lbl if _cur_mgr_lbl in copy_src_options else copy_src_options[0]
        )

    st.markdown(
        '<div style="font-size:0.84rem;font-weight:600;color:#475569;margin-bottom:8px;" dir="auto">'
        'يتم توليد رقم تسلسلي تلقائي يلي آخر أمر شغل موجود، ويمكنك تعديله مع التحقق وفق Rule 3.'
        '</div>',
        unsafe_allow_html=True,
    )

    _copy_src_lbl = st.selectbox(
        "📄 اختر أمر الشغل المراد النسخ منه (Source Work Order):",
        options=copy_src_options,
        key="agr_wo_copy_src_select",
    )
    _copy_src_rec = wo_by_label.get(_copy_src_lbl) or {}
    _copy_src_no = str(_copy_src_rec.get("wo_number") or "")

    if _copy_src_lbl != str(st.session_state.get("_agr_wo_copy_last_src_lbl") or ""):
        _d0, _m0, _y0, _s0 = _compute_default_copy_wo_segments(_copy_src_no, history)
        _nv = int(st.session_state.get("agr_wo_copy_seg_ver", 0)) + 1
        st.session_state["agr_wo_copy_seg_ver"] = _nv
        st.session_state["_agr_wo_copy_last_src_lbl"] = _copy_src_lbl
        st.session_state[f"copy_wo_seg_d_v{_nv}"] = str(_d0)
        st.session_state[f"copy_wo_seg_mm_v{_nv}"] = f"{_m0:02d}"
        st.session_state[f"copy_wo_seg_yyyy_v{_nv}"] = str(_y0)
        st.session_state[f"copy_wo_seg_s_v{_nv}"] = str(_s0)
        st.rerun()

    _cp_ver = int(st.session_state.get("agr_wo_copy_seg_ver", 0))
    _cp_k_d = f"copy_wo_seg_d_v{_cp_ver}"
    _cp_k_mm = f"copy_wo_seg_mm_v{_cp_ver}"
    _cp_k_yyyy = f"copy_wo_seg_yyyy_v{_cp_ver}"
    _cp_k_s = f"copy_wo_seg_s_v{_cp_ver}"
    if _cp_k_s not in st.session_state:
        _d0, _m0, _y0, _s0 = _compute_default_copy_wo_segments(_copy_src_no, history)
        st.session_state[_cp_k_d] = str(_d0)
        st.session_state[_cp_k_mm] = f"{_m0:02d}"
        st.session_state[_cp_k_yyyy] = str(_y0)
        st.session_state[_cp_k_s] = str(_s0)

    st.markdown(
        '<div style="font-size:0.84rem;font-weight:700;color:#1e293b;margin:8px 0 4px 0;" dir="auto">'
        '🔢 رقم أمر الشغل الجديد (New W.O. No. — D-MM-YYYY-S):'
        '</div>',
        unsafe_allow_html=True,
    )

    with st.container(key="mgr_copy_wo_seg_input_row_frame"):
        _sc_d, _sc_h1, _sc_m, _sc_h2, _sc_y, _sc_h3, _sc_s = st.columns(
            [1.0, 0.25, 1.0, 0.25, 1.45, 0.25, 1.35],
            gap="small",
            vertical_alignment="center",
        )
        with _sc_d:
            _cp_d_raw = st.text_input(
                "D",
                key=_cp_k_d,
                max_chars=2,
                placeholder="D",
                label_visibility="collapsed",
            )
        with _sc_h1:
            st.markdown('<div style="text-align:center;font-weight:800;color:#64748b;">-</div>', unsafe_allow_html=True)
        with _sc_m:
            _cp_mm_raw = st.text_input(
                "MM",
                key=_cp_k_mm,
                max_chars=2,
                placeholder="MM",
                label_visibility="collapsed",
            )
        with _sc_h2:
            st.markdown('<div style="text-align:center;font-weight:800;color:#64748b;">-</div>', unsafe_allow_html=True)
        with _sc_y:
            _cp_yyyy_raw = st.text_input(
                "YYYY",
                key=_cp_k_yyyy,
                max_chars=4,
                placeholder="YYYY",
                label_visibility="collapsed",
            )
        with _sc_h3:
            st.markdown('<div style="text-align:center;font-weight:800;color:#64748b;">-</div>', unsafe_allow_html=True)
        with _sc_s:
            _cp_s_raw = st.text_input(
                "S",
                key=_cp_k_s,
                max_chars=6,
                placeholder="S",
                label_visibility="collapsed",
            )

    _cp_live_segs, _cp_live_errs = validate_wo_segment_inputs(
        _cp_d_raw, _cp_mm_raw, _cp_yyyy_raw, _cp_s_raw
    )
    if _cp_live_segs is not None and not _cp_live_errs:
        _cp_preview_no = format_wo_number_canonical(*_cp_live_segs)
        _cp_live_dup_f, _cp_live_dup_s = check_wo_number_uniqueness(
            _cp_preview_no, _cp_live_segs[3], history
        )
        if _cp_live_dup_f or _cp_live_dup_s:
            _dup_holder_lbl = _cp_live_dup_f or _cp_live_dup_s
            st.markdown(
                f'<div style="display:inline-flex;align-items:center;gap:8px;padding:5px 12px;border-radius:8px;'
                f'background:#fef2f2;border:1px solid #fecaca;color:#b91c1c;font-size:0.82rem;font-weight:700;margin:8px 0;" dir="auto">'
                f'<span>⚠️ مكرر:</span>'
                f'<span dir="ltr" style="font-family:monospace;">{html.escape(_cp_preview_no)}</span>'
                f'<span>(مستخدم في {html.escape(str(_dup_holder_lbl))})</span>'
                f'</div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                f'<div style="display:inline-flex;align-items:center;gap:8px;padding:5px 12px;border-radius:8px;'
                f'background:#f0fdf4;border:1px solid #bbf7d0;color:#15803d;font-size:0.82rem;font-weight:700;margin:8px 0;" dir="auto">'
                f'<span>✅ الرقم الجديد جاهز:</span>'
                f'<span dir="ltr" style="font-family:monospace;">{html.escape(_cp_preview_no)}</span>'
                f'</div>',
                unsafe_allow_html=True,
            )

    st.markdown('<div style="height:8px;"></div>', unsafe_allow_html=True)
    _cp_b1, _cp_b2 = st.columns([1.65, 1.0], vertical_alignment="center")
    with _cp_b1:
        if st.button(
            "📋 تأكيد النسخ (Copy Work Order)",
            key="agr_wo_copy_confirm_btn",
            type="primary",
            **_BTN_STRETCH_KWARGS,
        ):
            _sub_segs, _sub_errs = validate_wo_segment_inputs(
                _cp_d_raw, _cp_mm_raw, _cp_yyyy_raw, _cp_s_raw
            )
            if _sub_errs or _sub_segs is None:
                st.session_state["_agr_live_wo_rule03_modal"] = {
                    "title": "⚠️ تنبيه — خطأ في رقم أمر الشغل الجديد (W.O No.)",
                    "messages": list(_sub_errs or ["يرجى إدخال رقم أمر شغل صحيح بصيغة D-MM-YYYY-S."]),
                    "focus_key": _cp_k_s,
                }
                st.rerun()
            else:
                _new_wo_no = format_wo_number_canonical(*_sub_segs)
                _dup_full, _dup_s = check_wo_number_uniqueness(
                    _new_wo_no, _sub_segs[3], history
                )
                if _dup_full:
                    st.session_state["_agr_live_wo_rule03_modal"] = {
                        "title": "⚠️ تنبيه — يوجد تكرار في رقم الـ W.O",
                        "messages": [
                            f"يوجد تكرار في رقم الـ W.O — الرقم '{_new_wo_no}' مستخدم بالفعل في أمر الشغل '{_dup_full}'، يرجى تعديله بصورة صحيحة."
                        ],
                        "focus_key": _cp_k_s,
                    }
                    st.rerun()
                elif _dup_s:
                    st.session_state["_agr_live_wo_rule03_modal"] = {
                        "title": "⚠️ تنبيه — يوجد تكرار في رقم الـ W.O",
                        "messages": [
                            f"يوجد تكرار في رقم الـ W.O — التسلسل (S = {_sub_segs[3]}) مستخدم بالفعل في أمر الشغل '{_dup_s}'، يرجى تعديله بصورة صحيحة."
                        ],
                        "focus_key": _cp_k_s,
                    }
                    st.rerun()
                else:
                    _copied_raw = copy.deepcopy(_copy_src_rec)
                    _copied_raw["id"] = ""
                    _copied_raw["wo_number"] = _new_wo_no
                    _copied_raw["actual_work_order_value"] = None
                    _now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
                    _copied_raw["created_at"] = _now_ts
                    _copied_raw["updated_at"] = _now_ts
                    _copied_rec = migrate_wo_record(_copied_raw) or _copied_raw
                    history.append(_copied_rec)
                    history = persist_wo_history(history)
                    st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(history)
                    st.session_state["agr_wo_copy_panel_open"] = False
                    st.session_state["_agr_reselect_wo_id"] = str(_copied_rec.get("id") or "")
                    st.session_state["_agr_scroll_target"] = "wo_mgr"
                    show_success_banner(
                        f"تم النسخ بنجاح — تم إنشاء أمر الشغل '{_new_wo_no}' من '{_copy_src_no}'",
                        scope="screen",
                    )
                    st.rerun()
    with _cp_b2:
        if st.button(
            "✖️ إلغاء",
            key="agr_wo_copy_cancel_btn",
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["agr_wo_copy_panel_open"] = False
            st.rerun()


def _dismiss_wo_preview_modal() -> None:
    """Close the Saved Work Order preview modal."""
    st.session_state["agr_wo_mgr_preview_rec"] = None


@st.dialog(
    "👁️ معاينة أمر العمل (Work Order Preview)",
    width="large",
    dismissible=True,
    on_dismiss=_dismiss_wo_preview_modal,
)
def _show_wo_preview_dialog() -> None:
    """Modal preview displaying full details, items table, and Excel download for a saved Work Order."""
    prev_rec = st.session_state.get("agr_wo_mgr_preview_rec")
    if not isinstance(prev_rec, dict):
        return

    wo_no = str(prev_rec.get("wo_number") or "WorkOrder")
    issue_dt = str(prev_rec.get("issue_date") or "—")
    site_val = str(prev_rec.get("project_site") or "—").strip() or "—"
    contractor_val = str(prev_rec.get("contractor") or "—").strip() or "—"
    location_val = str(prev_rec.get("location") or "—").strip() or "—"
    _prev_type_raw = str(prev_rec.get("type") or prev_rec.get("classification") or "").strip()
    type_val = "—" if (not _prev_type_raw or _prev_type_raw == _WO_TYPE_NONE_OPTION) else _prev_type_raw
    duration_val = str(prev_rec.get("duration") or "—").strip() or "—"
    grand_total = round(clean_float(prev_rec.get("grand_total", 0.0)), 2)

    out_df = pd.DataFrame(prev_rec.get("items", []))
    out_df = out_df[[c for c in _WO_DISPLAY_COLS if c in out_df.columns]] if not out_df.empty else pd.DataFrame(columns=_WO_DISPLAY_COLS)

    m_c1, m_c2, m_c3, m_c4 = st.columns(4)
    with m_c1:
        st.metric("🔢 Work Order No.", wo_no)
    with m_c2:
        st.metric("📅 Issued Date", issue_dt)
    with m_c3:
        st.metric("📦 Selected Items", f"{len(out_df)} item(s)")
    with m_c4:
        st.metric("💰 Grand Total (EGP)", f"{grand_total:,.2f}")

    st.markdown(
        f"""<div dir="auto" style="padding:8px 12px; margin:4px 0 8px 0; border-radius:8px;
            background:rgba(15,23,42,0.75); border:1px solid rgba(148,163,184,0.32);
            color:#e2e8f0; font-size:0.88rem; display:flex; flex-wrap:wrap; gap:18px;">
            <span><strong>🏗️ Project:</strong> {html.escape(site_val)}</span>
            <span><strong>👷 Contractor:</strong> {html.escape(contractor_val)}</span>
            <span><strong>📍 Location:</strong> {html.escape(location_val)}</span>
            <span><strong>🏷️ Type:</strong> {html.escape(type_val)}</span>
            <span><strong>⏱️ Duration:</strong> {html.escape(duration_val)}</span>
        </div>""",
        unsafe_allow_html=True,
    )

    if str(prev_rec.get("work_description") or "").strip():
        _wd_raw = str(prev_rec.get("work_description", ""))
        _wd_dir = _detect_text_dir(_wd_raw)
        _wd_align = "right" if _wd_dir == "rtl" else "left"
        st.markdown(
            f"""<div style="padding:8px 12px; margin:6px 0 10px 0;
                border-radius:8px; background:rgba(30,58,138,0.22); border:1px solid rgba(59,130,246,0.45);
                color:#e2e8f0; font-size:0.9rem;">
                <div dir="ltr" style="direction:ltr; text-align:left; margin-bottom:4px;"><strong>📋 Work Description / Scope of Work:</strong></div>
                <div dir="{_wd_dir}" style="direction:{_wd_dir}; text-align:{_wd_align}; unicode-bidi:isolate;">{html.escape(_wd_raw).replace(chr(10), "<br/>")}</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.dataframe(
        out_df,
        hide_index=True,
        column_config={
            "Source": st.column_config.TextColumn("Source"),
            "Item_Code": st.column_config.TextColumn("Item Code"),
            "Description": st.column_config.TextColumn("Description"),
            "Unit": st.column_config.TextColumn("Unit"),
            "Rate_Type": st.column_config.TextColumn("Rate Type"),
            "W.O Qty": st.column_config.NumberColumn("Req. Quantity", format="%,.2f"),
            "Unit_Price": st.column_config.NumberColumn("Unit Price", format="%,.2f"),
            "Total_Price": st.column_config.NumberColumn("Total Price", format="%,.2f"),
        },
        **_DF_STRETCH_KWARGS,
    )

    xlsx_bytes = export_wo_to_excel(prev_rec, out_df)
    safe_fname = re.sub(r"[^A-Za-z0-9_\-]+", "_", wo_no)
    if st.download_button(
        label="📥 Download Work Order (.xlsx)",
        data=xlsx_bytes,
        file_name=f"{safe_fname}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        key=f"agr_wo_prev_dl_{prev_rec.get('id', safe_fname)}",
        **_BTN_STRETCH_KWARGS,
    ):
        show_success_banner(f"تم تصدير ملف الإكسل ({safe_fname}.xlsx) بنجاح", scope="screen")
        _render_toast_banner("screen")


def _sanitize_wo_excel_filename(wo_name: str) -> str:
    """Sanitize a Work Order name into a safe cross-OS `.xlsx` filename."""
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", str(wo_name or "").strip())
    cleaned = re.sub(r"\s+", "_", cleaned).strip(" ._")
    if not cleaned:
        cleaned = "WorkOrder"
    return f"WO_{cleaned}.xlsx"


def _build_selected_wo_excel_bytes(wo_rec: Dict[str, Any]) -> bytes:
    """
    Build a formatted in-memory `.xlsx` workbook (openpyxl) for a selected saved Work Order:
    - Sheet 1: Summary & Metadata
    - Sheet 2: Work Order Items (with dynamic Excel SUM formula)
    - Sheet 3: Cost Plus Items (with dynamic Excel SUM formula, when Cost Plus items exist)
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    thin_side = Side(style="thin", color="CBD5E1")
    med_bottom = Side(style="medium", color="1E3A8A")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(left=thin_side, right=thin_side, top=med_bottom, bottom=med_bottom)

    hdr_fill_blue = PatternFill("solid", fgColor="1E3A8A")
    hdr_fill_green = PatternFill("solid", fgColor="065F46")
    meta_lbl_fill = PatternFill("solid", fgColor="F1F5F9")
    total_fill = PatternFill("solid", fgColor="FEF3C7")

    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    reg_font = Font(name="Calibri", size=11, bold=False, color="0F172A")
    title_font = Font(name="Calibri", size=13, bold=True, color="1E3A8A")

    wrap_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wrap_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    num_right = Alignment(horizontal="right", vertical="center")
    num_fmt = "#,##0.00"

    def _auto_fit_cols(ws_obj, min_w: int = 12, max_w: int = 56) -> None:
        for col_cells in ws_obj.columns:
            col_idx = col_cells[0].column
            best = min_w
            for c in col_cells:
                val = c.value
                if val is None or str(val).startswith("="):
                    continue
                for line in str(val).splitlines():
                    best = max(best, min(max_w, len(line) + 4))
            ws_obj.column_dimensions[get_column_letter(col_idx)].width = best

    all_items = [it for it in (wo_rec.get("items") or []) if isinstance(it, dict)]
    agr_items = [it for it in all_items if str(it.get("Source") or "").strip().lower() != "cost plus"]
    cp_items = [it for it in all_items if str(it.get("Source") or "").strip().lower() == "cost plus"]

    agr_subtotal = round(
        sum(
            clean_float(it.get("Total_Price", 0.0))
            or round(clean_float(it.get("W.O Qty", 0.0)) * clean_float(it.get("Unit_Price", 0.0)), 2)
            for it in agr_items
        ),
        2,
    )
    cp_subtotal = round(
        sum(
            clean_float(it.get("Total_Price", 0.0))
            or round(clean_float(it.get("W.O Qty", 0.0)) * clean_float(it.get("Unit_Price", 0.0)), 2)
            for it in cp_items
        ),
        2,
    )
    grand_total = round(clean_float(wo_rec.get("grand_total", agr_subtotal + cp_subtotal)), 2)

    # ── Sheet 1: Summary & Metadata ──
    ws_sum = wb.active
    ws_sum.title = "Summary & Metadata"
    ws_sum.merge_cells("A1:B1")
    ws_sum["A1"] = f"Work Order Summary — {str(wo_rec.get('wo_number') or 'Work Order').strip()}"
    ws_sum["A1"].font = title_font
    ws_sum["A1"].alignment = wrap_left
    ws_sum.row_dimensions[1].height = 26

    wo_tot_row = len(agr_items) + 2
    cp_tot_row = len(cp_items) + 2

    wo_cnt_formula: Any = f"=COUNTA('Work Order Items'!B2:B{wo_tot_row - 1})" if agr_items else 0
    cp_cnt_formula: Any = f"=COUNTA('Cost Plus Items'!B2:B{cp_tot_row - 1})" if cp_items else 0
    wo_sub_formula: Any = f"='Work Order Items'!G{wo_tot_row}" if agr_items else 0.0
    cp_sub_formula: Any = f"='Cost Plus Items'!F{cp_tot_row}" if cp_items else 0.0

    meta_rows = [
        ("W.O No.", str(wo_rec.get("wo_number") or "—").strip() or "—", False),
        ("Issued Date", str(wo_rec.get("issue_date") or "—").strip() or "—", False),
        ("Project Name", str(wo_rec.get("project_site") or "—").strip() or "—", False),
        ("Contractor", str(wo_rec.get("contractor") or "—").strip() or "—", False),
        ("Location", str(wo_rec.get("location") or "—").strip() or "—", False),
        ("Type", str(wo_rec.get("type") or wo_rec.get("classification") or "—").strip() or "—", False),
        ("Duration", str(wo_rec.get("duration") or "—").strip() or "—", False),
        ("Status", "Saved", False),
        ("Updated At", str(wo_rec.get("updated_at") or wo_rec.get("created_at") or "—").strip() or "—", False),
        ("Work Description / Scope of Work", str(wo_rec.get("work_description") or "—").strip() or "—", False),
        ("Work Order Items Count", wo_cnt_formula, False),
        ("Cost Plus Items Count", cp_cnt_formula, False),
        ("Work Order Items Subtotal (EGP)", wo_sub_formula, True),
        ("Cost Plus Items Subtotal (EGP)", cp_sub_formula, True),
        ("Grand Total (EGP)", "=ROUND(B15+B16,2)", True),
    ]
    for r_idx, (lbl, val, is_money) in enumerate(meta_rows, start=3):
        c_lbl = ws_sum.cell(row=r_idx, column=1, value=lbl)
        c_val = ws_sum.cell(row=r_idx, column=2, value=val)
        c_lbl.font = bold_font
        c_lbl.fill = total_fill if lbl == "Grand Total (EGP)" else meta_lbl_fill
        c_lbl.alignment = wrap_left
        c_lbl.border = total_border if lbl == "Grand Total (EGP)" else cell_border

        c_val.font = bold_font if lbl == "Grand Total (EGP)" else reg_font
        if lbl == "Grand Total (EGP)":
            c_val.fill = total_fill
        c_val.border = total_border if lbl == "Grand Total (EGP)" else cell_border
        if is_money:
            c_val.number_format = num_fmt
            c_val.alignment = num_right
        else:
            c_val.alignment = wrap_left
    _auto_fit_cols(ws_sum, min_w=24, max_w=64)

    # ── Sheet 2: Work Order Items ──
    ws_wo = wb.create_sheet(title="Work Order Items")
    wo_headers = ["Item Code", "Description", "Unit", "Rate Type", "Quantity", "Unit Rate (EGP)", "Total (EGP)"]
    for c_i, h_txt in enumerate(wo_headers, start=1):
        hc = ws_wo.cell(row=1, column=c_i, value=h_txt)
        hc.font = hdr_font
        hc.fill = hdr_fill_blue
        hc.alignment = wrap_center
        hc.border = cell_border
    ws_wo.row_dimensions[1].height = 28

    for row_i, it in enumerate(agr_items, start=2):
        q_v = round(clean_float(it.get("W.O Qty", 0.0)), 2)
        p_v = round(clean_float(it.get("Unit_Price", 0.0)), 2)
        vals = [
            clean_cell_str(it.get("Item_Code", "")),
            clean_cell_str(it.get("Description", "")),
            clean_cell_str(it.get("Unit", "")),
            clean_cell_str(it.get("Rate_Type", "")) or "—",
            q_v,
            p_v,
            f"=ROUND(E{row_i}*F{row_i},2)",
        ]
        for c_i, v in enumerate(vals, start=1):
            cell = ws_wo.cell(row=row_i, column=c_i, value=v)
            cell.font = reg_font
            cell.border = cell_border
            if c_i >= 5:
                cell.number_format = num_fmt
                cell.alignment = num_right
            elif c_i in (1, 3, 4):
                cell.alignment = wrap_center
            else:
                cell.alignment = wrap_left

    wo_tot_row = len(agr_items) + 2
    ws_wo.cell(row=wo_tot_row, column=1, value="Total").font = bold_font
    for c_i in range(1, 8):
        tc = ws_wo.cell(row=wo_tot_row, column=c_i)
        tc.fill = total_fill
        tc.border = total_border
        tc.font = bold_font
    tot_cell_wo = ws_wo.cell(
        row=wo_tot_row,
        column=7,
        value=f"=SUM(G2:G{wo_tot_row - 1})" if agr_items else 0.0,
    )
    tot_cell_wo.number_format = num_fmt
    tot_cell_wo.alignment = num_right
    _auto_fit_cols(ws_wo, min_w=13, max_w=54)

    # ── Sheet 3: Cost Plus Items (if items exist) ──
    if cp_items:
        ws_cp = wb.create_sheet(title="Cost Plus Items")
        cp_headers = ["Item Code", "Description", "Unit", "Quantity", "Unit Rate (EGP)", "Total (EGP)"]
        for c_i, h_txt in enumerate(cp_headers, start=1):
            hc = ws_cp.cell(row=1, column=c_i, value=h_txt)
            hc.font = hdr_font
            hc.fill = hdr_fill_green
            hc.alignment = wrap_center
            hc.border = cell_border
        ws_cp.row_dimensions[1].height = 28

        for row_i, it in enumerate(cp_items, start=2):
            q_v = round(clean_float(it.get("W.O Qty", 0.0)), 2)
            p_v = round(clean_float(it.get("Unit_Price", 0.0)), 2)
            vals = [
                clean_cell_str(it.get("Item_Code", "")) or f"CP-{row_i - 1}",
                clean_cell_str(it.get("Description", "")),
                clean_cell_str(it.get("Unit", "")) or "—",
                q_v,
                p_v,
                f"=ROUND(D{row_i}*E{row_i},2)",
            ]
            for c_i, v in enumerate(vals, start=1):
                cell = ws_cp.cell(row=row_i, column=c_i, value=v)
                cell.font = reg_font
                cell.border = cell_border
                if c_i >= 4:
                    cell.number_format = num_fmt
                    cell.alignment = num_right
                elif c_i in (1, 3):
                    cell.alignment = wrap_center
                else:
                    cell.alignment = wrap_left

        cp_tot_row = len(cp_items) + 2
        ws_cp.cell(row=cp_tot_row, column=1, value="Total").font = bold_font
        for c_i in range(1, 7):
            tc = ws_cp.cell(row=cp_tot_row, column=c_i)
            tc.fill = total_fill
            tc.border = total_border
            tc.font = bold_font
        tot_cell_cp = ws_cp.cell(row=cp_tot_row, column=6, value=f"=SUM(F2:F{cp_tot_row - 1})")
        tot_cell_cp.number_format = num_fmt
        tot_cell_cp.alignment = num_right
        _auto_fit_cols(ws_cp, min_w=13, max_w=54)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _dismiss_wo_names_preview_modal() -> None:
    """Close the Existing Work Orders Preview modal cleanly."""
    st.session_state["show_wo_names_preview"] = False


def _show_wo_names_preview_dialog() -> None:
    """
    Render a standalone, 100% draggable, solid opaque dark floating window directly in window.parent.document.body
    displaying all created/saved Work Orders, with persistent last-position memory in localStorage.
    """
    wo_hist = get_wo_history()
    cur_typed = str(st.session_state.get("agr_wo_number_input") or "").strip()
    editing_id = str(st.session_state.get("agr_wo_editing_id") or "").strip()

    status_banner_html = ""
    if cur_typed:
        _typed_segs = parse_wo_number_segments(cur_typed)
        if _typed_segs is not None:
            _dup_f_p, _dup_s_p = check_wo_number_uniqueness(
                format_wo_number_canonical(*_typed_segs),
                _typed_segs[3],
                wo_hist,
                exclude_wo_id=editing_id,
            )
            is_dup_typed = bool(_dup_f_p or _dup_s_p)
        else:
            cur_low = cur_typed.lower()
            is_dup_typed = any(
                str(r.get("wo_number") or "").strip().lower() == cur_low
                and (not editing_id or str(r.get("id") or "").strip() != editing_id)
                for r in wo_hist
                if isinstance(r, dict)
            )
        if is_dup_typed:
            status_banner_html = (
                f'<div dir="auto" style="padding:8px 12px;margin-bottom:10px;border-radius:8px;'
                f'background:#7f1d1d;border:1.5px solid #ef4444;color:#fef2f2;font-size:13px;font-weight:800;">'
                f'⚠️ يوجد تكرار في رقم الـ W.O المدخل حالياً «{html.escape(cur_typed)}» — يرجى اختيار رقم مختلف.'
                f'</div>'
            )
        else:
            status_banner_html = (
                f'<div dir="auto" style="padding:8px 12px;margin-bottom:10px;border-radius:8px;'
                f'background:#064e3b;border:1.5px solid #10b981;color:#ecfdf5;font-size:13px;font-weight:800;">'
                f'✅ الرقم المدخل حالياً «{html.escape(cur_typed)}» متاح وغير مكرر.'
                f'</div>'
            )

    if not wo_hist:
        table_section_html = (
            '<div dir="auto" style="padding:14px;border-radius:8px;background:#1e293b;'
            'border:1px solid #334155;color:#cbd5e1;font-size:13.5px;font-weight:700;text-align:center;">'
            'ℹ️ لا توجد Work Orders محفوظة حتى الآن.'
            '</div>'
        )
    else:
        trs: List[str] = []
        for idx_p, rec_p in enumerate(reversed(wo_hist), start=1):
            if not isinstance(rec_p, dict):
                continue
            wno = html.escape(str(rec_p.get("wo_number") or f"WO-{idx_p}").strip())
            site = html.escape(str(rec_p.get("project_site") or "—").strip() or "—")
            loc_p = html.escape(str(rec_p.get("location") or "—").strip() or "—")
            _tp_raw = str(rec_p.get("type") or rec_p.get("classification") or "").strip()
            type_p = html.escape("—" if (not _tp_raw or _tp_raw == _WO_TYPE_NONE_OPTION) else _tp_raw)
            dur_p = html.escape(str(rec_p.get("duration") or "—").strip() or "—")
            dt = html.escape(str(rec_p.get("issue_date") or "—").strip() or "—")
            gt = round(clean_float(rec_p.get("grand_total", 0.0)), 2)
            rec_id = str(rec_p.get("id") or "").strip()
            status_lbl = "✏️ Editing" if (editing_id and rec_id == editing_id) else "✅ Saved"
            row_bg = "#0f172a" if idx_p % 2 == 1 else "#1e293b"
            trs.append(
                f'<tr style="background:{row_bg};">'
                f'<td style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;text-align:center;color:#94a3b8;font-weight:800;">{idx_p}</td>'
                f'<td dir="ltr" style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;text-align:center;color:#fbbf24;font-weight:900;white-space:nowrap;">{wno}</td>'
                f'<td dir="auto" style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;color:#f8fafc;font-weight:700;word-break:break-word;">{site}</td>'
                f'<td dir="auto" style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;color:#e2e8f0;word-break:break-word;">{loc_p}</td>'
                f'<td dir="auto" style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;text-align:center;color:#fde68a;font-weight:700;white-space:nowrap;">{type_p}</td>'
                f'<td dir="ltr" style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;text-align:center;color:#cbd5e1;white-space:nowrap;">{dur_p}</td>'
                f'<td dir="ltr" style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;text-align:center;color:#cbd5e1;white-space:nowrap;">{dt}</td>'
                f'<td dir="ltr" style="padding:7px 8px;border-bottom:1px solid #334155;border-right:1px solid #334155;text-align:right;color:#4ade80;font-weight:800;white-space:nowrap;">{gt:,.2f}</td>'
                f'<td style="padding:7px 8px;border-bottom:1px solid #334155;text-align:center;color:#e2e8f0;font-weight:700;white-space:nowrap;">{status_lbl}</td>'
                f'</tr>'
            )
        table_section_html = (
            '<div style="max-height:46vh;overflow:auto;border:1.5px solid #475569;border-radius:9px;background:#0f172a;">'
            '<table style="width:100%;border-collapse:collapse;font-size:12.5px;direction:ltr;">'
            '<thead style="position:sticky;top:0;background:#1e293b;z-index:2;">'
            '<tr>'
            '<th style="padding:8px 6px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">#</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">Work Order No.</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">Project Name</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">Location</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">Type</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">Duration</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">Issued Date</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;border-right:1px solid #334155;color:#fde68a;font-weight:900;text-align:center;">Total (EGP)</th>'
            '<th style="padding:8px 8px;border-bottom:2px solid #f59e0b;color:#fde68a;font-weight:900;text-align:center;">Status</th>'
            '</tr></thead>'
            f'<tbody>{"".join(trs)}</tbody>'
            '</table></div>'
        )

    inner_body_html = (
        f'<div dir="auto" style="display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;'
        f'gap:10px;padding:8px 12px;margin-bottom:10px;border-radius:8px;background:#1e293b;border:1.5px solid #f59e0b;'
        f'color:#f8fafc;font-size:13.5px;font-weight:800;">'
        f'<span>📋 إجمالي أوامر العمل المحفوظة: <strong style="color:#fbbf24;">{format_int(len(wo_hist))}</strong></span>'
        f'<span style="font-size:12px;color:#cbd5e1;">✋ اسحب شريط العنوان لتحريك النافذة إلى أي مكان</span>'
        f'</div>'
        f'{status_banner_html}'
        f'{table_section_html}'
    )

    body_html_json = json.dumps(inner_body_html, ensure_ascii=False)
    nonce_ns = time.time_ns()
    render_html_iframe(
        f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- wo-created-preview-float:{nonce_ns} --><script>
        (function() {{
          try {{
            var pWin = window.parent || window;
            var pDoc = (pWin && pWin.document) ? pWin.document : document;
            var bodyHtml = {body_html_json};

            // Remove any older floating preview panel
            var oldEl = pDoc.getElementById('agr-wo-created-preview-panel');
            if (oldEl) oldEl.remove();

            var STORAGE_KEY = 'agr_wo_names_preview_pos_v1';
            var savedPos = null;
            try {{
              var raw = pWin.localStorage ? pWin.localStorage.getItem(STORAGE_KEY) : null;
              if (raw) {{
                var parsed = JSON.parse(raw);
                if (parsed && typeof parsed.left === 'number' && typeof parsed.top === 'number') savedPos = parsed;
              }}
            }} catch (e) {{}}
            if (!savedPos && pWin.__woCreatedPrevPos && typeof pWin.__woCreatedPrevPos.left === 'number') {{
              savedPos = pWin.__woCreatedPrevPos;
            }}

            var vw = pWin.innerWidth || 1280;
            var vh = pWin.innerHeight || 800;
            var panelW = Math.min(700, Math.max(340, vw - 24));
            var initLeft = savedPos ? savedPos.left : Math.round((vw - panelW) / 2);
            var initTop = savedPos ? savedPos.top : 72;
            initLeft = Math.min(Math.max(12, initLeft), Math.max(12, vw - panelW - 12));
            initTop = Math.min(Math.max(12, initTop), Math.max(12, vh - 90));

            var panel = pDoc.createElement('div');
            panel.id = 'agr-wo-created-preview-panel';
            panel.style.cssText = [
              'position:fixed',
              'z-index:999990',
              'left:' + Math.round(initLeft) + 'px',
              'top:' + Math.round(initTop) + 'px',
              'width:' + Math.round(panelW) + 'px',
              'max-width:calc(100vw - 24px)',
              'max-height:82vh',
              'display:flex',
              'flex-direction:column',
              'background:#0f172a',
              'color:#f8fafc',
              'border:2.5px solid #f59e0b',
              'border-radius:14px',
              'box-shadow:none',
              'overflow:hidden',
              'box-sizing:border-box',
              'font-family:Segoe UI,Tahoma,Geneva,Verdana,sans-serif'
            ].join(';');

            var hdr = pDoc.createElement('div');
            hdr.id = 'agr-wo-created-preview-hdr';
            hdr.title = 'اضغط واسحب بالماوس لتحريك النافذة';
            hdr.style.cssText = [
              'display:flex',
              'align-items:center',
              'justify-content:space-between',
              'gap:10px',
              'padding:11px 16px',
              'background:#1e293b',
              'border-bottom:2px solid #f59e0b',
              'cursor:grab',
              'user-select:none',
              '-webkit-user-select:none'
            ].join(';');

            var titleSpan = pDoc.createElement('div');
            titleSpan.style.cssText = 'font-size:15.5px;font-weight:900;color:#fef3c7;display:flex;align-items:center;gap:8px;pointer-events:none;';
            titleSpan.textContent = '⋮⋮ 👁️ Preview the Created work orders';

            var closeX = pDoc.createElement('button');
            closeX.type = 'button';
            closeX.textContent = '✕';
            closeX.style.cssText = 'background:#334155;border:1.5px solid #f59e0b;color:#fef3c7;border-radius:7px;width:30px;height:30px;font-size:15px;font-weight:900;cursor:pointer;line-height:1;';

            hdr.appendChild(titleSpan);
            hdr.appendChild(closeX);

            var content = pDoc.createElement('div');
            content.style.cssText = 'padding:12px 14px;overflow-y:auto;background:#0f172a;flex:1 1 auto;';
            content.innerHTML = bodyHtml;

            var footer = pDoc.createElement('div');
            footer.style.cssText = 'padding:9px 14px;background:#1e293b;border-top:1px solid #334155;display:flex;justify-content:flex-end;';
            var closeBtn = pDoc.createElement('button');
            closeBtn.type = 'button';
            closeBtn.textContent = '✖️ Close';
            closeBtn.style.cssText = 'padding:6px 24px;border-radius:8px;border:1.5px solid #f59e0b;background:#0f172a;color:#fef3c7;font-size:13.5px;font-weight:800;cursor:pointer;';
            footer.appendChild(closeBtn);

            panel.appendChild(hdr);
            panel.appendChild(content);
            panel.appendChild(footer);
            pDoc.body.appendChild(panel);

            // Inject parent-realm drag controller once (guarantees smooth dragging even after iframe unmounts)
            if (!pDoc.getElementById('agr-wo-created-preview-drag-fn')) {{
              var sc = pDoc.createElement('script');
              sc.id = 'agr-wo-created-preview-drag-fn';
              sc.textContent = `
              (function() {{
                if (window.__agrWoCreatedPreviewDragReady) return;
                window.__agrWoCreatedPreviewDragReady = true;
                var STORAGE_KEY = 'agr_wo_names_preview_pos_v1';
                var drag = null;

                function saveP(l, t) {{
                  var pos = {{ left: Math.round(l), top: Math.round(t) }};
                  window.__woCreatedPrevPos = pos;
                  try {{ if (window.localStorage) window.localStorage.setItem(STORAGE_KEY, JSON.stringify(pos)); }} catch (e) {{}}
                }}

                window.addEventListener('mousedown', function(ev) {{
                  if (ev.button !== 0) return;
                  var hdr = ev.target && ev.target.closest ? ev.target.closest('#agr-wo-created-preview-hdr') : null;
                  if (!hdr) return;
                  if (ev.target.closest('button')) return;
                  var pnl = document.getElementById('agr-wo-created-preview-panel');
                  if (!pnl) return;
                  var r = pnl.getBoundingClientRect();
                  drag = {{ pnl: pnl, hdr: hdr, sx: ev.clientX, sy: ev.clientY, ol: r.left, ot: r.top, w: r.width }};
                  hdr.style.cursor = 'grabbing';
                  ev.preventDefault();
                }}, true);

                window.addEventListener('mousemove', function(ev) {{
                  if (!drag) return;
                  var vw = window.innerWidth || 1280;
                  var vh = window.innerHeight || 800;
                  var nl = drag.ol + (ev.clientX - drag.sx);
                  var nt = drag.ot + (ev.clientY - drag.sy);
                  nl = Math.min(Math.max(8, nl), Math.max(8, vw - drag.w - 8));
                  nt = Math.min(Math.max(8, nt), Math.max(8, vh - 60));
                  drag.pnl.style.left = Math.round(nl) + 'px';
                  drag.pnl.style.top = Math.round(nt) + 'px';
                  ev.preventDefault();
                }}, true);

                window.addEventListener('mouseup', function() {{
                  if (!drag) return;
                  drag.hdr.style.cursor = 'grab';
                  var r = drag.pnl.getBoundingClientRect();
                  saveP(r.left, r.top);
                  drag = null;
                }}, true);

                window.addEventListener('click', function(ev) {{
                  var pnl = document.getElementById('agr-wo-created-preview-panel');
                  if (!pnl) return;
                  var btn = ev.target && ev.target.closest ? ev.target.closest('#agr-wo-created-preview-panel button') : null;
                  if (btn) {{
                    pnl.remove();
                  }}
                }}, true);

                window.addEventListener('keydown', function(ev) {{
                  if (ev.key === 'Escape') {{
                    var pnl = document.getElementById('agr-wo-created-preview-panel');
                    if (pnl) pnl.remove();
                  }}
                }}, true);
              }})();
              `;
              (pDoc.head || pDoc.documentElement).appendChild(sc);
            }}
          }} catch (e) {{}}
        }})();
        </script></body></html>""",
        height=1,
        hidden=True,
    )


def _dismiss_agr_excel_preview_modal() -> None:
    """Close the Agreement Items pop-up dialog cleanly."""
    if str(st.session_state.get("agr_popup_target_mode") or "create") == "manage_edit":
        st.session_state["_agr_pin_wo_mgr_scroll"] = True
    st.session_state["show_agr_excel_preview"] = False
    st.session_state["agr_popup_select_mode"] = False
    st.session_state["agr_popup_target_mode"] = "create"
    st.session_state["mgr_agr_draft"] = {}


@st.dialog(
    "Agreement Items",
    width="large",
    dismissible=True,
    on_dismiss=_dismiss_agr_excel_preview_modal,
)
def _show_agr_excel_preview_dialog(
    full_df: pd.DataFrame,
    section_titles: List[str],
    excel_cols: List[str],
    code_col: str,
    desc_col: str,
    unit_col: str,
    price_cols: List[str],
    numeric_cols: set[str],
    cart: Optional[Dict[str, Any]] = None,
    draft: Optional[Dict[str, Any]] = None,
    select_mode: bool = False,
) -> None:
    """Pop-up modal displaying 1- 📋 Agreement Items with full search & category filter.
    Supports both Read-Only Preview mode (from Preview Agreement) and Interactive Selection mode (from Add Agreement Items)."""
    _is_select = bool(select_mode)
    _cart_dict = cart if isinstance(cart, dict) else {}
    _draft_dict = draft if isinstance(draft, dict) else {}
    _added_cnt = sum(
        1 for _it in _cart_dict.values()
        if isinstance(_it, dict) and round(clean_float(_it.get("qty", 0.0), 0.0), 2) > 0
    )
    st.markdown(
        """<style>
        /* Calm Soft Slate Pop-Up Frame for Pop-up Agreement items */
        [data-testid="stDialog"]:has(.agr-prev-dialog-marker) {
            background: rgba(9, 13, 24, 0.70) !important;
            backdrop-filter: blur(4px) !important;
            overflow-y: auto !important;
        }
        [data-testid="stDialog"]:has(.agr-prev-dialog-marker) [role="dialog"],
        [role="dialog"]:has(.agr-prev-dialog-marker) {
            width: min(1280px, 95vw) !important;
            max-width: 95vw !important;
            background: linear-gradient(155deg, #131c2e 0%, #1a263b 50%, #141e30 100%) !important;
            background-color: #141e30 !important;
            border: 1.5px solid rgba(148, 163, 184, 0.38) !important;
            outline: none !important;
            outline-offset: 0 !important;
            border-radius: 16px !important;
            box-shadow: 0 22px 58px rgba(2, 6, 23, 0.75) !important;
            color: #e2e8f0 !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) > div {
            background: transparent !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) [data-testid="stElementContainer"]:has(.agr-prev-dialog-marker) {
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) [data-testid="stDialogHeader"],
        [role="dialog"]:has(.agr-prev-dialog-marker) header {
            position: relative !important;
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
            text-align: center !important;
            color: #7dd3fc !important;
            font-weight: 800 !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) [slot="title"],
        [role="dialog"]:has(.agr-prev-dialog-marker) [data-testid="stDialogHeader"] > div:first-child,
        [role="dialog"]:has(.agr-prev-dialog-marker) header > div:first-child,
        [role="dialog"]:has(.agr-prev-dialog-marker) header h1,
        [role="dialog"]:has(.agr-prev-dialog-marker) header h2,
        [role="dialog"]:has(.agr-prev-dialog-marker) header h3 {
            width: 100% !important;
            text-align: center !important;
            color: #7dd3fc !important;
            font-size: 1.55rem !important;
            font-weight: 800 !important;
            letter-spacing: 0.02em !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) button[aria-label="Close"] {
            position: absolute !important;
            right: 16px !important;
            color: #ffffff !important;
            background: #dc2626 !important;
            border: 1px solid #f87171 !important;
            border-radius: 50% !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) button[aria-label="Close"] svg {
            color: #ffffff !important;
            fill: #ffffff !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) button[aria-label="Close"]:hover {
            background: #b91c1c !important;
            color: #ffffff !important;
        }
        .st-key-agr_preview_panel {
            background: rgba(19, 28, 46, 0.88) !important;
            border: 1px solid rgba(148, 163, 184, 0.30) !important;
            border-radius: 12px !important;
            padding: 12px 14px 12px 14px !important;
            margin: 2px 0 6px 0 !important;
            box-shadow: inset 0 1px 0 rgba(226, 232, 240, 0.08) !important;
        }
        .st-key-agr_prev_close_top_btn button,
        .st-key-agr_prev_close_bot_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            background-color: #dc2626 !important;
            color: #ffffff !important;
            border: 1px solid #f87171 !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 42px !important;
            box-shadow: 0 3px 10px rgba(185, 28, 28, 0.40) !important;
        }
        .st-key-agr_prev_close_top_btn button p,
        .st-key-agr_prev_close_bot_btn button p,
        .st-key-agr_prev_close_top_btn button span,
        .st-key-agr_prev_close_bot_btn button span {
            color: #ffffff !important;
        }
        .st-key-agr_prev_close_top_btn button:hover,
        .st-key-agr_prev_close_bot_btn button:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #991b1b 100%) !important;
            background-color: #b91c1c !important;
            color: #ffffff !important;
            border-color: #fca5a5 !important;
            transform: translateY(-1px) !important;
        }
        [role="dialog"]:has(.agr-prev-dialog-marker) [data-testid="stWidgetLabel"],
        [role="dialog"]:has(.agr-prev-dialog-marker) [data-testid="stWidgetLabel"] label,
        [role="dialog"]:has(.agr-prev-dialog-marker) [data-testid="stWidgetLabel"] p,
        .st-key-agr_prev_search_query [data-testid="stWidgetLabel"] p,
        .st-key-agr_prev_section_filter [data-testid="stWidgetLabel"] p {
            color: #fde047 !important;
            font-weight: 700 !important;
        }
        .st-key-agr_prev_section_filter [data-baseweb="select"] > div {
            background: #dce4ee !important;
            background-color: #dce4ee !important;
            color: #1e293b !important;
            font-weight: 700 !important;
            border: 1.5px solid #7c93b0 !important;
            border-radius: 9px !important;
            box-shadow: 0 0 0 2px rgba(124, 147, 176, 0.18) !important;
        }
        .st-key-agr_prev_section_filter [data-baseweb="select"] svg {
            color: #334155 !important;
            fill: #334155 !important;
        }
        </style><div class="agr-prev-dialog-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    _hdr_title = (
        "📋 Agreement Items — اختيار وإضافة بنود الاتفاقية"
        if _is_select
        else "👁️ Agreement Items — معاينة بنود الاتفاقية (Read-Only)"
    )
    _hdr_sub = (
        "Search, filter by category, choose rate type &amp; quantity, and click ✓ to add directly to Work Order Items"
        if _is_select
        else "Preview only with full search &amp; category filter — selection &amp; إضافة (✓) are disabled"
    )
    _added_pill_html = (
        f'<span class="agr-panel-pill" style="background:#065f46; border:1.5px solid #34d399; color:#ecfdf5; margin-right:6px;">✅ Added: {_added_cnt}</span>'
        if _is_select
        else ""
    )

    with st.container(key="agr_preview_panel"):
        _pv_hdr_l, _pv_hdr_r = st.columns([4.8, 1.2], gap="small", vertical_alignment="center")
        with _pv_hdr_l:
            st.markdown(
                (
                    '<div style="display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; '
                    'gap:10px; padding:10px 14px; margin-bottom:4px; border-radius:11px; '
                    'background:linear-gradient(135deg, #1e293b 0%, #24344d 100%); '
                    'border:1px solid rgba(148, 163, 184, 0.35); color:#e2e8f0; direction:ltr; '
                    'box-shadow:0 3px 12px rgba(2, 6, 23, 0.30);">'
                    '<div>'
                    f'<div style="font-size:1.15rem; font-weight:800; color:#7dd3fc; letter-spacing:0.01em;">{_hdr_title}</div>'
                    f'<div style="font-size:0.80rem; font-weight:600; color:#94a3b8; margin-top:2px;">{_hdr_sub}</div>'
                    '</div>'
                    f'<div style="display:flex; align-items:center; gap:6px;">{_added_pill_html}'
                    f'<span class="agr-panel-pill" style="background:rgba(30, 41, 59, 0.90); border:1px solid rgba(148, 163, 184, 0.38); color:#cbd5e1;">Loaded Rows: {len(full_df)}</span></div>'
                    '</div>'
                ),
                unsafe_allow_html=True,
            )
        with _pv_hdr_r:
            if st.button(
                "✖️ إغلاق" if _is_select else "✖️ إغلاق المعاينة",
                key="agr_prev_close_top_btn",
                help="إغلاق نافذة بنود الاتفاقية",
                width="stretch",
            ):
                if str(st.session_state.get("agr_popup_target_mode") or "create") == "manage_edit":
                    st.session_state["_agr_pin_wo_mgr_scroll"] = True
                st.session_state["show_agr_excel_preview"] = False
                st.session_state["agr_popup_select_mode"] = False
                st.session_state["agr_popup_target_mode"] = "create"
                st.session_state["mgr_agr_draft"] = {}
                st.rerun()

        pv_c_srch, pv_c_flt = st.columns([2.6, 1.8], gap="small")
        with pv_c_srch:
            st.session_state.setdefault("agr_prev_search_query", "")
            st.text_input(
                "🔎 Search (Item, Description, Unit...)",
                key="agr_prev_search_query",
                placeholder="e.g. C.009, plastering, brick, M2...",
                autocomplete="off",
            )
        with pv_c_flt:
            pv_filter_options = ["Show all"] + section_titles
            if st.session_state.get("agr_prev_section_filter") not in pv_filter_options:
                st.session_state["agr_prev_section_filter"] = "Show all"

            def _on_agr_prev_section_change() -> None:
                st.session_state["agr_prev_search_query"] = ""

            pv_selected_section = st.selectbox(
                "📂 Filter (Category):",
                options=pv_filter_options,
                key="agr_prev_section_filter",
                on_change=_on_agr_prev_section_change,
            )

        if pv_selected_section and pv_selected_section != "Show all":
            pv_filtered_df = full_df[full_df["_section_title"] == pv_selected_section].reset_index(drop=True)
        else:
            pv_filtered_df = full_df.copy()

        pv_sheet_sig = hashlib.md5(
            f"{'sel' if _is_select else 'prev'}||{st.session_state.get('agr_sheet_name', '')}||{'|'.join(excel_cols)}".encode("utf-8")
        ).hexdigest()[:6]
        pv_table_html = _build_agreement_resizable_table_html(
            filtered_df=pv_filtered_df,
            excel_cols=excel_cols,
            code_col=code_col,
            desc_col=desc_col,
            unit_col=unit_col,
            price_cols=price_cols,
            numeric_cols=numeric_cols,
            cart=_cart_dict if _is_select else {},
            sheet_sig=pv_sheet_sig,
            draft=_draft_dict if _is_select else {},
            cart_ver=int(st.session_state.get("agr_cart_ver", 0)) if _is_select else 0,
            selected_section=str(pv_selected_section or "Show all"),
            preview_only=not _is_select,
            in_popup=True,
        )
        pv_est_h = min(640, 120 + max(1, len(pv_filtered_df)) * 42)
        render_html_iframe(pv_table_html, height=pv_est_h, scrolling=False)

        _pv_bot_l, _pv_bot_m, _pv_bot_r = st.columns([1.8, 1.4, 1.8], gap="small")
        with _pv_bot_m:
            if st.button(
                "✖️ إغلاق (Close)" if _is_select else "✖️ إغلاق المعاينة (Close Preview)",
                key="agr_prev_close_bot_btn",
                width="stretch",
            ):
                if str(st.session_state.get("agr_popup_target_mode") or "create") == "manage_edit":
                    st.session_state["_agr_pin_wo_mgr_scroll"] = True
                st.session_state["show_agr_excel_preview"] = False
                st.session_state["agr_popup_select_mode"] = False
                st.session_state["agr_popup_target_mode"] = "create"
                st.session_state["mgr_agr_draft"] = {}
                st.rerun()


def _dismiss_cost_plus_modal() -> None:
    """Close the Cost Plus Items pop-up dialog cleanly."""
    if str(st.session_state.get("cp_popup_target_mode") or "create") == "manage_edit":
        st.session_state["mgr_cp_popup_items"] = []
        st.session_state["cp_popup_target_mode"] = "create"
        st.session_state["_cp_dlg_force_rehydrate"] = True
        st.session_state["_agr_pin_wo_mgr_scroll"] = True
    st.session_state["show_cost_plus_modal"] = False
    st.session_state["cp_popup_confirm_close"] = False
    st.session_state["play_cp_close_confirm_beep"] = False


@st.dialog(
    "Pop-up Cost Plus Items",
    width="large",
    dismissible=True,
    on_dismiss=_dismiss_cost_plus_modal,
)
def _show_cost_plus_items_dialog() -> None:
    """Pop-up modal for adding and editing Cost Plus Items, automatically synced into Work Order Items."""
    COST_PLUS_UNIT_OPTIONS: List[str] = [
        "m²",
        "m³",
        "L. M",
        "NO",
        "Lot",
        "KG",
    ]
    _LEGACY_UNIT_MAP: Dict[str, str] = {
        "square meter": "m²",
        "cubic meter": "m³",
    }

    # Hydrate dialog widget state from canonical list whenever newly opened or externally modified
    _is_mgr_cp_mode = (
        str(st.session_state.get("cp_popup_target_mode") or "create") == "manage_edit"
        and str(st.session_state.get("wo_lifecycle_mode") or "create") == "manage_edit"
        and bool(str(st.session_state.get("manager_edit_wo_id") or "").strip())
    )
    _cp_store_key = "mgr_cp_popup_items" if _is_mgr_cp_mode else "agr_cost_plus_items"
    _need_hydrate = bool(st.session_state.pop("_cp_dlg_force_rehydrate", False)) or (
        "cp_dlg_count" not in st.session_state
    )
    if _need_hydrate:
        _saved_cp = [
            dict(it) for it in (st.session_state.get(_cp_store_key) or [])
            if isinstance(it, dict)
        ]
        _init_cnt = len(_saved_cp) if len(_saved_cp) > 0 else 1
        st.session_state["cp_dlg_count"] = _init_cnt
        for _j in range(1, 51):
            st.session_state.pop(f"cp_dlg_desc_{_j}", None)
            st.session_state.pop(f"cp_dlg_unit_{_j}", None)
            st.session_state.pop(f"cp_dlg_qty_{_j}", None)
            st.session_state.pop(f"cp_dlg_rate_{_j}", None)
        for _idx_i, _it in enumerate(_saved_cp, start=1):
            st.session_state[f"cp_dlg_desc_{_idx_i}"] = str(_it.get("Description") or "")
            _u_val = str(_it.get("Unit") or "").strip()
            if _u_val in _LEGACY_UNIT_MAP:
                _u_val = _LEGACY_UNIT_MAP[_u_val]
            st.session_state[f"cp_dlg_unit_{_idx_i}"] = _u_val if (_u_val and _u_val != "—") else COST_PLUS_UNIT_OPTIONS[0]
            st.session_state[f"cp_dlg_qty_{_idx_i}"] = round(clean_float(_it.get("Quantity", 0.0), 0.0), 2)
            st.session_state[f"cp_dlg_rate_{_idx_i}"] = round(clean_float(_it.get("Unit_Cost", 0.0), 0.0), 2)

    st.markdown(
        """<style>
        /* Calm Soft Slate Pop-Up Frame for Pop-up Cost Plus Items */
        [data-testid="stDialog"]:has(.cp-popup-dialog-marker) {
            background: rgba(9, 13, 24, 0.70) !important;
            backdrop-filter: blur(4px) !important;
            overflow-y: auto !important;
        }
        [data-testid="stDialog"]:has(.cp-popup-dialog-marker) [role="dialog"],
        [role="dialog"]:has(.cp-popup-dialog-marker) {
            width: min(1280px, 95vw) !important;
            max-width: 95vw !important;
            background: linear-gradient(155deg, #131c2e 0%, #1a2436 50%, #141d2c 100%) !important;
            background-color: #141d2c !important;
            border: 1.5px solid rgba(148, 163, 184, 0.38) !important;
            outline: none !important;
            outline-offset: 0 !important;
            border-radius: 16px !important;
            box-shadow: 0 22px 58px rgba(2, 6, 23, 0.75) !important;
            color: #e2e8f0 !important;
        }
        [role="dialog"]:has(.cp-popup-dialog-marker) > div {
            background: transparent !important;
        }
        [role="dialog"]:has(.cp-popup-dialog-marker) [data-testid="stElementContainer"]:has(.cp-popup-dialog-marker) {
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }
        [role="dialog"]:has(.cp-popup-dialog-marker) [slot="title"],
        [role="dialog"]:has(.cp-popup-dialog-marker) [data-testid="stDialogHeader"],
        [role="dialog"]:has(.cp-popup-dialog-marker) header {
            color: #7dd3fc !important;
            font-weight: 800 !important;
        }
        [role="dialog"]:has(.cp-popup-dialog-marker) button[aria-label="Close"] {
            color: #ffffff !important;
            background: #dc2626 !important;
            border: 1.5px solid #f87171 !important;
            border-radius: 50% !important;
        }
        [role="dialog"]:has(.cp-popup-dialog-marker) button[aria-label="Close"] svg {
            color: #ffffff !important;
            fill: #ffffff !important;
        }
        [role="dialog"]:has(.cp-popup-dialog-marker) button[aria-label="Close"]:hover {
            background: #b91c1c !important;
            color: #ffffff !important;
        }
        .st-key-cp_popup_apply_btn button {
            background: linear-gradient(135deg, #2f6f52 0%, #265c43 100%) !important;
            color: #f8fafc !important;
            border: 1px solid rgba(110, 185, 148, 0.50) !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 3px 10px rgba(2, 6, 23, 0.30) !important;
        }
        .st-key-cp_popup_apply_btn button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-cp_popup_close_bot_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            background-color: #dc2626 !important;
            color: #ffffff !important;
            border: 1.5px solid #f87171 !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 3px 10px rgba(185, 28, 28, 0.38) !important;
        }
        .st-key-cp_popup_close_bot_btn button p,
        .st-key-cp_popup_close_bot_btn button span {
            color: #ffffff !important;
        }
        .st-key-cp_popup_close_bot_btn button:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #991b1b 100%) !important;
            background-color: #b91c1c !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
            transform: translateY(-1px) !important;
        }
        /* Centered Confirmation Pop-up Overlay inside Pop-up Cost Plus Items */
        .st-key-cp_close_confirm_box {
            position: fixed !important;
            top: 50% !important;
            left: 50% !important;
            transform: translate(-50%, -50%) !important;
            z-index: 999999 !important;
            width: min(500px, 90vw) !important;
            background: linear-gradient(145deg, #1f1b24 0%, #261e26 52%, #181720 100%) !important;
            border: 1.5px solid rgba(196, 126, 134, 0.55) !important;
            outline: none !important;
            outline-offset: 0 !important;
            border-radius: 14px !important;
            padding: 20px 22px 18px 22px !important;
            box-shadow: 0 0 0 200vmax rgba(2, 6, 23, 0.72), 0 20px 56px rgba(0, 0, 0, 0.78) !important;
            pointer-events: auto !important;
        }
        .st-key-cp_confirm_close_yes_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fecaca !important;
            font-weight: 900 !important;
            border-radius: 10px !important;
            min-height: 42px !important;
            box-shadow: 0 4px 14px rgba(220, 38, 38, 0.45) !important;
        }
        .st-key-cp_confirm_close_cancel_btn button {
            background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #94a3b8 !important;
            font-weight: 900 !important;
            border-radius: 10px !important;
            min-height: 42px !important;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.45) !important;
        }
        </style><div class="cp-popup-dialog-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    with st.container(key="cost_plus_panel"):
        st.markdown(
            """<div class="cp-panel-hdr" style="margin-bottom:6px;">
                <div>
                    <div class="cp-panel-title">➕ Cost Plus Items</div>
                    <div class="cp-panel-sub">Add custom non-agreement / Cost Plus items — automatically merged into Work Order Items</div>
                </div>
                <span class="cp-panel-pill">Custom / Non-BOQ Items</span>
            </div>""",
            unsafe_allow_html=True,
        )

        with st.container(key="cp_top_controls_row"):
            cp_lbl_col, cp_num_col, cp_tot_col = st.columns([1.25, 0.95, 2.0], gap="small", vertical_alignment="center")
            with cp_lbl_col:
                st.markdown(
                    """<div dir="ltr" style="direction:ltr; width:100%; height:40px; display:flex; align-items:center;
                        justify-content:center; box-sizing:border-box; margin:0; padding:0 12px; border-radius:8px;
                        background:#065f46; border:1.5px solid #047857;
                        color:#ecfdf5; font-weight:900; font-size:0.88rem; white-space:nowrap;
                        box-shadow:0 3px 10px rgba(6, 95, 70, 0.22);">
                        🔢 Number of Cost Plus Items
                    </div>""",
                    unsafe_allow_html=True,
                )
            with cp_num_col:
                cost_plus_count = int(
                    st.number_input(
                        "Number of Cost Plus Items",
                        min_value=0,
                        max_value=50,
                        step=1,
                        key="cp_dlg_count",
                        label_visibility="collapsed",
                        help="Enter the number of Cost Plus items (0, 1, 2, 3...) to dynamically generate input rows below.",
                    )
                )
            with cp_tot_col:
                cp_tot_ph = st.empty()

        cp_items_live: List[Dict[str, Any]] = []
        cp_grand_total = 0.0
        _ai_click_req: Optional[tuple] = None

        if cost_plus_count > 0:
            with st.container(key="cp_items_inner_table"):
                st.markdown(
                    """<div dir="ltr" style="margin:0 0 8px 0; padding:7px 10px; border-radius:8px;
                        background:#1e293b;
                        border:1px solid rgba(148,163,184,0.30); display:grid;
                        grid-template-columns: 0.32fr 3.15fr 0.60fr 0.60fr 0.94fr 1.10fr 0.98fr 0.44fr;
                        gap:8px; align-items:center; text-align:center; font-size:0.78rem; font-weight:800;">
                        <span style="color:#cbd5e1;">#</span>
                        <span style="color:#bae6fd; text-align:left; padding-left:4px;">Item Description</span>
                        <span style="color:#cbd5e1;">T / C</span>
                        <span style="color:#cbd5e1;">Unit</span>
                        <span style="color:#cbd5e1;">Quantity</span>
                        <span style="color:#cbd5e1;">Unit Cost / Rate</span>
                        <span style="color:#a7f3d0;">Total (EGP)</span>
                        <span style="color:#dfb8bc;">✕</span>
                    </div>""",
                    unsafe_allow_html=True,
                )

                for cp_i in range(1, cost_plus_count + 1):
                    r_c1, r_c2, r_cai, r_c3, r_c4, r_c5, r_c6, r_c7 = st.columns(
                        [0.32, 3.15, 0.60, 0.60, 0.94, 1.10, 0.98, 0.44],
                        gap="small",
                        vertical_alignment="top",
                    )
                    with r_c1:
                        st.markdown(
                            f"""<div style="height:38px; display:flex; align-items:center; justify-content:center;
                                font-weight:900; color:#fbbf24; font-size:0.92rem; margin:0; padding:0;">
                                {cp_i}
                            </div>""",
                            unsafe_allow_html=True,
                        )
                    with r_c2:
                        cp_desc = st.text_area(
                            f"CP_DESC_{cp_i}",
                            key=f"cp_dlg_desc_{cp_i}",
                            height=68,
                            label_visibility="collapsed",
                            placeholder=f"Cost Plus Item #{cp_i} description (Arabic / English)...",
                        )
                    with r_cai:
                        b_t_col, b_c_col = st.columns(2, gap="small", vertical_alignment="top")
                        with b_t_col:
                            if st.button(
                                "T",
                                key=f"cp_ai_t_{cp_i}",
                                help="Translate Arabic description to English (3 proposals)",
                                **_BTN_STRETCH_KWARGS,
                            ):
                                _ai_click_req = (cp_i, "translate")
                        with b_c_col:
                            if st.button(
                                "C",
                                key=f"cp_ai_c_{cp_i}",
                                help="Correct & refine description (3 proposals in the same language: Arabic or English)",
                                **_BTN_STRETCH_KWARGS,
                            ):
                                _ai_click_req = (cp_i, "refine")
                    with r_c3:
                        _u_key = f"cp_dlg_unit_{cp_i}"
                        if _u_key in st.session_state and st.session_state[_u_key] in _LEGACY_UNIT_MAP:
                            st.session_state[_u_key] = _LEGACY_UNIT_MAP[st.session_state[_u_key]]
                        _cp_unit_opts = list(COST_PLUS_UNIT_OPTIONS)
                        if _u_key in st.session_state and st.session_state[_u_key] not in _cp_unit_opts:
                            _cur_u_val = clean_cell_str(st.session_state[_u_key])
                            if _cur_u_val and _cur_u_val != "—":
                                _cp_unit_opts.insert(0, _cur_u_val)
                            else:
                                st.session_state[_u_key] = _cp_unit_opts[0]
                        cp_unit = st.selectbox(
                            f"CP_UNIT_{cp_i}",
                            options=_cp_unit_opts,
                            key=_u_key,
                            label_visibility="collapsed",
                        )
                    with r_c4:
                        cp_qty = float(
                            st.number_input(
                                f"CP_QTY_{cp_i}",
                                min_value=0.0,
                                step=1.0,
                                format="%.2f",
                                key=f"cp_dlg_qty_{cp_i}",
                                label_visibility="collapsed",
                            )
                        )
                    with r_c5:
                        cp_rate = float(
                            st.number_input(
                                f"CP_RATE_{cp_i}",
                                min_value=0.0,
                                step=10.0,
                                format="%.2f",
                                key=f"cp_dlg_rate_{cp_i}",
                                label_visibility="collapsed",
                            )
                        )
                    cp_row_total = round(cp_qty * cp_rate, 2)
                    cp_grand_total += cp_row_total
                    with r_c6:
                        st.markdown(
                            f"""<div dir="ltr" style="height:38px; display:flex; align-items:center; justify-content:center;
                                box-sizing:border-box; margin:0; padding:0 6px; border-radius:7px;
                                background:rgba(16,185,129,0.16); border:1px solid rgba(52,211,153,0.55);
                                color:#34d399; font-weight:900; font-size:0.86rem;">
                                {cp_row_total:,.2f}
                            </div>""",
                            unsafe_allow_html=True,
                        )
                    with r_c7:
                        st.button(
                            "✕",
                            key=f"delete_cost_plus_{cp_i}",
                            help=f"حذف البند رقم {cp_i}",
                            on_click=_request_delete_cost_plus,
                            args=(cp_i,),
                            **_BTN_STRETCH_KWARGS,
                        )
                    cp_items_live.append(
                        {
                            "index": cp_i,
                            "Description": str(cp_desc or "").strip(),
                            "Unit": str(cp_unit or "").strip(),
                            "Quantity": round(cp_qty, 2),
                            "Unit_Cost": round(cp_rate, 2),
                            "Total": cp_row_total,
                        }
                    )

            _cp_desc_sig = hashlib.md5(
                "||".join(str(it.get("Description", "")) for it in cp_items_live).encode("utf-8")
            ).hexdigest()[:10]
            render_html_iframe(
                f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
                <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
                <script>
                /* cp_desc_sig:{_cp_desc_sig} */
                (function() {{
                  try {{
                    var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
                    function resizeTA(ta) {{
                      if (!ta) return;
                      ta.style.minHeight = '38px';
                      ta.style.maxHeight = 'none';
                      ta.style.overflowY = 'hidden';
                      ta.style.height = '0px';
                      var nextH = Math.max(38, ta.scrollHeight + 4);
                      ta.style.height = nextH + 'px';
                      var wrap = ta.closest('div[data-baseweb="textarea"]');
                      if (wrap) {{
                        wrap.style.minHeight = '38px';
                        wrap.style.maxHeight = 'none';
                        wrap.style.height = 'auto';
                      }}
                      var baseIn = ta.closest('div[data-baseweb="base-input"]');
                      if (baseIn) {{
                        baseIn.style.minHeight = '38px';
                        baseIn.style.maxHeight = 'none';
                        baseIn.style.height = 'auto';
                      }}
                    }}
                    function bindAll() {{
                      var tas = pDoc.querySelectorAll('textarea[aria-label^="CP_DESC_"]');
                      tas.forEach(function(ta) {{
                        resizeTA(ta);
                        if (!ta.dataset.cpAutogrowBound) {{
                          ta.dataset.cpAutogrowBound = '1';
                          ta.addEventListener('input', function() {{ resizeTA(ta); }});
                          ta.addEventListener('change', function() {{ resizeTA(ta); }});
                          ta.addEventListener('keyup', function() {{ resizeTA(ta); }});
                        }}
                      }});
                    }}
                    bindAll();
                    setTimeout(bindAll, 80);
                    setTimeout(bindAll, 240);
                    setTimeout(bindAll, 550);
                  }} catch (e) {{}}
                }})();
                </script></body></html>""",
                height=0,
                scrolling=False,
            )

        # Persist canonical list immediately so closing via X or Apply never loses entries
        st.session_state[_cp_store_key] = cp_items_live
        if not _is_mgr_cp_mode:
            st.session_state["agr_cost_plus_count"] = cost_plus_count

        cp_tot_ph.markdown(
            f"""<div dir="ltr" style="direction:ltr; width:100%; height:40px; display:flex; align-items:center;
                justify-content:center; box-sizing:border-box; margin:0; padding:0 14px; border-radius:8px;
                background:#065f46; border:1.5px solid #047857;
                color:#ecfdf5; font-weight:800; font-size:0.88rem; text-align:center;
                box-shadow:0 3px 10px rgba(6, 95, 70, 0.22);">
                Cost Plus Total ({cost_plus_count} item{'s' if cost_plus_count != 1 else ''}): {cp_grand_total:,.2f} EGP
            </div>""",
            unsafe_allow_html=True,
        )

        if _ai_click_req is not None:
            st.session_state["_agr_trigger_cp_ai"] = _ai_click_req
            st.rerun()

        _cp_bot_l, _cp_bot_close, _cp_bot_apply, _cp_bot_r = st.columns([1.0, 1.2, 1.8, 1.0], gap="small")
        with _cp_bot_apply:
            if st.button(
                "✅ إضافة وإغلاق (Apply & Close)",
                key="cp_popup_apply_btn",
                width="stretch",
            ):
                st.session_state["cp_popup_confirm_close"] = False
                _missing_rows: List[str] = []
                for _it in cp_items_live:
                    _r_num = int(_it.get("index", 0) or 0)
                    _r_miss: List[str] = []
                    if not str(_it.get("Description") or "").strip():
                        _r_miss.append("Item Description (وصف البند)")
                    if round(clean_float(_it.get("Quantity", 0.0), 0.0), 2) <= 0.0:
                        _r_miss.append("Quantity (الكمية > 0)")
                    if round(clean_float(_it.get("Unit_Cost", 0.0), 0.0), 2) <= 0.0:
                        _r_miss.append("Unit Cost / Rate (سعر الوحدة > 0)")
                    if _r_miss:
                        _missing_rows.append(f"• Item #{_r_num}: " + " ، ".join(_r_miss))

                if _missing_rows:
                    play_warning_sound(force=True)
                    _val_nonce = int(time.time() * 1000)
                    _missing_json = json.dumps(_missing_rows, ensure_ascii=False)
                    render_html_iframe(
                        f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
                        <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
                        <script>
                        /* cp_val_nonce:{_val_nonce} */
                        (function() {{
                          try {{
                            var targetDoc = (window.parent && window.parent.document) ? window.parent.document : document;
                            var MODAL_ID = 'cp-popup-validation-modal';
                            var existing = targetDoc.getElementById(MODAL_ID);
                            if (existing) existing.remove();

                            var openDialogHost =
                              targetDoc.querySelector('[data-testid="stDialog"] [role="dialog"]')
                              || targetDoc.querySelector('[role="dialog"]');
                            var mountHost = openDialogHost || targetDoc.body;

                            var backdrop = targetDoc.createElement('div');
                            backdrop.id = MODAL_ID;
                            backdrop.style.cssText =
                              'position:fixed;inset:0;background:rgba(2,6,23,0.76);backdrop-filter:blur(4px);' +
                              'z-index:9999999;pointer-events:auto;display:flex;align-items:center;justify-content:center;padding:18px;' +
                              'font-family:Segoe UI,Cairo,Tahoma,sans-serif;';

                            var card = targetDoc.createElement('div');
                            card.style.cssText =
                              'width:100%;max-width:560px;background:linear-gradient(145deg,#dc3545 0%,#991b1b 100%);' +
                              'border:2.5px solid #fca5a5;border-radius:16px;padding:24px 26px;' +
                              'box-shadow:0 24px 64px rgba(220,53,69,0.62),0 0 0 1px rgba(254,202,202,0.32);' +
                              'color:#ffffff;text-align:center;pointer-events:auto;';

                            var iconEl = targetDoc.createElement('div');
                            iconEl.style.cssText = 'font-size:2.1rem;line-height:1;margin-bottom:8px;';
                            iconEl.textContent = '⚠️';

                            var titleEl = targetDoc.createElement('div');
                            titleEl.style.cssText = 'font-size:1.15rem;font-weight:900;color:#fef2f2;margin-bottom:10px;';
                            titleEl.textContent = 'Validation Required — بيانات ناقصة في Cost Plus Items';

                            var subEl = targetDoc.createElement('div');
                            subEl.setAttribute('dir', 'rtl');
                            subEl.style.cssText = 'font-size:0.98rem;font-weight:800;color:#ffffff;margin-bottom:12px;line-height:1.6;';
                            subEl.textContent = 'يرجى استكمال جميع الحقول المطلوبة (وصف البند + الكمية + سعر الوحدة) قبل الإضافة والإغلاق:';

                            var listBox = targetDoc.createElement('div');
                            listBox.setAttribute('dir', 'auto');
                            listBox.style.cssText =
                              'background:rgba(0,0,0,0.28);border:1.5px solid rgba(254,202,202,0.45);' +
                              'border-radius:10px;padding:12px 14px;margin-bottom:18px;text-align:left;max-height:240px;overflow-y:auto;';

                            var rows = {_missing_json};
                            rows.forEach(function(line) {{
                              var rowDiv = targetDoc.createElement('div');
                              rowDiv.style.cssText = 'font-size:0.92rem;font-weight:800;color:#fef08a;line-height:1.65;margin-bottom:4px;';
                              rowDiv.textContent = line;
                              listBox.appendChild(rowDiv);
                            }});

                            var okBtn = targetDoc.createElement('button');
                            okBtn.type = 'button';
                            okBtn.textContent = 'OK / موافق';
                            okBtn.style.cssText =
                              'min-width:170px;padding:10px 26px;border-radius:10px;border:1.5px solid #ffffff;' +
                              'background:rgba(15,23,42,0.90);color:#ffffff;font-size:1rem;font-weight:900;' +
                              'cursor:pointer;pointer-events:auto;box-shadow:0 6px 18px rgba(0,0,0,0.38);';

                            function onKeyDown(ev) {{
                              if (ev.key === 'Escape' || ev.key === 'Enter') {{
                                ev.preventDefault();
                                ev.stopPropagation();
                                closeModal();
                              }}
                            }}
                            function closeModal() {{
                              try {{ targetDoc.removeEventListener('keydown', onKeyDown, true); }} catch (e) {{}}
                              try {{ backdrop.remove(); }} catch (e) {{}}
                            }}

                            targetDoc.addEventListener('keydown', onKeyDown, true);
                            okBtn.addEventListener('click', function(ev) {{
                              ev.preventDefault();
                              ev.stopPropagation();
                              closeModal();
                            }});
                            backdrop.addEventListener('click', function(ev) {{
                              ev.stopPropagation();
                              if (ev.target === backdrop) closeModal();
                            }});

                            card.appendChild(iconEl);
                            card.appendChild(titleEl);
                            card.appendChild(subEl);
                            card.appendChild(listBox);
                            card.appendChild(okBtn);
                            backdrop.appendChild(card);
                            mountHost.appendChild(backdrop);
                            setTimeout(function() {{ try {{ okBtn.focus(); }} catch (e) {{}} }}, 30);
                          }} catch (e) {{}}
                        }})();
                        </script></body></html>""",
                        height=0,
                        scrolling=False,
                    )
                else:
                    if _is_mgr_cp_mode:
                        _mgr_wo_id = str(st.session_state.get("manager_edit_wo_id") or "").strip()
                        ok_cp, added_cp_cnt = _append_cost_plus_items_to_manager_wo(_mgr_wo_id, cp_items_live)
                        st.session_state["mgr_cp_popup_items"] = []
                        st.session_state["cp_popup_target_mode"] = "create"
                        st.session_state["_cp_dlg_force_rehydrate"] = True
                        st.session_state["_cp_dlg_open_snapshot"] = None
                        st.session_state["cp_popup_confirm_close"] = False
                        st.session_state["show_cost_plus_modal"] = False
                        st.session_state["_agr_pin_wo_mgr_scroll"] = True
                        if ok_cp and added_cp_cnt > 0:
                            show_success_banner(
                                f"تم إضافة {added_cp_cnt} بند Cost Plus إلى أمر الشغل بنجاح",
                                scope="screen",
                            )
                        st.rerun()
                    st.session_state["_cp_dlg_open_snapshot"] = None
                    st.session_state["cp_popup_confirm_close"] = False
                    st.session_state["show_cost_plus_modal"] = False
                    st.rerun()
        with _cp_bot_close:
            if st.button(
                "✖️ إغلاق (Close)",
                key="cp_popup_close_bot_btn",
                help="إغلاق نافذة Cost Plus Items",
                width="stretch",
            ):
                st.session_state["cp_popup_confirm_close"] = True
                st.session_state["play_cp_close_confirm_beep"] = True
                st.rerun()

        if st.session_state.get("cp_popup_confirm_close", False):
            if st.session_state.pop("play_cp_close_confirm_beep", False):
                play_warning_sound(force=True)
            with st.container(key="cp_close_confirm_box"):
                st.markdown(
                    """<div dir="rtl" style="text-align:center; color:#ffffff; padding:4px 2px 14px 2px;">
                        <div style="font-size:2rem; line-height:1; margin-bottom:8px;">⚠️</div>
                        <div style="font-size:1.14rem; font-weight:900; color:#fef2f2; margin-bottom:10px;">
                            تأكيد الإغلاق — Confirm Close
                        </div>
                        <div style="background:rgba(0,0,0,0.28); border:1.5px solid rgba(254,202,202,0.45);
                            border-radius:10px; padding:12px 14px;">
                            <div style="font-size:1.06rem; font-weight:900; color:#fef08a; line-height:1.7; margin-bottom:4px;">
                                لم يتم إضافة البنود، هل تريد الإغلاق؟
                            </div>
                            <div dir="ltr" style="font-size:0.90rem; font-weight:700; color:#fee2e2;">
                                Items have not been added. Do you want to close?
                            </div>
                        </div>
                    </div>""",
                    unsafe_allow_html=True,
                )
                _cf_c1, _cf_c2 = st.columns(2, gap="small")
                with _cf_c1:
                    if st.button(
                        "✅ نعم، إغلاق (Close)",
                        key="cp_confirm_close_yes_btn",
                        width="stretch",
                    ):
                        if _is_mgr_cp_mode:
                            st.session_state["mgr_cp_popup_items"] = []
                            st.session_state["cp_popup_target_mode"] = "create"
                            st.session_state["_agr_pin_wo_mgr_scroll"] = True
                        else:
                            _snap = st.session_state.get("_cp_dlg_open_snapshot")
                            if isinstance(_snap, list):
                                st.session_state["agr_cost_plus_items"] = copy.deepcopy(_snap)
                                st.session_state["agr_cost_plus_count"] = len(_snap)
                        st.session_state["_cp_dlg_open_snapshot"] = None
                        st.session_state["_cp_dlg_force_rehydrate"] = True
                        st.session_state["cp_popup_confirm_close"] = False
                        st.session_state["show_cost_plus_modal"] = False
                        st.rerun()
                with _cf_c2:
                    if st.button(
                        "عودة لاضافة بنود Back↩️",
                        key="cp_confirm_close_cancel_btn",
                        width="stretch",
                    ):
                        st.session_state["cp_popup_confirm_close"] = False
                        st.rerun()


def _dismiss_import_json_confirm_modal() -> None:
    """Cancel pending JSON import confirmation modal."""
    st.session_state["agr_wo_mgr_pending_import"] = None
    st.session_state["play_import_confirm_beep"] = False


@st.dialog(
    "⚠️ تأكيد عملية استيراد ملف JSON",
    width="small",
    dismissible=True,
    on_dismiss=_dismiss_import_json_confirm_modal,
)
def _show_import_json_confirm_dialog() -> None:
    """Confirmation dialog (with whistle sound) before executing Merge Backup or Replace All."""
    pending = st.session_state.get("agr_wo_mgr_pending_import")
    if not isinstance(pending, dict):
        st.rerun()
        return

    mode_key = "replace" if str(pending.get("mode")) == "replace" else "merge"
    parsed_recs = list(pending.get("parsed_recs") or [])
    parsed_projs = list(pending.get("parsed_projs") or [])
    fname = html.escape(str(pending.get("file_name") or "backup.json"))
    uploader_ver = int(pending.get("uploader_ver") or 0)

    is_replace = mode_key == "replace"
    bg_grad = "linear-gradient(145deg, #dc2626 0%, #991b1b 100%)"
    border_col = "#fca5a5"

    st.markdown(
        f"""<style>
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) {{
            background: {bg_grad} !important;
            border: 2.5px solid {border_col} !important;
            border-radius: 16px !important;
            box-shadow: 0 24px 64px rgba(0, 0, 0, 0.55) !important;
            color: #ffffff !important;
            direction: rtl !important;
            text-align: right !important;
        }}
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) [data-testid="stDialogHeader"],
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) h1,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) h2,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) h3,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) p {{
            color: #ffffff !important;
            font-weight: 800 !important;
        }}
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) button[aria-label="Close"] {{
            color: #ffffff !important;
        }}
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-import-confirm-marker) [data-testid="stElementContainer"]:has(.wo-import-confirm-marker) {{
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }}
        .st-key-wo_import_confirm_ok_btn button {{
            background: linear-gradient(135deg, #dc2626 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            border-radius: 10px !important;
            font-weight: 900 !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.35) !important;
        }}
        .st-key-wo_import_confirm_ok_btn button:hover {{
            background: linear-gradient(135deg, #b91c1c 0%, #7f1d1d 100%) !important;
            color: #ffffff !important;
            filter: brightness(1.08) !important;
        }}
        .st-key-wo_import_confirm_ok_btn button p,
        .st-key-wo_import_confirm_ok_btn button span {{
            color: #ffffff !important;
            font-weight: 900 !important;
        }}
        .st-key-wo_import_confirm_cancel_btn button {{
            background: #0f172a !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255,255,255,0.8) !important;
            border-radius: 10px !important;
            font-weight: 800 !important;
            min-height: 42px !important;
        }}
        </style><div class="wo-import-confirm-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    if is_replace:
        main_msg = "⚠️ تحذير: سيتم استبدال جميع أوامر العمل والمشروعات المحفوظة حالياً بالكامل ببيانات الملف المستورد!"
        sub_msg = "هذا الإجراء سيقوم بحذف القائمة الحالية واستبدالها بالكامل بمحتويات ملف الـ JSON. هل أنت متأكد من الاستبدال؟"
        confirm_lbl = "♻️ تأكيد الاستبدال الكامل"
    else:
        main_msg = "🔀 سيتم دمج الملفين الحالي والمصدر لجميع المشروعات"
        sub_msg = "سيتم الاحتفاظ بأوامر العمل والمشروعات الحالية ودمج البيانات الجديدة معها (وفي حال تكرار رقم أمر عمل سيتم أرشفة القديم تلقائياً). هل تريد المتابعة؟"
        confirm_lbl = "✅ تأكيد الدمج"

    st.markdown(
        f"""<div dir="rtl" style="padding:12px 14px; border-radius:10px;
            background:rgba(0,0,0,0.24); border:1.5px solid rgba(255,255,255,0.35);
            margin-bottom:12px; text-align:right; line-height:1.65;">
            <div style="font-size:1.05rem; font-weight:900; color:#ffffff; margin-bottom:6px;">{main_msg}</div>
            <div style="font-size:0.88rem; font-weight:700; color:#fef3c7; margin-bottom:8px;">{sub_msg}</div>
            <div style="font-size:0.82rem; font-weight:700; color:#e2e8f0;">
                📄 الملف: <strong>{fname}</strong> &nbsp;|&nbsp; 📦 {format_int(len(parsed_recs))} أمر عمل &nbsp;|&nbsp; 🏗️ {format_int(len(parsed_projs))} مشروع
            </div>
        </div>""",
        unsafe_allow_html=True,
    )

    c_ok, c_cancel = st.columns(2, gap="small")
    with c_ok:
        if st.button(confirm_lbl, key="wo_import_confirm_ok_btn", **_BTN_STRETCH_KWARGS):
            cur_hist = get_wo_history()
            merged_hist, added_n, archived_n = merge_wo_histories(
                cur_hist, parsed_recs, mode=mode_key
            )
            parsed_afes = pending.get("parsed_afes") if isinstance(pending.get("parsed_afes"), dict) else {}
            if mode_key == "replace":
                merged_projs = normalize_project_names(
                    parsed_projs + extract_projects_from_history(merged_hist)
                )
                merged_afes = normalize_project_afes(parsed_afes, valid_projects=merged_projs)
            else:
                merged_projs = normalize_project_names(
                    get_projects_list() + parsed_projs + extract_projects_from_history(merged_hist)
                )
                combined_afes = get_projects_afe_map()
                combined_afes.update(parsed_afes)
                merged_afes = normalize_project_afes(combined_afes, valid_projects=merged_projs)
            st.session_state["agr_project_afes"] = merged_afes
            persist_projects_list(merged_projs)
            persist_wo_history(merged_hist)
            st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(merged_hist)
            st.session_state["agr_wo_mgr_restore_uploader_ver"] = uploader_ver + 1
            st.session_state["agr_wo_mgr_pending_import"] = None
            st.session_state["play_import_confirm_beep"] = False
            if mode_key == "replace":
                _imp_msg = f"تم استبدال واستعادة {format_int(len(merged_hist))} أمر عمل و{format_int(len(merged_projs))} مشروع بنجاح"
                st.session_state["agr_wo_mgr_notice"] = f"✅ {_imp_msg}"
                show_success_banner(_imp_msg, scope="screen")
            else:
                _imp_msg = f"تم دمج النسخة الاحتياطية بنجاح ({format_int(added_n)} جديد، الإجمالي {format_int(len(merged_hist))} أمر عمل)"
                st.session_state["agr_wo_mgr_notice"] = f"✅ {_imp_msg}"
                show_success_banner(_imp_msg, scope="screen")
            st.rerun()
    with c_cancel:
        if st.button("✖️ إلغاء", key="wo_import_confirm_cancel_btn", **_BTN_STRETCH_KWARGS):
            st.session_state["agr_wo_mgr_pending_import"] = None
            st.session_state["play_import_confirm_beep"] = False
            st.rerun()


_RESET_CONFIRM_PHRASE_DISPLAY = "yes i am sure please delete"
_RESET_CONFIRM_PHRASE_COMPACT = "yesiamsurepleasedelete"


def _matches_reset_confirm_phrase(raw_text: Any) -> bool:
    """Case-insensitive, whitespace-tolerant matcher for the delete confirmation phrase."""
    compact = re.sub(r"\s+", "", str(raw_text or "")).lower()
    return compact == _RESET_CONFIRM_PHRASE_COMPACT


def _dismiss_reset_device_data_modal() -> None:
    """Close the Delete/Reset Device Data confirmation modal cleanly."""
    st.session_state["agr_wo_mgr_pending_reset_mode"] = ""
    st.session_state["play_reset_confirm_beep"] = False
    st.session_state.pop("wo_reset_confirm_phrase_input", None)


@st.dialog(
    "⚠️ تأكيد الحذف النهائي — Confirm Permanent Delete",
    width="small",
    dismissible=True,
    on_dismiss=_dismiss_reset_device_data_modal,
)
def _show_reset_device_data_dialog() -> None:
    """
    Centered red confirmation modal requiring the user to type
    'yes i am sure please delete' (case-insensitive, ignoring any spaces)
    before clearing Work Orders only or performing a Full Device Reset.
    """
    reset_mode = str(st.session_state.get("agr_wo_mgr_pending_reset_mode") or "").strip()
    if reset_mode not in ("wos_only", "full_reset"):
        st.rerun()
        return

    is_full = (reset_mode == "full_reset")
    cur_hist = get_wo_history()
    cur_projs = get_projects_list()

    st.markdown(
        """<style>
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) {
            background: linear-gradient(145deg, #b91c1c 0%, #7f1d1d 100%) !important;
            border: 2.5px solid #fca5a5 !important;
            border-radius: 16px !important;
            box-shadow: 0 24px 64px rgba(0, 0, 0, 0.58) !important;
            color: #ffffff !important;
            direction: rtl !important;
            text-align: right !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) [data-testid="stDialogHeader"],
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) h1,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) h2,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) h3,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) p,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) label {
            color: #ffffff !important;
            font-weight: 800 !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) button[aria-label="Close"] {
            color: #ffffff !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) [data-testid="stElementContainer"]:has(.wo-reset-confirm-marker) {
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-reset-confirm-marker) input {
            background: #ffffff !important;
            color: #0f172a !important;
            font-weight: 800 !important;
            direction: ltr !important;
            text-align: left !important;
        }
        .st-key-wo_reset_confirm_ok_btn button:not(:disabled) {
            background: linear-gradient(135deg, #dc2626 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            border-radius: 10px !important;
            font-weight: 900 !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-wo_reset_confirm_ok_btn button:disabled {
            background: rgba(15, 23, 42, 0.45) !important;
            color: rgba(255, 255, 255, 0.55) !important;
            border: 1.5px solid rgba(255, 255, 255, 0.35) !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            cursor: not-allowed !important;
        }
        .st-key-wo_reset_confirm_cancel_btn button {
            background: #0f172a !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255, 255, 255, 0.85) !important;
            border-radius: 10px !important;
            font-weight: 800 !important;
            min-height: 44px !important;
        }
        </style><div class="wo-reset-confirm-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    if is_full:
        main_msg = "💣 تحذير: إعادة ضبط كاملة — سيتم مسح جميع أوامر الشغل + المشاريع + الـ AFE + المقاولين نهائياً!"
        sub_msg = "سيتم تفريغ جميع البيانات المحفوظة على هذا الجهاز للبدء من الصفر (دون المساس بجدول الاتفاقية). يُنصح بأخذ نسخة احتياطية JSON قبل المتابعة."
        confirm_lbl = "💣 تأكيد إعادة الضبط الكاملة"
        scope_stats = f"📦 {format_int(len(cur_hist))} أمر شغل &nbsp;|&nbsp; 🏗️ {format_int(len(cur_projs))} مشروع"
    else:
        main_msg = "🗑️ تحذير: سيتم مسح جميع أوامر الشغل المحفوظة على هذا الجهاز نهائياً!"
        sub_msg = "سيتم الإبقاء على أسماء المشاريع والـ AFE والمقاولين كما هي دون حذف. يُنصح بأخذ نسخة احتياطية JSON قبل المتابعة."
        confirm_lbl = "🗑️ تأكيد مسح أوامر الشغل فقط"
        scope_stats = f"📦 {format_int(len(cur_hist))} أمر شغل سيتم حذفها &nbsp;|&nbsp; 🏗️ {format_int(len(cur_projs))} مشروع (سيتم الإبقاء عليها)"

    st.markdown(
        f"""<div dir="rtl" style="padding:12px 14px; border-radius:10px;
            background:rgba(0,0,0,0.26); border:1.5px solid rgba(255,255,255,0.35);
            margin-bottom:10px; text-align:right; line-height:1.65;">
            <div style="font-size:1.02rem; font-weight:900; color:#ffffff; margin-bottom:6px;">{main_msg}</div>
            <div style="font-size:0.86rem; font-weight:700; color:#fef3c7; margin-bottom:8px;">{sub_msg}</div>
            <div style="font-size:0.82rem; font-weight:700; color:#e2e8f0;">{scope_stats}</div>
        </div>
        <div dir="rtl" style="margin-bottom:6px; font-size:0.86rem; font-weight:800; color:#fef08a;">
            لتأكيد الحذف النهائي، اكتب العبارة التالية (حروف كبيرة أو صغيرة وبأي مسافات):
        </div>
        <div dir="ltr" style="padding:7px 12px; margin-bottom:8px; border-radius:8px;
            background:rgba(15,23,42,0.72); border:1.5px dashed #fde047;
            text-align:center; font-family:Consolas,monospace; font-size:0.95rem;
            font-weight:900; color:#fde047; letter-spacing:0.02em; user-select:all;">
            {_RESET_CONFIRM_PHRASE_DISPLAY}
        </div>""",
        unsafe_allow_html=True,
    )

    typed_phrase = st.text_input(
        "عبارة التأكيد:",
        key="wo_reset_confirm_phrase_input",
        placeholder=_RESET_CONFIRM_PHRASE_DISPLAY,
        label_visibility="collapsed",
    )
    is_phrase_ok = _matches_reset_confirm_phrase(typed_phrase)

    if typed_phrase and not is_phrase_ok:
        st.markdown(
            '<div dir="rtl" style="font-size:0.80rem; font-weight:800; color:#fde68a; margin:-4px 0 8px 0;">'
            '⚠️ العبارة غير مطابقة بعد — يرجى كتابة: <span dir="ltr">yes i am sure please delete</span>'
            '</div>',
            unsafe_allow_html=True,
        )
    elif is_phrase_ok:
        st.markdown(
            '<div dir="rtl" style="font-size:0.82rem; font-weight:900; color:#86efac; margin:-4px 0 8px 0;">'
            '✅ تم التحقق من عبارة التأكيد — يمكنك الآن الضغط على زر التأكيد.'
            '</div>',
            unsafe_allow_html=True,
        )

    rc_cancel, rc_ok = st.columns(2, gap="small")
    with rc_cancel:
        if st.button("✖️ إلغاء", key="wo_reset_confirm_cancel_btn", **_BTN_STRETCH_KWARGS):
            _dismiss_reset_device_data_modal()
            st.rerun()
    with rc_ok:
        if st.button(
            confirm_lbl,
            key="wo_reset_confirm_ok_btn",
            disabled=not is_phrase_ok,
            **_BTN_STRETCH_KWARGS,
        ):
            if not is_phrase_ok:
                st.rerun()
            _exit_manager_qty_edit_mode()
            persist_wo_history([])
            st.session_state["agr_last_wo"] = None
            st.session_state["opened_wo_key"] = None
            st.session_state["_agr_reset_wo_mgr_select"] = True
            st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number([])
            st.session_state["agr_wo_mgr_preview_rec"] = None
            st.session_state["agr_wo_mgr_pending_del_rec"] = None
            st.session_state["agr_wo_copy_panel_open"] = False
            if is_full:
                persist_projects_list([])
                persist_project_afes({})
                persist_project_contractors({})
                st.session_state["_agr_pending_project_site_val"] = ""
                _done_msg = "تمت إعادة الضبط الكاملة بنجاح — تم مسح جميع أوامر الشغل والمشاريع والـ AFE والمقاولين"
            else:
                _done_msg = "تم مسح جميع أوامر الشغل بنجاح مع الإبقاء على أسماء المشاريع والـ AFE والمقاولين"

            _dismiss_reset_device_data_modal()
            st.session_state["agr_wo_mgr_notice"] = f"✅ {_done_msg}"
            show_success_banner(_done_msg, scope="screen")
            st.rerun()


# ═════════════════════════════════════════════════════════════════════════════
# Projects / Sites Master List Manager Modal (Add / Rename / Delete)
# ═════════════════════════════════════════════════════════════════════════════

_PROJECT_NONE_OPTION = "لم يتم اختيار مشروع"
_WO_TYPE_NONE_OPTION = "لم يتم اختيار نوع"
_WO_TYPE_OPTIONS: List[str] = [_WO_TYPE_NONE_OPTION, "Civil", "Mechanical", "Electrical"]
_PROJ_MGR_NONE_OPTION = "لم يتم اختيار اسم مشروع"
_PROJECT_FILTER_ALL = "الكل (All Projects)"


def _dismiss_projects_manager_modal() -> None:
    """Close the Projects / Sites Manager modal and clear pending alerts/confirmations."""
    st.session_state["agr_projects_mgr_open"] = False
    st.session_state["agr_proj_pending_del_name"] = ""
    st.session_state["agr_proj_pending_add"] = None
    st.session_state["agr_proj_pending_edit"] = None
    st.session_state["agr_proj_confirm_exit"] = False
    st.session_state["play_exit_proj_beep"] = False
    st.session_state["play_delete_proj_beep"] = False
    st.session_state["play_add_proj_beep"] = False
    st.session_state["play_edit_proj_beep"] = False
    st.session_state["agr_proj_dup_alert_name"] = ""
    st.session_state["agr_proj_dup_alert_key"] = ""
    st.session_state["agr_proj_val_alert"] = None
    st.session_state["_agr_pending_proj_edit_select"] = _PROJ_MGR_NONE_OPTION
    st.session_state["_agr_pending_proj_del_select"] = _PROJ_MGR_NONE_OPTION
    st.session_state["proj_mgmt_version"] = int(st.session_state.get("proj_mgmt_version", 0)) + 1


def _format_afe_input_cb(state_key: str) -> None:
    """Safely format an AFE text input with thousands separators (`#,##0.00`) on change."""
    raw_val = str(st.session_state.get(state_key, "") or "").strip()
    if not raw_val:
        return
    parsed = parse_afe_value(raw_val)
    if parsed is not None:
        st.session_state[state_key] = format_afe_value(parsed)


def _bind_project_name_auto_bidi(input_key: str, current_value: str) -> None:
    """
    Dynamically switch Project Name input direction & text alignment in real time as the user types:
    - English text -> LTR, left-aligned (cursor on the left)
    - Arabic text  -> RTL, right-aligned (cursor on the right)
    - Empty input  -> defaults to RTL / right-aligned inside the Arabic dialog
    """
    raw_txt = str(current_value or "")
    has_ar = bool(re.search(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]", raw_txt))
    has_en = bool(re.search(r"[A-Za-z]", raw_txt))
    if has_en and not has_ar:
        init_dir = "ltr"
    elif has_ar and not has_en:
        init_dir = "rtl"
    elif has_ar and has_en:
        init_dir = _detect_text_dir(raw_txt)
    else:
        init_dir = "rtl"
    init_align = "right" if init_dir == "rtl" else "left"
    key_json = json.dumps(str(input_key), ensure_ascii=False)
    sync_token = f"{input_key}_{init_dir}_{len(raw_txt)}"

    st.markdown(
        f"""<style>
        .st-key-{input_key} input {{
            direction: {init_dir} !important;
            text-align: {init_align} !important;
            unicode-bidi: isolate !important;
        }}
        </style>""",
        unsafe_allow_html=True,
    )
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- proj-bidi:{sync_token} -->
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var TARGET_KEY = {key_json};
        var AR_RE = /[\\u0600-\\u06FF\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF]/g;
        var EN_RE = /[A-Za-z]/g;

        function detectDir(val) {{
          var s = String(val || '');
          var arMatches = s.match(AR_RE);
          var enMatches = s.match(EN_RE);
          var arCnt = arMatches ? arMatches.length : 0;
          var enCnt = enMatches ? enMatches.length : 0;
          if (arCnt === 0 && enCnt === 0) return 'rtl';
          if (enCnt > arCnt) return 'ltr';
          return 'rtl';
        }}

        function applyDir(inp) {{
          if (!inp) return;
          var d = detectDir(inp.value);
          var align = (d === 'rtl') ? 'right' : 'left';
          inp.setAttribute('dir', d);
          inp.style.setProperty('direction', d, 'important');
          inp.style.setProperty('text-align', align, 'important');
          inp.style.setProperty('unicode-bidi', 'isolate', 'important');
        }}

        function attach() {{
          var inp = pDoc.querySelector('.st-key-' + TARGET_KEY + ' input');
          if (!inp) return false;
          applyDir(inp);
          if (inp.dataset.projBidiBound !== TARGET_KEY) {{
            inp.dataset.projBidiBound = TARGET_KEY;
            var handler = function() {{ applyDir(inp); }};
            inp.addEventListener('input', handler, false);
            inp.addEventListener('keyup', handler, false);
            inp.addEventListener('paste', function() {{ setTimeout(handler, 10); }}, false);
            inp.addEventListener('focus', handler, false);
          }}
          return true;
        }}

        if (!attach()) {{
          var tries = 0;
          var t = setInterval(function() {{
            tries++;
            if (attach() || tries > 25) clearInterval(t);
          }}, 60);
        }}
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(js_code, height=1, width=1, hidden=True)


def _bind_contractor_letters_bidi(input_key: str, current_value: str) -> None:
    """
    Restrict Contractor Name (`اسم المقاول`) to letters and spaces only (Arabic or English;
    no digits or symbols) AND dynamically switch direction & text alignment in real time:
    - English text -> LTR, left-aligned (cursor on the left)
    - Arabic text  -> RTL, right-aligned (cursor on the right)
    - Empty input  -> defaults to RTL / right-aligned inside the Arabic dialog
    """
    raw_txt = str(current_value or "")
    has_ar = bool(re.search(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]", raw_txt))
    has_en = bool(re.search(r"[A-Za-z]", raw_txt))
    if has_en and not has_ar:
        init_dir = "ltr"
    elif has_ar and not has_en:
        init_dir = "rtl"
    elif has_ar and has_en:
        init_dir = _detect_text_dir(raw_txt)
    else:
        init_dir = "rtl"
    init_align = "right" if init_dir == "rtl" else "left"
    key_json = json.dumps(str(input_key), ensure_ascii=False)
    sync_token = f"{input_key}_{init_dir}_{len(raw_txt)}"

    st.markdown(
        f"""<style>
        .st-key-{input_key} input {{
            direction: {init_dir} !important;
            text-align: {init_align} !important;
            unicode-bidi: isolate !important;
        }}
        </style>""",
        unsafe_allow_html=True,
    )
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- contractor-letters-bidi:{sync_token} -->
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var TARGET_KEY = {key_json};
        var AR_RE = /[\\u0600-\\u06FF\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF]/g;
        var EN_RE = /[A-Za-z]/g;
        var LETTER_SPACE_RE = /^[A-Za-z\\u0621-\\u063A\\u0641-\\u065F\\u0670-\\u06D3\\u06D5\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF\\s]+$/;
        var ALLOWED_KEYS = {{
          'Backspace': 1, 'Delete': 1, 'Tab': 1, 'Enter': 1, 'Escape': 1,
          'ArrowLeft': 1, 'ArrowRight': 1, 'ArrowUp': 1, 'ArrowDown': 1,
          'Home': 1, 'End': 1
        }};

        function detectDir(val) {{
          var s = String(val || '');
          var arMatches = s.match(AR_RE);
          var enMatches = s.match(EN_RE);
          var arCnt = arMatches ? arMatches.length : 0;
          var enCnt = enMatches ? enMatches.length : 0;
          if (arCnt === 0 && enCnt === 0) return 'rtl';
          if (enCnt > arCnt) return 'ltr';
          return 'rtl';
        }}

        function applyDir(inp) {{
          if (!inp) return;
          var d = detectDir(inp.value);
          var align = (d === 'rtl') ? 'right' : 'left';
          inp.setAttribute('dir', d);
          inp.style.setProperty('direction', d, 'important');
          inp.style.setProperty('text-align', align, 'important');
          inp.style.setProperty('unicode-bidi', 'isolate', 'important');
        }}

        function attach() {{
          var inp = pDoc.querySelector('.st-key-' + TARGET_KEY + ' input');
          if (!inp) return false;
          applyDir(inp);
          if (inp.dataset.contractorLettersBidiBound !== TARGET_KEY) {{
            inp.dataset.contractorLettersBidiBound = TARGET_KEY;
            var dirHandler = function() {{ applyDir(inp); }};
            inp.addEventListener('keydown', function(ev) {{
              if (ev.ctrlKey || ev.metaKey || ev.altKey) return;
              if (ALLOWED_KEYS[ev.key]) return;
              if (ev.key && ev.key.length === 1 && !LETTER_SPACE_RE.test(ev.key)) {{
                ev.preventDefault();
              }}
            }}, true);
            inp.addEventListener('beforeinput', function(ev) {{
              if (ev.inputType && ev.inputType.indexOf('insert') === 0 && ev.data) {{
                if (!LETTER_SPACE_RE.test(String(ev.data))) {{
                  ev.preventDefault();
                }}
              }}
            }}, true);
            inp.addEventListener('paste', function(ev) {{
              var clip = (ev.clipboardData || window.clipboardData);
              var txt = clip ? String(clip.getData('text') || '') : '';
              if (txt && !LETTER_SPACE_RE.test(txt)) {{
                ev.preventDefault();
              }} else {{
                setTimeout(dirHandler, 10);
              }}
            }}, true);
            inp.addEventListener('input', dirHandler, false);
            inp.addEventListener('keyup', dirHandler, false);
            inp.addEventListener('focus', dirHandler, false);
          }}
          return true;
        }}

        if (!attach()) {{
          var tries = 0;
          var t = setInterval(function() {{
            tries++;
            if (attach() || tries > 25) clearInterval(t);
          }}, 60);
        }}
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(js_code, height=1, width=1, hidden=True)


def _bind_actual_val_numeric_only_input(input_key: str) -> None:
    """
    Restrict the Actual Work Order Value input field to numeric characters only
    (digits, at most one decimal point, and optional thousands commas on paste;
    strictly no letters or other symbols) in real time on keydown / beforeinput / paste.
    """
    key_json = json.dumps(str(input_key), ensure_ascii=False)
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- actual-val-numeric:{input_key} -->
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var TARGET_KEY = {key_json};
        var CHAR_OK_RE = /^[0-9\\u0660-\\u0669\\u06F0-\\u06F9.,\\u066B\\u066C]+$/;
        var DEC_CHAR_RE = /^[.\\u066B]$/;
        var ALLOWED_KEYS = {{
          'Backspace': 1, 'Delete': 1, 'Tab': 1, 'Enter': 1, 'Escape': 1,
          'ArrowLeft': 1, 'ArrowRight': 1, 'ArrowUp': 1, 'ArrowDown': 1,
          'Home': 1, 'End': 1
        }};

        function hasDecimalAlready(inp) {{
          var val = String(inp.value || '');
          var selStart = inp.selectionStart || 0;
          var selEnd = inp.selectionEnd || 0;
          var remaining = val.slice(0, selStart) + val.slice(selEnd);
          return /[.\\u066B]/.test(remaining);
        }}

        function attach() {{
          var inp = pDoc.querySelector('.st-key-' + TARGET_KEY + ' input');
          if (!inp) return false;
          inp.setAttribute('inputmode', 'decimal');
          inp.setAttribute('autocomplete', 'off');
          if (inp.dataset.actualValNumBound !== TARGET_KEY) {{
            inp.dataset.actualValNumBound = TARGET_KEY;
            inp.addEventListener('keydown', function(ev) {{
              if (ev.ctrlKey || ev.metaKey || ev.altKey) return;
              if (ALLOWED_KEYS[ev.key]) return;
              if (ev.key && ev.key.length === 1) {{
                if (!CHAR_OK_RE.test(ev.key)) {{
                  ev.preventDefault();
                  return;
                }}
                if (DEC_CHAR_RE.test(ev.key) && hasDecimalAlready(inp)) {{
                  ev.preventDefault();
                }}
              }}
            }}, true);
            inp.addEventListener('beforeinput', function(ev) {{
              if (ev.inputType && ev.inputType.indexOf('insert') === 0 && ev.data) {{
                var raw = String(ev.data).replace(/\\s/g, '');
                if (!raw || !CHAR_OK_RE.test(raw)) {{
                  ev.preventDefault();
                  return;
                }}
                var decs = raw.match(/[.\\u066B]/g);
                if (decs && (decs.length > 1 || hasDecimalAlready(inp))) {{
                  ev.preventDefault();
                }}
              }}
            }}, true);
            inp.addEventListener('paste', function(ev) {{
              var clip = (ev.clipboardData || window.clipboardData);
              var txt = clip ? String(clip.getData('text') || '').trim().replace(/\\s/g, '') : '';
              if (!txt || !CHAR_OK_RE.test(txt)) {{
                ev.preventDefault();
                return;
              }}
              var decs = txt.match(/[.\\u066B]/g);
              if (decs && (decs.length > 1 || hasDecimalAlready(inp))) {{
                ev.preventDefault();
              }}
            }}, true);
          }}
          return true;
        }}

        if (!attach()) {{
          var tries = 0;
          var t = setInterval(function() {{
            tries++;
            if (attach() || tries > 25) clearInterval(t);
          }}, 60);
        }}
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(js_code, height=1, width=1, hidden=True)


def _bind_afe_digits_only_input(input_key: str) -> None:
    """
    Restrict the AFE input field to digits only (no letters, symbols, or decimal points)
    in real time on keydown / beforeinput / paste while preserving navigation & shortcut keys.
    """
    key_json = json.dumps(str(input_key), ensure_ascii=False)
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- afe-digits:{input_key} -->
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var TARGET_KEY = {key_json};
        var DIGIT_RE = /^[0-9\\u0660-\\u0669\\u06F0-\\u06F9]+$/;
        var ALLOWED_KEYS = {{
          'Backspace': 1, 'Delete': 1, 'Tab': 1, 'Enter': 1, 'Escape': 1,
          'ArrowLeft': 1, 'ArrowRight': 1, 'ArrowUp': 1, 'ArrowDown': 1,
          'Home': 1, 'End': 1
        }};

        function attach() {{
          var inp = pDoc.querySelector('.st-key-' + TARGET_KEY + ' input');
          if (!inp) return false;
          inp.setAttribute('inputmode', 'numeric');
          inp.setAttribute('autocomplete', 'off');
          if (inp.dataset.afeDigitsBound !== TARGET_KEY) {{
            inp.dataset.afeDigitsBound = TARGET_KEY;
            inp.addEventListener('keydown', function(ev) {{
              if (ev.ctrlKey || ev.metaKey || ev.altKey) return;
              if (ALLOWED_KEYS[ev.key]) return;
              if (ev.key && ev.key.length === 1 && !DIGIT_RE.test(ev.key)) {{
                ev.preventDefault();
              }}
            }}, true);
            inp.addEventListener('beforeinput', function(ev) {{
              if (ev.inputType && ev.inputType.indexOf('insert') === 0 && ev.data) {{
                var clean = String(ev.data).replace(/[,\\u066C\\s]/g, '');
                if (!clean || !DIGIT_RE.test(clean)) {{
                  ev.preventDefault();
                }}
              }}
            }}, true);
            inp.addEventListener('paste', function(ev) {{
              var clip = (ev.clipboardData || window.clipboardData);
              var txt = clip ? String(clip.getData('text') || '').trim() : '';
              var clean = txt.replace(/[,\\u066C\\s]/g, '');
              if (!clean || !DIGIT_RE.test(clean)) {{
                ev.preventDefault();
              }}
            }}, true);
          }}
          return true;
        }}

        if (!attach()) {{
          var tries = 0;
          var t = setInterval(function() {{
            tries++;
            if (attach() || tries > 25) clearInterval(t);
          }}, 60);
        }}
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(js_code, height=1, width=1, hidden=True)


def _bind_projects_mgr_exit_guard(
    active_tab: str,
    name_input_key: str = "",
    afe_input_key: str = "",
    orig_name: str = "",
    orig_afe: str = "",
    has_pending_confirm: bool = False,
) -> None:
    """
    Locks Projects Manager selectbox inputs (`agr_proj_edit_select`, `agr_proj_del_select`)
    as strictly read-only (no caret, no typing/erasing) and cleans up any legacy JS close listeners.
    Unsaved-changes close protection is handled 100% in Python via `dismissible=False`
    and the controlled `✕` button (`agr_proj_mgr_close_x_btn`).
    """
    _ = (active_tab, name_input_key, afe_input_key, orig_name, orig_afe, has_pending_confirm)
    nonce_ns = time.time_ns()

    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- proj-sel-lock:{nonce_ns} -->
    <script>
    (function() {{
      try {{
        var pWin = window.parent || window;
        var pDoc = (pWin && pWin.document) ? pWin.document : document;

        if (typeof pWin.__agrProjMgrGuardCleanup === 'function') {{
          try {{ pWin.__agrProjMgrGuardCleanup(); }} catch (e) {{}}
          pWin.__agrProjMgrGuardCleanup = null;
        }}
        pWin.__agrProjMgrGuardVer = 0;
        var oldModal = pDoc.getElementById('agr-proj-unsaved-exit-modal');
        if (oldModal && oldModal.parentNode) {{
          oldModal.parentNode.removeChild(oldModal);
        }}

        function lockSelectboxInputs() {{
          try {{
            var sels = pDoc.querySelectorAll(
              '.st-key-agr_proj_edit_select input, .st-key-agr_proj_del_select input'
            );
            for (var i = 0; i < sels.length; i++) {{
              var inp = sels[i];
              inp.readOnly = true;
              inp.setAttribute('readonly', 'readonly');
              inp.setAttribute('inputmode', 'none');
              inp.setAttribute('tabindex', '-1');
              inp.style.setProperty('caret-color', 'transparent', 'important');
              inp.style.setProperty('user-select', 'none', 'important');
              inp.style.setProperty('pointer-events', 'none', 'important');
              if (inp.dataset.projSelLocked !== '1') {{
                inp.dataset.projSelLocked = '1';
                inp.addEventListener('keydown', function(e) {{
                  if (e.key !== 'Escape' && e.key !== 'Tab' && e.key !== 'ArrowDown' && e.key !== 'ArrowUp' && e.key !== 'Enter') {{
                    e.preventDefault();
                    e.stopPropagation();
                  }}
                }}, true);
                inp.addEventListener('beforeinput', function(e) {{
                  e.preventDefault();
                  e.stopPropagation();
                }}, true);
              }}
            }}
          }} catch (e) {{}}
        }}

        lockSelectboxInputs();
        pWin.setTimeout(lockSelectboxInputs, 120);
        pWin.setTimeout(lockSelectboxInputs, 380);
      }} catch (e) {{}}
    }})();
    </script></body></html>"""
    render_html_iframe(js_code, height=1, width=1, hidden=True)


@st.dialog(
    "🏗️ Projects Name Manager",
    width="large",
    dismissible=False,
)
def _show_projects_manager_dialog() -> None:
    """
    Projects / Sites Manager modal with 3 cleanly separated modes:
    1) Add Project Name & AFE (ميزانية المشروع) side-by-side
    2) Edit Project Name & AFE (ميزانية المشروع) side-by-side (preserving linked Work Orders)
    3) Remove Project Name from Project/Site dropdown (with whistle + red warning confirmation)
    """
    st.session_state.setdefault("proj_mgmt_version", 0)
    pm_ver = int(st.session_state.get("proj_mgmt_version", 0))

    st.markdown(
        """<style>
        /* Balanced Compact RTL Layout for Projects / Sites Manager Dialog (Zero Overlap, Dynamic Height) */
        [data-testid="stDialog"]:has(.proj-mgr-dialog-marker) {
            overflow-y: auto !important;
            background: rgba(2, 6, 23, 0.62) !important;
        }
        [data-testid="stDialog"]:has(.proj-mgr-dialog-marker) > div {
            align-items: safe center !important;
            padding-top: 2vh !important;
            padding-bottom: 2vh !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) {
            direction: rtl !important;
            text-align: right !important;
            height: auto !important;
            max-height: none !important;
            overflow: visible !important;
            margin: auto !important;
            background: linear-gradient(160deg, #131c2e 0%, #182336 52%, #141e30 100%) !important;
            border: 1.5px solid rgba(148, 163, 184, 0.35) !important;
            border-radius: 14px !important;
            box-shadow: 0 20px 56px rgba(2, 6, 23, 0.72) !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) > div {
            height: auto !important;
            max-height: none !important;
            overflow: visible !important;
            background: transparent !important;
        }
        .proj-mgr-pills-wrap {
            display: flex;
            flex-wrap: wrap;
            gap: 5px;
            height: auto;
            line-height: 1.5;
        }
        .st-key-agr_proj_tab_add button,
        .st-key-agr_proj_tab_edit button,
        .st-key-agr_proj_tab_delete button {
            font-size: 0.84rem !important;
            padding: 0.30rem 0.50rem !important;
            line-height: 1.25 !important;
            height: 100% !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stElementContainer"]:has(.proj-mgr-dialog-marker) {
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stVerticalBlock"] {
            gap: 0.65rem !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stVerticalBlockBorderWrapper"],
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stLayoutWrapper"] > div[style*="border"] {
            padding: 0.75rem 0.90rem !important;
            box-sizing: border-box !important;
            background: rgba(15, 23, 42, 0.58) !important;
            border-color: rgba(148, 163, 184, 0.28) !important;
            border-radius: 12px !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stWidgetLabel"],
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stWidgetLabel"] p,
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stCheckbox"] label,
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stCheckbox"] p,
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stAlert"],
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stAlert"] p {
            direction: rtl !important;
            text-align: right !important;
            unicode-bidi: plaintext !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stTextInput"] input {
            font-size: 1.18rem !important;
            font-weight: 700 !important;
            min-height: 44px !important;
            line-height: 1.35 !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [class*="st-key-agr_proj_add_afe_"] input,
        [role="dialog"]:has(.proj-mgr-dialog-marker) [class*="st-key-agr_proj_edit_afe_"] input {
            direction: ltr !important;
            text-align: right !important;
            font-variant-numeric: tabular-nums !important;
            font-size: 1.18rem !important;
            font-weight: 700 !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stButton"] button {
            min-height: 38px !important;
            padding: 0.30rem 0.75rem !important;
        }
        /* Non-editable Selectbox: user selects from dropdown only (no text cursor or erasing) */
        .st-key-agr_proj_edit_select [data-baseweb="select"],
        .st-key-agr_proj_del_select [data-baseweb="select"],
        .st-key-agr_proj_edit_select [data-baseweb="select"] *,
        .st-key-agr_proj_del_select [data-baseweb="select"] * {
            cursor: pointer !important;
            user-select: none !important;
            -webkit-user-select: none !important;
        }
        .st-key-agr_proj_edit_select input,
        .st-key-agr_proj_del_select input {
            caret-color: transparent !important;
            pointer-events: none !important;
            user-select: none !important;
            -webkit-user-select: none !important;
        }
        .proj-mgr-card-hdr {
            padding: 6px 12px;
            border-radius: 8px;
            margin: 0 0 4px 0;
            font-size: 0.90rem;
            font-weight: 900;
            line-height: 1.4;
            display: flex;
            align-items: center;
            justify-content: space-between;
            direction: rtl;
            text-align: right;
            box-sizing: border-box;
        }
        .proj-mgr-hdr-add {
            background: linear-gradient(135deg, rgba(6, 95, 70, 0.38) 0%, rgba(16, 185, 129, 0.18) 100%);
            border: 1.5px solid rgba(52, 211, 153, 0.55);
            color: #7dd3fc;
        }
        .proj-mgr-hdr-edit {
            background: linear-gradient(135deg, rgba(30, 58, 138, 0.42) 0%, rgba(59, 130, 246, 0.18) 100%);
            border: 1.5px solid rgba(96, 165, 250, 0.55);
            color: #7dd3fc;
        }
        .proj-mgr-hdr-del {
            background: linear-gradient(135deg, rgba(153, 27, 27, 0.42) 0%, rgba(220, 38, 38, 0.18) 100%);
            border: 1.5px solid rgba(248, 113, 113, 0.55);
            color: #7dd3fc;
        }
        .proj-mgr-alert-ok {
            direction: rtl;
            text-align: right;
            padding: 7px 12px;
            border-radius: 8px;
            background: rgba(6, 95, 70, 0.38);
            border: 1px solid rgba(52, 211, 153, 0.60);
            color: #d1fae5;
            font-size: 0.85rem;
            font-weight: 700;
            line-height: 1.5;
        }
        .proj-mgr-alert-err {
            direction: rtl;
            text-align: right;
            padding: 7px 12px;
            border-radius: 8px;
            background: rgba(153, 27, 27, 0.42);
            border: 1px solid rgba(248, 113, 113, 0.65);
            color: #fee2e2;
            font-size: 0.85rem;
            font-weight: 700;
            line-height: 1.5;
        }
        .proj-mgr-rtl-caption {
            direction: rtl;
            text-align: right;
            color: #cbd5e1;
            font-size: 0.82rem;
            font-weight: 600;
            margin: 2px 0;
            padding: 2px 2px;
            line-height: 1.45;
        }
        /* RULE_05: Primary Execution Buttons (Red before execution -> Green RULE_01 on completion) */
        .st-key-agr_proj_add_btn button,
        .st-key-agr_proj_save_edit_btn button,
        .st-key-agr_proj_req_del_btn button {
            background: linear-gradient(135deg, #C62828 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fca5a5 !important;
            font-weight: 900 !important;
            border-radius: 8px !important;
            min-height: 40px !important;
            box-shadow: 0 4px 12px rgba(198, 40, 40, 0.32) !important;
        }
        .st-key-agr_proj_add_btn button:hover,
        .st-key-agr_proj_save_edit_btn button:hover,
        .st-key-agr_proj_req_del_btn button:hover {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            filter: brightness(1.06) !important;
        }
        /* RULE_02: Confirmation Buttons (Red #C62828 Confirm / Neutral Gray Cancel) */
        .st-key-proj_add_confirm_btn button,
        .st-key-proj_edit_confirm_btn button,
        .st-key-proj_del_confirm_btn button {
            background: linear-gradient(135deg, #C62828 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            font-weight: 900 !important;
            border-radius: 8px !important;
            min-height: 40px !important;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-proj_add_confirm_btn button:hover,
        .st-key-proj_edit_confirm_btn button:hover,
        .st-key-proj_del_confirm_btn button:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #7f1d1d 100%) !important;
        }
        .st-key-proj_add_cancel_btn button,
        .st-key-proj_edit_cancel_btn button,
        .st-key-proj_del_cancel_btn button {
            background: #475569 !important;
            color: #ffffff !important;
            border: 1.5px solid #cbd5e1 !important;
            font-weight: 800 !important;
            border-radius: 8px !important;
            min-height: 40px !important;
        }
        .st-key-proj_add_cancel_btn button:hover,
        .st-key-proj_edit_cancel_btn button:hover,
        .st-key-proj_del_cancel_btn button:hover,
        .st-key-proj_exit_stay_btn button:hover {
            background: #334155 !important;
        }
        .st-key-agr_proj_mgr_close_x_btn button {
            background: rgba(185, 28, 28, 0.32) !important;
            color: #fecaca !important;
            border: 1.5px solid rgba(248, 113, 113, 0.72) !important;
            font-size: 0.92rem !important;
            font-weight: 900 !important;
            white-space: nowrap !important;
            border-radius: 8px !important;
            padding: 0.25rem 0.65rem !important;
            min-height: 38px !important;
            height: 100% !important;
        }
        .st-key-agr_proj_mgr_close_x_btn button:hover {
            background: #C62828 !important;
            color: #ffffff !important;
            border-color: #ffffff !important;
        }
        .st-key-agr_proj_exit_backdrop,
        .st-key-agr_proj_del_backdrop {
            position: fixed !important;
            top: 0 !important;
            left: 0 !important;
            right: 0 !important;
            bottom: 0 !important;
            z-index: 999999 !important;
            background: rgba(9, 13, 24, 0.82) !important;
            backdrop-filter: blur(5px) !important;
            -webkit-backdrop-filter: blur(5px) !important;
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
            padding: 20px !important;
            margin: 0 !important;
            pointer-events: auto !important;
        }
        .st-key-agr_proj_exit_card,
        .st-key-agr_proj_del_card {
            width: min(510px, 92vw) !important;
            max-width: 510px !important;
            margin: auto !important;
            background: linear-gradient(155deg, #1f1b24 0%, #261e26 55%, #181720 100%) !important;
            border: 1.5px solid rgba(196, 126, 134, 0.55) !important;
            border-radius: 14px !important;
            padding: 20px 22px 18px 22px !important;
            box-shadow: 0 22px 56px rgba(0, 0, 0, 0.78) !important;
            color: #f1f5f9 !important;
        }
        .st-key-proj_exit_save_btn button {
            background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
            color: #ffffff !important;
            border: 2px solid #bbf7d0 !important;
            font-weight: 900 !important;
            font-size: 0.94rem !important;
            border-radius: 9px !important;
            min-height: 42px !important;
            box-shadow: 0 4px 14px rgba(0, 0, 0, 0.38) !important;
        }
        .st-key-proj_exit_save_btn button:hover {
            background: linear-gradient(135deg, #22c55e 0%, #16a34a 100%) !important;
        }
        .st-key-proj_exit_discard_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            font-weight: 900 !important;
            font-size: 0.94rem !important;
            border-radius: 9px !important;
            min-height: 42px !important;
            box-shadow: 0 4px 14px rgba(0, 0, 0, 0.38) !important;
        }
        .st-key-proj_exit_discard_btn button:hover {
            background: linear-gradient(135deg, #ef4444 0%, #b91c1c 100%) !important;
        }
        .st-key-proj_exit_stay_btn button {
            background: linear-gradient(135deg, #334155 0%, #1e293b 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #cbd5e1 !important;
            font-weight: 800 !important;
            font-size: 0.94rem !important;
            border-radius: 9px !important;
            min-height: 42px !important;
            box-shadow: 0 4px 14px rgba(0, 0, 0, 0.32) !important;
        }
        </style><div class="proj-mgr-dialog-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    if "agr_proj_mgr_tab" not in st.session_state:
        st.session_state["agr_proj_mgr_tab"] = "add"

    active_tab = str(st.session_state.get("agr_proj_mgr_tab") or "add")

    # ── Top Navigation Bar (3 Separate Modes + Controlled Close '✕ Exit' Button) ──
    nav_c1, nav_c2, nav_c3, nav_close = st.columns([1.05, 1.05, 1.15, 0.60], gap="small")
    with nav_c1:
        if st.button(
            "➕ Add Project Name",
            key="agr_proj_tab_add",
            type=("primary" if active_tab == "add" else "secondary"),
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["agr_proj_mgr_tab"] = "add"
            st.session_state["agr_proj_pending_del_name"] = ""
            st.session_state["agr_proj_pending_add"] = None
            st.session_state["agr_proj_pending_edit"] = None
            st.session_state["agr_proj_confirm_exit"] = False
            st.rerun()
    with nav_c2:
        if st.button(
            "✏️ Edit Project Name",
            key="agr_proj_tab_edit",
            type=("primary" if active_tab == "edit" else "secondary"),
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["agr_proj_mgr_tab"] = "edit"
            st.session_state["agr_proj_pending_del_name"] = ""
            st.session_state["agr_proj_pending_add"] = None
            st.session_state["agr_proj_pending_edit"] = None
            st.session_state["agr_proj_confirm_exit"] = False
            st.session_state["_agr_pending_proj_edit_select"] = _PROJ_MGR_NONE_OPTION
            st.rerun()
    with nav_c3:
        if st.button(
            "🗑️ Delete Project Name",
            key="agr_proj_tab_delete",
            type=("primary" if active_tab == "delete" else "secondary"),
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["agr_proj_mgr_tab"] = "delete"
            st.session_state["agr_proj_pending_del_name"] = ""
            st.session_state["agr_proj_pending_add"] = None
            st.session_state["agr_proj_pending_edit"] = None
            st.session_state["agr_proj_confirm_exit"] = False
            st.session_state["_agr_pending_proj_del_select"] = _PROJ_MGR_NONE_OPTION
            st.rerun()
    with nav_close:
        close_x_clicked = st.button(
            "✕ Exit",
            key="agr_proj_mgr_close_x_btn",
            help="Close Projects Name Manager",
            **_BTN_STRETCH_KWARGS,
        )

    _render_toast_banner("panel")

    notice_msg = st.session_state.pop("agr_proj_mgr_notice", "")
    if notice_msg:
        st.markdown(
            f'<div class="proj-mgr-alert-ok" dir="rtl">{html.escape(notice_msg)}</div>',
            unsafe_allow_html=True,
        )
    err_msg = st.session_state.pop("agr_proj_mgr_error", "")
    if err_msg:
        st.markdown(
            f'<div class="proj-mgr-alert-err" dir="rtl">{html.escape(err_msg)}</div>',
            unsafe_allow_html=True,
        )

    projects_list = get_projects_list()
    wo_hist = get_wo_history()

    proj_wo_counts: Dict[str, int] = {}
    for _r in wo_hist:
        if isinstance(_r, dict):
            _ps = str(_r.get("project_site") or "").strip().lower()
            if _ps:
                proj_wo_counts[_ps] = proj_wo_counts.get(_ps, 0) + 1

    exit_warn_slot = st.container()

    guard_name_key = ""
    guard_afe_key = ""
    guard_orig_name = ""
    guard_orig_afe = ""
    guard_has_pending = False
    is_dirty_now = False
    exit_save_callback = None

    def _norm_afe_cmp(raw_s: Any) -> str:
        s = str(raw_s or "").translate(str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789"))
        return s.replace(",", "").replace("٬", "").replace(" ", "").replace("\u00a0", "").strip()

    # ═════════════════════════════════════════════════════════════════════════
    # MODE 1: Add New Project Name + Contractor Name + AFE (ميزانية المشروع)
    # ═════════════════════════════════════════════════════════════════════════
    if active_tab == "add":
        with st.container(border=True):
            st.markdown(
                '<div class="proj-mgr-card-hdr proj-mgr-hdr-add" dir="ltr">'
                '<span>➕ Add Project Name, Contractor Name & Budget (AFE)</span>'
                '<span style="font-size:0.78rem; opacity:0.9;">Saved Project Name List</span>'
                '</div>',
                unsafe_allow_html=True,
            )
            add_name_key = f"agr_proj_add_name_v{pm_ver}"
            add_contractor_key = f"agr_proj_add_contractor_v{pm_ver}"
            add_afe_key = f"agr_proj_add_afe_v{pm_ver}"
            guard_name_key = add_name_key
            guard_afe_key = add_afe_key

            add_c1, add_c2, add_c3 = st.columns([1.25, 1.15, 0.95], gap="small")
            with add_c1:
                new_proj_val = st.text_input(
                    "Project Name:",
                    placeholder="",
                    key=add_name_key,
                )
            with add_c2:
                new_contractor_val = st.text_input(
                    "Contractor Name:",
                    placeholder="",
                    key=add_contractor_key,
                )
            with add_c3:
                new_afe_raw = st.text_input(
                    "Budget (AFE):",
                    placeholder="",
                    key=add_afe_key,
                    on_change=_format_afe_input_cb,
                    args=(add_afe_key,),
                )
            _bind_project_name_auto_bidi(add_name_key, new_proj_val)
            _bind_contractor_letters_bidi(add_contractor_key, new_contractor_val)
            _bind_afe_digits_only_input(add_afe_key)

            is_dirty_now = (
                bool(str(new_proj_val or "").strip())
                or bool(str(new_contractor_val or "").strip())
                or bool(_norm_afe_cmp(new_afe_raw))
            )

            def _execute_add_save() -> None:
                cleaned_new = " ".join(str(new_proj_val or "").split()).strip()
                cleaned_contractor, is_contractor_ok = validate_contractor_name(new_contractor_val)
                parsed_new_afe = parse_afe_value(new_afe_raw)

                # Mandatory 3-Field Completeness & Format Validation (Project Name + Contractor + AFE)
                missing_fields: List[str] = []
                first_target_key = ""
                if not cleaned_new:
                    missing_fields.append("اسم المشروع")
                    first_target_key = first_target_key or add_name_key
                if not is_contractor_ok:
                    missing_fields.append("اسم المقاول")
                    first_target_key = first_target_key or add_contractor_key
                if parsed_new_afe is None:
                    missing_fields.append("AFE (ميزانية المشروع)")
                    first_target_key = first_target_key or add_afe_key

                if len(missing_fields) > 1:
                    fields_joined = " و ".join(missing_fields)
                    st.session_state["agr_proj_mgr_error"] = (
                        f"⚠️ يرجى استكمال الحقول الإلزامية التالية بشكل صحيح قبل الحفظ: {fields_joined}."
                    )
                    st.session_state["agr_proj_val_alert"] = {
                        "title": "⚠️ تنبيه — حقول إلزامية ناقصة (Rule_03)",
                        "main": "لا يمكن الحفظ قبل إدخال اسم المشروع، واسم المقاول (حروف فقط)، وقيمة AFE (ميزانية المشروع).",
                        "sub": f"الحقول المطلوبة أو غير الصالحة حالياً: {fields_joined}.",
                        "target_key": first_target_key,
                    }
                    st.rerun()

                if not cleaned_new:
                    st.session_state["agr_proj_mgr_error"] = "⚠️ يرجى إدخال اسم المشروع قبل الحفظ."
                    st.session_state["agr_proj_val_alert"] = {
                        "title": "⚠️ تنبيه — اسم المشروع مطلوب (Rule_03)",
                        "main": "يرجى إدخال اسم المشروع / الموقع قبل الحفظ (الحقول الإلزامية: اسم المشروع، اسم المقاول، و AFE).",
                        "sub": "تم الإبقاء على باقي القيم المدخلة — اضغط حسناً للعودة مباشرة إلى حقل اسم المشروع.",
                        "target_key": add_name_key,
                    }
                    st.rerun()

                is_dup = any(p.lower() == cleaned_new.lower() for p in projects_list)
                if is_dup:
                    st.session_state["agr_proj_dup_alert_name"] = cleaned_new
                    st.session_state["agr_proj_dup_alert_key"] = add_name_key
                    st.rerun()

                if not is_contractor_ok:
                    _c_empty = not str(new_contractor_val or "").strip()
                    _c_reason = (
                        "حقل اسم المقاول فارغ — يرجى إدخال اسم المقاول (حروف فقط) قبل الحفظ."
                        if _c_empty
                        else "اسم المقاول غير صالح — يرجى إدخال حروف فقط (عربية أو إنجليزية) بدون أرقام أو رموز."
                    )
                    st.session_state["agr_proj_mgr_error"] = f"⚠️ {_c_reason}"
                    st.session_state["agr_proj_val_alert"] = {
                        "title": "⚠️ تنبيه — حقل اسم المقاول مطلوب (Rule_03)",
                        "main": _c_reason,
                        "sub": "الحقول الإلزامية للحفظ هي: اسم المشروع، اسم المقاول، و AFE — اضغط حسناً للعودة إلى حقل اسم المقاول.",
                        "target_key": add_contractor_key,
                    }
                    st.rerun()

                if parsed_new_afe is None:
                    _afe_empty = not str(new_afe_raw or "").strip()
                    _afe_reason = (
                        "حقل AFE (ميزانية المشروع) فارغ — يرجى إدخال ميزانية المشروع قبل الحفظ."
                        if _afe_empty
                        else "قيمة AFE (ميزانية المشروع) غير صالحة — يرجى إدخال أرقام صحيحة موجبة فقط بدون كسور عشرية أو حروف."
                    )
                    st.session_state["agr_proj_mgr_error"] = f"⚠️ {_afe_reason}"
                    st.session_state["agr_proj_val_alert"] = {
                        "title": "⚠️ تنبيه — حقل AFE (ميزانية المشروع) مطلوب (Rule_03)",
                        "main": _afe_reason,
                        "sub": "الحقول الإلزامية للحفظ هي: اسم المشروع، اسم المقاول، و AFE — اضغط حسناً للعودة إلى حقل AFE.",
                        "target_key": add_afe_key,
                    }
                    st.rerun()

                ok, msg, _saved = add_project_name(
                    cleaned_new,
                    afe=parsed_new_afe,
                    contractor=cleaned_contractor,
                )
                if ok:
                    afe_fmt = format_afe_value(parsed_new_afe)
                    show_success_banner(
                        f"تمت إضافة المشروع '{cleaned_new}' (المقاول: {cleaned_contractor} | AFE: {afe_fmt}) بنجاح",
                        scope="panel",
                    )
                    st.session_state["proj_mgmt_version"] = pm_ver + 1
                    cur_form_proj = str(st.session_state.get("agr_wo_project_site_input") or "").strip()
                    if not cur_form_proj or cur_form_proj == _PROJECT_NONE_OPTION:
                        st.session_state["_agr_pending_project_site_val"] = cleaned_new
                else:
                    st.session_state["agr_proj_mgr_error"] = f"⚠️ {msg}"
                st.rerun()

            exit_save_callback = _execute_add_save

            if st.button("➕ Add to Projects Name List", key="agr_proj_add_btn", type="primary", **_BTN_STRETCH_KWARGS):
                _execute_add_save()

    # ═════════════════════════════════════════════════════════════════════════
    # MODE 2: Edit Existing Project Name, Contractor & AFE (Completely Separate from Delete)
    # ═════════════════════════════════════════════════════════════════════════
    elif active_tab == "edit":
        with st.container(border=True):
            st.markdown(
                '<div class="proj-mgr-card-hdr proj-mgr-hdr-edit" dir="ltr">'
                '<span>✏️ Edit Project Name, Contractor Name & Budget (AFE)</span>'
                '<span style="font-size:0.78rem; opacity:0.9;">Update Saved Project</span>'
                '</div>',
                unsafe_allow_html=True,
            )
            if not projects_list:
                st.info("ℹ️ No saved projects yet. Switch to the '➕ Add Project Name' tab to add your first project.")
            else:
                edit_options: List[str] = [_PROJ_MGR_NONE_OPTION] + projects_list
                _pending_edit_sel = st.session_state.pop("_agr_pending_proj_edit_select", None)
                if _pending_edit_sel and _pending_edit_sel in edit_options:
                    st.session_state["agr_proj_edit_select"] = _pending_edit_sel
                elif (
                    "agr_proj_edit_select" not in st.session_state
                    or st.session_state["agr_proj_edit_select"] not in edit_options
                ):
                    st.session_state["agr_proj_edit_select"] = _PROJ_MGR_NONE_OPTION

                sel_proj = st.selectbox(
                    "Select Project Name to Edit:",
                    options=edit_options,
                    key="agr_proj_edit_select",
                )
                if sel_proj == _PROJ_MGR_NONE_OPTION:
                    st.markdown(
                        '<div class="proj-mgr-rtl-caption" dir="rtl">ℹ️ اختر اسم مشروع من القائمة أعلاه لتعديل اسمه واسم المقاول وميزانيته (AFE).</div>',
                        unsafe_allow_html=True,
                    )
                else:
                    linked_cnt = proj_wo_counts.get(sel_proj.strip().lower(), 0)
                    cur_proj_afe = get_project_afe(sel_proj)
                    cur_proj_contractor = get_project_contractor(sel_proj)
                    cur_afe_caption = format_afe_value(cur_proj_afe, unset_text="غير محدد")
                    cur_contractor_caption = cur_proj_contractor if cur_proj_contractor else "غير محدد"
                    st.markdown(
                        f'<div class="proj-mgr-rtl-caption" dir="rtl">'
                        f'📌 مرتبط حالياً بـ <strong>{linked_cnt}</strong> أمر عمل محفوظ'
                        f' &nbsp;|&nbsp; 🏢 المقاول الحالي: <strong dir="auto">{html.escape(cur_contractor_caption)}</strong>'
                        f' &nbsp;|&nbsp; 💰 AFE الحالي: <strong dir="ltr">{html.escape(cur_afe_caption)}</strong>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )

                    _sel_hash = hashlib.md5(sel_proj.encode("utf-8")).hexdigest()[:8]
                    edit_name_key = f"agr_proj_edit_name_{_sel_hash}_v{pm_ver}"
                    edit_contractor_key = f"agr_proj_edit_contractor_{_sel_hash}_v{pm_ver}"
                    edit_afe_key = f"agr_proj_edit_afe_{_sel_hash}_v{pm_ver}"
                    orig_edit_afe_str = format_afe_value(cur_proj_afe) if cur_proj_afe is not None else ""
                    if edit_name_key not in st.session_state:
                        st.session_state[edit_name_key] = sel_proj
                    if edit_contractor_key not in st.session_state:
                        st.session_state[edit_contractor_key] = cur_proj_contractor
                    if edit_afe_key not in st.session_state:
                        st.session_state[edit_afe_key] = orig_edit_afe_str

                    guard_name_key = edit_name_key
                    guard_afe_key = edit_afe_key
                    guard_orig_name = sel_proj
                    guard_orig_afe = orig_edit_afe_str

                    edit_c1, edit_c2, edit_c3 = st.columns([1.25, 1.15, 0.95], gap="small")
                    with edit_c1:
                        renamed_val = st.text_input(
                            "Project Name:",
                            placeholder="",
                            key=edit_name_key,
                        )
                    with edit_c2:
                        edit_contractor_val = st.text_input(
                            "Contractor Name:",
                            placeholder="",
                            key=edit_contractor_key,
                        )
                    with edit_c3:
                        edit_afe_raw = st.text_input(
                            "Budget (AFE):",
                            placeholder="",
                            key=edit_afe_key,
                            on_change=_format_afe_input_cb,
                            args=(edit_afe_key,),
                        )
                    _bind_project_name_auto_bidi(edit_name_key, renamed_val)
                    _bind_contractor_letters_bidi(edit_contractor_key, edit_contractor_val)
                    _bind_afe_digits_only_input(edit_afe_key)

                    is_dirty_now = (
                        str(renamed_val or "") != str(sel_proj)
                        or str(edit_contractor_val or "") != str(cur_proj_contractor)
                        or _norm_afe_cmp(edit_afe_raw) != _norm_afe_cmp(orig_edit_afe_str)
                    )

                    st.markdown(
                        """<div dir="rtl" style="padding:6px 10px; border-radius:8px;
                            background:rgba(30, 58, 138, 0.24); border:1px solid rgba(96, 165, 250, 0.45);
                            color:#dbeafe; font-size:0.82rem; font-weight:700; text-align:right; line-height:1.45;">
                            ℹ️ <strong>ملاحظة:</strong> يتم تحديث اسم المشروع تلقائياً في جميع أوامر العمل السابقة المرتبطة به عند الحفظ.
                        </div>""",
                        unsafe_allow_html=True,
                    )

                    def _execute_edit_save() -> None:
                        cleaned_ren = " ".join(str(renamed_val or "").split()).strip()
                        cleaned_edit_contractor, is_edit_contractor_ok = validate_contractor_name(edit_contractor_val)
                        parsed_edit_afe = parse_afe_value(edit_afe_raw)

                        # Mandatory 3-Field Completeness & Format Validation (Project Name + Contractor + AFE)
                        missing_fields: List[str] = []
                        first_target_key = ""
                        if not cleaned_ren:
                            missing_fields.append("اسم المشروع")
                            first_target_key = first_target_key or edit_name_key
                        if not is_edit_contractor_ok:
                            missing_fields.append("اسم المقاول")
                            first_target_key = first_target_key or edit_contractor_key
                        if parsed_edit_afe is None:
                            missing_fields.append("AFE (ميزانية المشروع)")
                            first_target_key = first_target_key or edit_afe_key

                        if len(missing_fields) > 1:
                            fields_joined = " و ".join(missing_fields)
                            st.session_state["agr_proj_mgr_error"] = (
                                f"⚠️ يرجى استكمال الحقول الإلزامية التالية بشكل صحيح قبل الحفظ: {fields_joined}."
                            )
                            st.session_state["agr_proj_val_alert"] = {
                                "title": "⚠️ تنبيه — حقول إلزامية ناقصة (Rule_03)",
                                "main": "لا يمكن حفظ التعديلات قبل إدخال اسم المشروع، واسم المقاول (حروف فقط)، وقيمة AFE (ميزانية المشروع).",
                                "sub": f"الحقول المطلوبة أو غير الصالحة حالياً: {fields_joined}.",
                                "target_key": first_target_key,
                            }
                            st.rerun()

                        if not cleaned_ren:
                            st.session_state["agr_proj_mgr_error"] = "⚠️ يرجى إدخال اسم المشروع قبل الحفظ."
                            st.session_state["agr_proj_val_alert"] = {
                                "title": "⚠️ تنبيه — اسم المشروع مطلوب (Rule_03)",
                                "main": "يرجى إدخال اسم المشروع قبل حفظ التعديلات (الحقول الإلزامية: اسم المشروع، اسم المقاول، و AFE).",
                                "sub": "تم الإبقاء على باقي القيم المدخلة — اضغط حسناً للعودة مباشرة إلى حقل اسم المشروع.",
                                "target_key": edit_name_key,
                            }
                            st.rerun()

                        is_ren_dup = (
                            cleaned_ren.lower() != sel_proj.strip().lower()
                            and any(p.lower() == cleaned_ren.lower() for p in projects_list)
                        )
                        if is_ren_dup:
                            st.session_state["agr_proj_dup_alert_name"] = cleaned_ren
                            st.session_state["agr_proj_dup_alert_key"] = edit_name_key
                            st.rerun()

                        if not is_edit_contractor_ok:
                            _c_empty = not str(edit_contractor_val or "").strip()
                            _c_reason = (
                                "حقل اسم المقاول فارغ — يرجى إدخال اسم المقاول (حروف فقط) قبل حفظ التعديلات."
                                if _c_empty
                                else "اسم المقاول غير صالح — يرجى إدخال حروف فقط (عربية أو إنجليزية) بدون أرقام أو رموز."
                            )
                            st.session_state["agr_proj_mgr_error"] = f"⚠️ {_c_reason}"
                            st.session_state["agr_proj_val_alert"] = {
                                "title": "⚠️ تنبيه — حقل اسم المقاول مطلوب (Rule_03)",
                                "main": _c_reason,
                                "sub": "الحقول الإلزامية للحفظ هي: اسم المشروع، اسم المقاول، و AFE — اضغط حسناً للعودة إلى حقل اسم المقاول.",
                                "target_key": edit_contractor_key,
                            }
                            st.rerun()

                        if parsed_edit_afe is None:
                            _afe_empty = not str(edit_afe_raw or "").strip()
                            _afe_reason = (
                                "حقل AFE (ميزانية المشروع) فارغ — يرجى إدخال ميزانية المشروع قبل حفظ التعديلات."
                                if _afe_empty
                                else "قيمة AFE (ميزانية المشروع) غير صالحة — يرجى إدخال أرقام صحيحة موجبة فقط بدون كسور عشرية أو حروف."
                            )
                            st.session_state["agr_proj_mgr_error"] = f"⚠️ {_afe_reason}"
                            st.session_state["agr_proj_val_alert"] = {
                                "title": "⚠️ تنبيه — حقل AFE (ميزانية المشروع) مطلوب (Rule_03)",
                                "main": _afe_reason,
                                "sub": "الحقول الإلزامية للحفظ هي: اسم المشروع، اسم المقاول، و AFE — اضغط حسناً للعودة إلى حقل AFE.",
                                "target_key": edit_afe_key,
                            }
                            st.rerun()

                        ok, msg, _upd_cnt = update_project_details(
                            sel_proj,
                            cleaned_ren,
                            parsed_edit_afe,
                            update_existing_wos=True,
                            contractor=cleaned_edit_contractor,
                        )
                        if ok:
                            new_clean = cleaned_ren
                            afe_fmt = format_afe_value(parsed_edit_afe)
                            show_success_banner(
                                f"تم حفظ تعديلات المشروع '{new_clean}' (المقاول: {cleaned_edit_contractor} | AFE: {afe_fmt}) بنجاح",
                                scope="panel",
                            )
                            st.session_state["proj_mgmt_version"] = pm_ver + 1
                            if str(st.session_state.get("agr_wo_project_site_input") or "").strip().lower() == sel_proj.strip().lower():
                                st.session_state["_agr_pending_project_site_val"] = new_clean
                            st.session_state["_agr_pending_proj_edit_select"] = _PROJ_MGR_NONE_OPTION
                        else:
                            st.session_state["agr_proj_mgr_error"] = f"⚠️ {msg}"
                        st.rerun()

                    exit_save_callback = _execute_edit_save

                    if st.button("💾 Save Project Changes", key="agr_proj_save_edit_btn", type="primary", **_BTN_STRETCH_KWARGS):
                        _execute_edit_save()

    # ═════════════════════════════════════════════════════════════════════════
    # MODE 3: Remove Project Name from Dropdown (Independent from Project/WOs)
    # ═════════════════════════════════════════════════════════════════════════
    elif active_tab == "delete":
        with st.container(border=True):
            st.markdown(
                '<div class="proj-mgr-card-hdr proj-mgr-hdr-del" dir="ltr">'
                '<span>🗑️ Delete Project Name</span>'
                '<span style="font-size:0.78rem; opacity:0.9;">Remove from Project Name List</span>'
                '</div>',
                unsafe_allow_html=True,
            )
            st.markdown(
                """<div dir="rtl" style="padding:5px 9px; margin-bottom:2px; border-radius:7px;
                    background:rgba(30, 58, 138, 0.22); border:1px solid rgba(96, 165, 250, 0.45);
                    color:#dbeafe; font-size:0.79rem; line-height:1.45; text-align:right;">
                    ℹ️ <strong>ملاحظة هامة:</strong> حذف اسم المشروع من هنا يزيله فقط من <strong>القائمة المنسدلة (Project Name)</strong> عند إنشاء أوامر عمل جديدة، ولا يحذف المشروع نفسه أو أوامر العمل المحفوظة سابقاً.
                </div>""",
                unsafe_allow_html=True,
            )
            if not projects_list:
                st.markdown(
                    '<div class="proj-mgr-rtl-caption" dir="ltr">ℹ️ No saved Project Names in the list yet.</div>',
                    unsafe_allow_html=True,
                )
            else:
                del_options: List[str] = [_PROJ_MGR_NONE_OPTION] + projects_list
                _pending_del_sel = st.session_state.pop("_agr_pending_proj_del_select", None)
                if _pending_del_sel and _pending_del_sel in del_options:
                    st.session_state["agr_proj_del_select"] = _pending_del_sel
                elif (
                    "agr_proj_del_select" not in st.session_state
                    or st.session_state["agr_proj_del_select"] not in del_options
                ):
                    st.session_state["agr_proj_del_select"] = _PROJ_MGR_NONE_OPTION

                sel_del_proj = st.selectbox(
                    "Select Project Name to Delete:",
                    options=del_options,
                    key="agr_proj_del_select",
                )
                if sel_del_proj == _PROJ_MGR_NONE_OPTION:
                    st.session_state["agr_proj_pending_del_name"] = ""
                    st.markdown(
                        '<div class="proj-mgr-rtl-caption" dir="ltr">ℹ️ Select a Project Name above to enable Delete Project Name.</div>',
                        unsafe_allow_html=True,
                    )
                else:
                    del_linked_cnt = proj_wo_counts.get(sel_del_proj.strip().lower(), 0)
                    st.markdown(
                        f'<div class="proj-mgr-rtl-caption" dir="rtl">📄 عدد أوامر العمل المحفوظة باسم هذا المشروع: <strong>{del_linked_cnt}</strong> (ستبقى محفوظة بالكامل).</div>',
                        unsafe_allow_html=True,
                    )

                    pending_del_proj = str(st.session_state.get("agr_proj_pending_del_name") or "").strip()
                    if pending_del_proj and pending_del_proj != sel_del_proj:
                        st.session_state["agr_proj_pending_del_name"] = ""
                        pending_del_proj = ""

                    if st.button(
                        "🗑️ Delete Project Name",
                        key="agr_proj_req_del_btn",
                        **_BTN_STRETCH_KWARGS,
                    ):
                        st.session_state["agr_proj_pending_del_name"] = sel_del_proj
                        st.session_state["play_delete_proj_beep"] = True
                        st.rerun()

                    if pending_del_proj == sel_del_proj and not st.session_state.get("agr_proj_confirm_exit", False):
                        with exit_warn_slot:
                            if st.session_state.pop("play_delete_proj_beep", False):
                                play_warning_sound(force=True)
                            with st.container(key="agr_proj_del_backdrop"):
                                with st.container(key="agr_proj_del_card"):
                                    st.markdown(
                                        f"""<div dir="rtl" style="text-align:center; padding:2px 4px 10px 4px;
                                            border-bottom:1.5px solid rgba(254, 202, 202, 0.35); margin-bottom:10px;">
                                            <div style="font-size:1.15rem; font-weight:900; color:#ffffff; margin-bottom:8px;
                                                letter-spacing:0.2px;">
                                                ⚠️ تأكيد حذف اسم المشروع من القائمة المنسدلة
                                            </div>
                                            <div style="font-size:0.96rem; font-weight:800; color:#fef2f2; line-height:1.65;">
                                                هل أنت متأكد من إزالة <strong>'{html.escape(sel_del_proj)}'</strong> من قائمة Project Name؟
                                            </div>
                                            <div style="font-size:0.84rem; font-weight:600; color:#fecaca; margin-top:6px; line-height:1.5;">
                                                لن يتم حذف المشروع أو أوامر العمل السابقة — سيختفي الاسم فقط من اختيارات القائمة المنسدلة.
                                            </div>
                                        </div>""",
                                        unsafe_allow_html=True,
                                    )
                                    dc1, dc2 = st.columns(2, gap="small")
                                    with dc1:
                                        if st.button("تأكيد الحذف", key="proj_del_confirm_btn", **_BTN_STRETCH_KWARGS):
                                            ok, msg = delete_project_name(sel_del_proj)
                                            if ok:
                                                show_success_banner(f"تم حذف اسم المشروع '{sel_del_proj}' من القائمة بنجاح", scope="panel")
                                                st.session_state["proj_mgmt_version"] = pm_ver + 1
                                                if str(st.session_state.get("agr_wo_project_site_input") or "").strip().lower() == sel_del_proj.strip().lower():
                                                    st.session_state["_agr_pending_project_site_val"] = _PROJECT_NONE_OPTION
                                                st.session_state["_agr_pending_proj_del_select"] = _PROJ_MGR_NONE_OPTION
                                            else:
                                                st.session_state["agr_proj_mgr_error"] = f"⚠️ {msg}"
                                            st.session_state["agr_proj_pending_del_name"] = ""
                                            st.rerun()
                                    with dc2:
                                        if st.button("إلغاء", key="proj_del_cancel_btn", **_BTN_STRETCH_KWARGS):
                                            st.session_state["agr_proj_pending_del_name"] = ""
                                            st.rerun()

    if active_tab == "delete":
        is_dirty_now = bool(str(st.session_state.get("agr_proj_pending_del_name") or "").strip())

    # ── Controlled Close ('✕') Unsaved-Changes Guard (100% Python-enforced) ──
    if close_x_clicked:
        if not is_dirty_now:
            _dismiss_projects_manager_modal()
            st.rerun()
        else:
            st.session_state["agr_proj_confirm_exit"] = True
            st.session_state["play_exit_proj_beep"] = True
            st.rerun()

    if st.session_state.get("agr_proj_confirm_exit", False):
        if not is_dirty_now:
            st.session_state["agr_proj_confirm_exit"] = False
        else:
            with exit_warn_slot:
                if st.session_state.pop("play_exit_proj_beep", False):
                    play_warning_sound(force=True)
                with st.container(key="agr_proj_exit_backdrop"):
                    with st.container(key="agr_proj_exit_card"):
                        st.markdown(
                            """<div dir="rtl" style="text-align:center; padding:2px 4px 10px 4px;
                                border-bottom:1.5px solid rgba(254, 202, 202, 0.35); margin-bottom:10px;">
                                <div style="font-size:1.15rem; font-weight:900; color:#ffffff; margin-bottom:8px;
                                    letter-spacing:0.2px;">
                                    ⚠️ تنبيه — لم يتم حفظ التعديلات
                                </div>
                                <div style="font-size:0.96rem; font-weight:800; color:#fef2f2; line-height:1.65;">
                                    لقد قمت بإجراء تعديلات لم يتم حفظها بعد.
                                    <br/>هل تريد الحفظ أم الخروج بدون حفظ؟
                                </div>
                            </div>""",
                            unsafe_allow_html=True,
                        )
                        if exit_save_callback is not None:
                            ec1, ec2, ec3 = st.columns(3, gap="small")
                            with ec1:
                                if st.button("💾 حفظ", key="proj_exit_save_btn", **_BTN_STRETCH_KWARGS):
                                    st.session_state["agr_proj_confirm_exit"] = False
                                    exit_save_callback()
                            with ec2:
                                if st.button("خروج بدون حفظ", key="proj_exit_discard_btn", **_BTN_STRETCH_KWARGS):
                                    _dismiss_projects_manager_modal()
                                    st.rerun()
                            with ec3:
                                if st.button("عودة للتعديلات", key="proj_exit_stay_btn", **_BTN_STRETCH_KWARGS):
                                    st.session_state["agr_proj_confirm_exit"] = False
                                    st.rerun()
                        else:
                            ec2, ec3 = st.columns(2, gap="small")
                            with ec2:
                                if st.button("خروج بدون حفظ", key="proj_exit_discard_btn", **_BTN_STRETCH_KWARGS):
                                    _dismiss_projects_manager_modal()
                                    st.rerun()
                            with ec3:
                                if st.button("عودة للتعديلات", key="proj_exit_stay_btn", **_BTN_STRETCH_KWARGS):
                                    st.session_state["agr_proj_confirm_exit"] = False
                                    st.rerun()

    # ── Bottom Summary of Current Names in Project / Site Dropdown ──
    if projects_list:
        def _proj_pill_html(p_name: str) -> str:
            c_txt = get_project_contractor(p_name)
            c_span = (
                f' <span style="color:#a7f3d0;" dir="auto">• 🏢 {html.escape(c_txt)}</span>'
                if c_txt
                else ""
            )
            return (
                f'<span style="display:inline-flex; align-items:center; gap:5px; padding:2px 9px; border-radius:999px; '
                f'background:rgba(30,58,138,0.28); border:1px solid rgba(96,165,250,0.45); color:#e2e8f0; '
                f'font-size:0.78rem; font-weight:700;">🏗️ {html.escape(p_name)} '
                f'<span style="color:#93c5fd;">({proj_wo_counts.get(p_name.strip().lower(), 0)} W.O)</span>'
                f'{c_span} '
                f'<span style="color:#fde68a; font-variant-numeric:tabular-nums;" dir="auto">'
                f'• AFE: {html.escape(format_afe_value(get_project_afe(p_name)))}</span></span>'
            )

        pills_html = "".join(_proj_pill_html(p) for p in projects_list)
        st.markdown(
            f"""<div dir="ltr" style="margin-top:2px; padding-top:6px; text-align:left;
                border-top:1px solid rgba(148,163,184,0.28); height:auto;">
                <div style="font-weight:800; font-size:0.84rem; margin-bottom:5px;">
                    📋 Saved Project Name List ({len(projects_list)}):
                </div>
                <div class="proj-mgr-pills-wrap">{pills_html}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            """<div dir="ltr" style="margin-top:2px; padding-top:6px; text-align:left;
                border-top:1px solid rgba(148,163,184,0.28); color:#94a3b8; font-size:0.82rem;">
                📋 Saved Project Name List is empty — add your projects from the '➕ Add Project Name' tab.
            </div>""",
            unsafe_allow_html=True,
        )

    dup_alert_name = str(st.session_state.pop("agr_proj_dup_alert_name", "") or "").strip()
    dup_alert_key = str(st.session_state.pop("agr_proj_dup_alert_key", f"agr_proj_add_name_v{pm_ver}") or f"agr_proj_add_name_v{pm_ver}")
    if dup_alert_name:
        play_warning_sound(force=True)
        _render_project_duplicate_error_modal(dup_alert_name, target_input_key=dup_alert_key)

    val_alert = st.session_state.pop("agr_proj_val_alert", None)
    if isinstance(val_alert, dict):
        play_warning_sound(force=True)
        _render_project_validation_alert_modal(
            title_text=str(val_alert.get("title") or "⚠️ تنبيه — بيانات إلزامية ناقصة"),
            main_msg=str(val_alert.get("main") or ""),
            sub_msg=str(val_alert.get("sub") or ""),
            target_input_key=str(val_alert.get("target_key") or f"agr_proj_add_name_v{pm_ver}"),
        )

    if active_tab == "delete" and bool(str(st.session_state.get("agr_proj_pending_del_name") or "").strip()):
        guard_has_pending = True

    _bind_projects_mgr_exit_guard(
        active_tab=active_tab,
        name_input_key=guard_name_key,
        afe_input_key=guard_afe_key,
        orig_name=guard_orig_name,
        orig_afe=guard_orig_afe,
        has_pending_confirm=guard_has_pending,
    )


def _dismiss_cost_plus_ai_modal() -> None:
    """Close the Cost Plus AI translation / proofreading floating modal."""
    st.session_state["cp_ai_modal_open"] = False


@st.dialog(
    "🌐 مقترحات الترجمة والتصحيح (Cost Plus AI Assistant)",
    width="large",
    dismissible=True,
    on_dismiss=_dismiss_cost_plus_ai_modal,
)
def _show_cost_plus_ai_dialog() -> None:
    """Floating modal displaying 3 distinctly themed proposal panels for a Cost Plus item."""
    row_idx = int(st.session_state.get("cp_ai_modal_row_idx") or 0)
    proposals = st.session_state.get("cp_ai_modal_proposals") or []
    err_msg = str(st.session_state.get("cp_ai_modal_error") or "").strip()

    st.markdown(
        """<style>
        /* Luminous Frosted Pearl-Silver Outer Panel for Cost Plus AI Assistant Dialog (Matching Work Order AI Assistant Theme) */
        [data-testid="stDialog"]:has(.cp-ai-dialog-marker) [role="dialog"],
        [role="dialog"]:has(.cp-ai-dialog-marker),
        [data-testid="stDialog"]:has(.cp-ai-dialog-marker) > div:has([role="dialog"]) {
            background: linear-gradient(155deg, #131c2e 0%, #172235 55%, #111929 100%) !important;
            background-color: #131c2e !important;
            border: 1.5px solid rgba(148, 163, 184, 0.34) !important;
            outline: none !important;
            outline-offset: 0 !important;
            border-radius: 16px !important;
            box-shadow: 0 22px 54px rgba(2, 6, 23, 0.72) !important;
            color: #e2e8f0 !important;
        }
        [data-testid="stDialog"]:has(.cp-ai-dialog-marker) [role="dialog"] > div {
            background: transparent !important;
        }
        /* Collapse the hidden marker/style container so there is no extra blank gap under the title */
        [role="dialog"]:has(.cp-ai-dialog-marker) [data-testid="stElementContainer"]:has(.cp-ai-dialog-marker) {
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }
        /* Calm Centered Sky-Blue Title Bar inside Cost Plus AI Assistant Dialog */
        [data-testid="stDialog"]:has(.cp-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.cp-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.cp-ai-dialog-marker) [data-testid="stDialogHeader"],
        [role="dialog"]:has(.cp-ai-dialog-marker) header {
            width: 100% !important;
            display: flex !important;
            justify-content: center !important;
            align-items: center !important;
            text-align: center !important;
            background: #1b273a !important;
            border: 1px solid rgba(125, 211, 252, 0.28) !important;
            border-radius: 12px !important;
            padding: 10px 44px 10px 18px !important;
            margin-bottom: 14px !important;
            color: #7dd3fc !important;
            font-size: 1.24rem !important;
            font-weight: 800 !important;
            text-shadow: none !important;
        }
        [role="dialog"]:has(.cp-ai-dialog-marker) [slot="title"] *,
        [role="dialog"]:has(.cp-ai-dialog-marker) h1,
        [role="dialog"]:has(.cp-ai-dialog-marker) h2,
        [role="dialog"]:has(.cp-ai-dialog-marker) h3 {
            color: #7dd3fc !important;
            font-weight: 800 !important;
            text-align: center !important;
            justify-content: center !important;
        }
        [role="dialog"]:has(.cp-ai-dialog-marker) button[aria-label="Close"] {
            color: #ffffff !important;
            background: #dc2626 !important;
            border: 1.5px solid #f87171 !important;
            border-radius: 50% !important;
        }
        [role="dialog"]:has(.cp-ai-dialog-marker) button[aria-label="Close"] svg {
            color: #ffffff !important;
            fill: #ffffff !important;
        }
        [role="dialog"]:has(.cp-ai-dialog-marker) button[aria-label="Close"]:hover {
            background: #b91c1c !important;
            color: #ffffff !important;
        }
        /* Independent Calm Proposal Frames (1, 2, 3) */
        .st-key-cp_ai_prop_card_1,
        .st-key-cp_ai_prop_card_2,
        .st-key-cp_ai_prop_card_3 {
            background: linear-gradient(160deg, #182336 0%, #1c283d 100%) !important;
            border: 1.5px solid rgba(125, 211, 252, 0.30) !important;
            border-radius: 13px !important;
            padding: 14px 16px !important;
            margin-bottom: 14px !important;
            box-shadow: 0 6px 18px rgba(2, 6, 23, 0.32), inset 0 1px 0 rgba(226, 232, 240, 0.06) !important;
        }
        .st-key-cp_ai_prop_card_1 button,
        .st-key-cp_ai_prop_card_2 button,
        .st-key-cp_ai_prop_card_3 button {
            background: linear-gradient(135deg, #255b48 0%, #1f4d3d 100%) !important;
            color: #f1f5f9 !important;
            border: 1px solid rgba(110, 185, 148, 0.45) !important;
            font-weight: 800 !important;
            border-radius: 9px !important;
            box-shadow: 0 2px 8px rgba(2, 6, 23, 0.25) !important;
        }
        .st-key-cp_ai_prop_card_1 button:hover,
        .st-key-cp_ai_prop_card_2 button:hover,
        .st-key-cp_ai_prop_card_3 button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .cp-ai-prop-text {
            margin-top: 10px;
            padding: 11px 14px;
            border-radius: 9px;
            background: rgba(15, 23, 42, 0.72);
            border: 1px solid rgba(148, 163, 184, 0.24);
            color: #e2e8f0;
            font-size: 0.94rem;
            font-weight: 500;
            line-height: 1.65;
            white-space: pre-wrap;
            word-break: break-word;
            unicode-bidi: isolate;
        }
        .st-key-cp_ai_close_btn button,
        .st-key-cp_ai_close_empty_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            background-color: #dc2626 !important;
            color: #ffffff !important;
            border: 1.5px solid #f87171 !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
        }
        .st-key-cp_ai_close_btn button p,
        .st-key-cp_ai_close_empty_btn button p,
        .st-key-cp_ai_close_btn button span,
        .st-key-cp_ai_close_empty_btn button span {
            color: #ffffff !important;
        }
        .st-key-cp_ai_close_btn button:hover,
        .st-key-cp_ai_close_empty_btn button:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #991b1b 100%) !important;
            background-color: #b91c1c !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
        }
</style>
<div class="cp-ai-dialog-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    if err_msg:
        st.warning(f"⚠️ {err_msg}")

    if not proposals:
        if not err_msg:
            st.info("ℹ️ Please enter an Item Description first, then click T (Translate) or C (Correct).")
        if st.button("إغلاق", key="cp_ai_close_empty_btn", **_BTN_STRETCH_KWARGS):
            st.session_state["cp_ai_modal_open"] = False
            st.rerun()
        return

    for p_idx, prop in enumerate(proposals, start=1):
        p_label = str(prop.get("label") or f"Proposal {p_idx}")
        p_text = str(prop.get("text") or "")
        card_key = f"cp_ai_prop_card_{p_idx}" if p_idx <= 3 else f"cp_ai_prop_card_{((p_idx - 1) % 3) + 1}"
        p_dir = _detect_text_dir(p_text)
        p_align = "right" if p_dir == "rtl" else "left"
        with st.container(key=card_key):
            pc1, pc2 = st.columns([3.3, 1.1], vertical_alignment="center")
            with pc1:
                st.markdown(
                    f"""<div dir="auto" style="display:inline-block;
                        padding:5px 13px; border-radius:9px; background:rgba(30, 58, 95, 0.38);
                        border:1px solid rgba(125, 211, 252, 0.36); color:#7dd3fc; font-size:0.92rem; font-weight:800;">
                        Proposal {p_idx}: {html.escape(p_label)}
                    </div>""",
                    unsafe_allow_html=True,
                )
            with pc2:
                if st.button(
                    "📥 Use This",
                    key=f"cp_ai_apply_btn_{row_idx}_{p_idx}",
                    **_BTN_STRETCH_KWARGS,
                ):
                    st.session_state["_agr_pending_cp_desc_update"] = (row_idx, p_text)
                    st.session_state["cp_ai_modal_open"] = False
                    show_success_banner(f"تم تطبيق المقترح على وصف بند Cost Plus #{row_idx} بنجاح", scope="screen")
                    st.rerun()
            st.markdown(
                f"""<div class="cp-ai-prop-text" dir="{p_dir}" style="direction:{p_dir}; text-align:{p_align};">{html.escape(p_text)}</div>""",
                unsafe_allow_html=True,
            )

    if st.button("إغلاق (Close)", key="cp_ai_close_btn", **_BTN_STRETCH_KWARGS):
        st.session_state["cp_ai_modal_open"] = False
        st.rerun()


def _dismiss_wo_ai_modal() -> None:
    """Close the Work Order Description AI translation / proofreading floating modal."""
    st.session_state["wo_ai_modal_open"] = False


@st.dialog(
    "🌐 مقترحات الترجمة والتصحيح (Work Order AI Assistant)",
    width="large",
    dismissible=True,
    on_dismiss=_dismiss_wo_ai_modal,
)
def _show_wo_ai_dialog() -> None:
    """Floating modal displaying 3 distinctly themed proposal panels for Work Description / Scope of Work."""
    proposals = st.session_state.get("agr_wo_ai_proposals") or []
    err_msg = str(st.session_state.get("agr_wo_ai_error") or "").strip()

    st.markdown(
        """<style>
        /* Calm Soft Dark Slate Outer Panel for Work Order AI Assistant Dialog */
        [data-testid="stDialog"]:has(.wo-ai-dialog-marker) [role="dialog"],
        [role="dialog"]:has(.wo-ai-dialog-marker),
        [data-testid="stDialog"]:has(.wo-ai-dialog-marker) > div:has([role="dialog"]) {
            background: linear-gradient(155deg, #131c2e 0%, #172235 55%, #111929 100%) !important;
            background-color: #131c2e !important;
            border: 1.5px solid rgba(148, 163, 184, 0.34) !important;
            outline: none !important;
            outline-offset: 0 !important;
            border-radius: 16px !important;
            box-shadow: 0 22px 54px rgba(2, 6, 23, 0.72) !important;
            color: #e2e8f0 !important;
        }
        [data-testid="stDialog"]:has(.wo-ai-dialog-marker) [role="dialog"] > div {
            background: transparent !important;
        }
        /* Collapse the hidden marker/style container so there is no extra blank gap under the title */
        [role="dialog"]:has(.wo-ai-dialog-marker) [data-testid="stElementContainer"]:has(.wo-ai-dialog-marker) {
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
        }
        /* Calm Centered Sky-Blue Title Bar inside Work Order AI Assistant Dialog */
        [data-testid="stDialog"]:has(.wo-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.wo-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.wo-ai-dialog-marker) [data-testid="stDialogHeader"],
        [role="dialog"]:has(.wo-ai-dialog-marker) header {
            width: 100% !important;
            display: flex !important;
            justify-content: center !important;
            align-items: center !important;
            text-align: center !important;
            background: #1b273a !important;
            border: 1px solid rgba(125, 211, 252, 0.28) !important;
            border-radius: 12px !important;
            padding: 10px 44px 10px 18px !important;
            margin-bottom: 14px !important;
            color: #7dd3fc !important;
            font-size: 1.24rem !important;
            font-weight: 800 !important;
            text-shadow: none !important;
        }
        [role="dialog"]:has(.wo-ai-dialog-marker) [slot="title"] *,
        [role="dialog"]:has(.wo-ai-dialog-marker) h1,
        [role="dialog"]:has(.wo-ai-dialog-marker) h2,
        [role="dialog"]:has(.wo-ai-dialog-marker) h3 {
            color: #7dd3fc !important;
            font-weight: 800 !important;
            text-align: center !important;
            justify-content: center !important;
        }
        [role="dialog"]:has(.wo-ai-dialog-marker) button[aria-label="Close"] {
            color: #ffffff !important;
            background: #dc2626 !important;
            border: 1.5px solid #f87171 !important;
            border-radius: 50% !important;
        }
        [role="dialog"]:has(.wo-ai-dialog-marker) button[aria-label="Close"] svg {
            color: #ffffff !important;
            fill: #ffffff !important;
        }
        [role="dialog"]:has(.wo-ai-dialog-marker) button[aria-label="Close"]:hover {
            background: #b91c1c !important;
            color: #ffffff !important;
        }
        /* Independent Calm Proposal Frames (1, 2, 3) */
        .st-key-wo_ai_prop_card_1,
        .st-key-wo_ai_prop_card_2,
        .st-key-wo_ai_prop_card_3 {
            background: linear-gradient(160deg, #182336 0%, #1c283d 100%) !important;
            border: 1.5px solid rgba(125, 211, 252, 0.30) !important;
            border-radius: 13px !important;
            padding: 14px 16px !important;
            margin-bottom: 14px !important;
            box-shadow: 0 6px 18px rgba(2, 6, 23, 0.32), inset 0 1px 0 rgba(226, 232, 240, 0.06) !important;
        }
        .st-key-wo_ai_prop_card_1 button,
        .st-key-wo_ai_prop_card_2 button,
        .st-key-wo_ai_prop_card_3 button {
            background: linear-gradient(135deg, #255b48 0%, #1f4d3d 100%) !important;
            color: #f1f5f9 !important;
            border: 1px solid rgba(110, 185, 148, 0.45) !important;
            font-weight: 800 !important;
            border-radius: 9px !important;
            box-shadow: 0 2px 8px rgba(2, 6, 23, 0.25) !important;
        }
        .st-key-wo_ai_prop_card_1 button:hover,
        .st-key-wo_ai_prop_card_2 button:hover,
        .st-key-wo_ai_prop_card_3 button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .wo-ai-prop-text {
            margin-top: 10px;
            padding: 11px 14px;
            border-radius: 9px;
            background: rgba(15, 23, 42, 0.72);
            border: 1px solid rgba(148, 163, 184, 0.24);
            color: #e2e8f0;
            font-size: 0.94rem;
            font-weight: 500;
            line-height: 1.65;
            white-space: pre-wrap;
            word-break: break-word;
            unicode-bidi: isolate;
        }
        .st-key-wo_ai_close_btn button,
        .st-key-wo_ai_close_empty_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            background-color: #dc2626 !important;
            color: #ffffff !important;
            border: 1.5px solid #f87171 !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
        }
        .st-key-wo_ai_close_btn button p,
        .st-key-wo_ai_close_empty_btn button p,
        .st-key-wo_ai_close_btn button span,
        .st-key-wo_ai_close_empty_btn button span {
            color: #ffffff !important;
        }
        .st-key-wo_ai_close_btn button:hover,
        .st-key-wo_ai_close_empty_btn button:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #991b1b 100%) !important;
            background-color: #b91c1c !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
        }
</style>
<div class="wo-ai-dialog-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    if err_msg:
        st.warning(f"⚠️ {err_msg}")

    if not proposals:
        if not err_msg:
            st.info("ℹ️ Please enter text in Work Description / Scope of Work first, then click Translate or Correct & Refine.")
        if st.button("إغلاق", key="wo_ai_close_empty_btn", **_BTN_STRETCH_KWARGS):
            st.session_state["wo_ai_modal_open"] = False
            st.rerun()
        return

    for p_idx, prop in enumerate(proposals, start=1):
        p_label = str(prop.get("label") or f"Proposal {p_idx}")
        p_text = str(prop.get("text") or "")
        card_key = f"wo_ai_prop_card_{p_idx}" if p_idx <= 3 else f"wo_ai_prop_card_{((p_idx - 1) % 3) + 1}"
        p_dir = _detect_text_dir(p_text)
        p_align = "right" if p_dir == "rtl" else "left"
        with st.container(key=card_key):
            pc1, pc2 = st.columns([3.3, 1.1], vertical_alignment="center")
            with pc1:
                st.markdown(
                    f"""<div dir="auto" style="display:inline-block;
                        padding:5px 13px; border-radius:9px; background:rgba(30, 58, 95, 0.38);
                        border:1px solid rgba(125, 211, 252, 0.36); color:#7dd3fc; font-size:0.92rem; font-weight:800;">
                        Proposal {p_idx}: {html.escape(p_label)}
                    </div>""",
                    unsafe_allow_html=True,
                )
            with pc2:
                if st.button(
                    "📥 Use This",
                    key=f"wo_ai_apply_btn_{p_idx}",
                    **_BTN_STRETCH_KWARGS,
                ):
                    st.session_state["_agr_pending_wo_desc_update"] = p_text
                    st.session_state["agr_wo_ai_applied_notice"] = "✅ Proposal applied to Work Description / Scope of Work."
                    st.session_state["wo_ai_modal_open"] = False
                    show_success_banner("تم تطبيق المقترح على وصف الأعمال بنجاح", scope="screen")
                    st.rerun()
            st.markdown(
                f"""<div class="wo-ai-prop-text" dir="{p_dir}" style="direction:{p_dir}; text-align:{p_align};">{html.escape(p_text)}</div>""",
                unsafe_allow_html=True,
            )

    if st.button("إغلاق (Close)", key="wo_ai_close_btn", **_BTN_STRETCH_KWARGS):
        st.session_state["wo_ai_modal_open"] = False
        st.rerun()


# ═════════════════════════════════════════════════════════════════════════════
# Main UI Renderer
# ═════════════════════════════════════════════════════════════════════════════

def render_agreement_wo_section() -> None:
    """
    Render the standalone 'Petromaint Agreement and Work Orders {CSA}' interface.
    """
    # ── Session state initialization (strictly standalone keys) ──
    if "agr_excel_path" not in st.session_state:
        st.session_state["agr_excel_path"] = DEFAULT_EXCEL_PATH
    if "agr_sheet_name" not in st.session_state:
        st.session_state["agr_sheet_name"] = ""
    if "agr_cart" not in st.session_state:
        st.session_state["agr_cart"] = {}
    if "agr_draft" not in st.session_state:
        st.session_state["agr_draft"] = {}
    if "agr_cart_ver" not in st.session_state:
        st.session_state["agr_cart_ver"] = 0
    if "agr_cost_plus_count" not in st.session_state:
        st.session_state["agr_cost_plus_count"] = 0
    if "agr_cost_plus_items" not in st.session_state:
        st.session_state["agr_cost_plus_items"] = []
    if "pending_delete_cost_plus_idx" not in st.session_state:
        st.session_state["pending_delete_cost_plus_idx"] = None
    if "play_delete_cost_plus_beep" not in st.session_state:
        st.session_state["play_delete_cost_plus_beep"] = False
    if "agr_wo_mgr_pending_del_rec" not in st.session_state:
        st.session_state["agr_wo_mgr_pending_del_rec"] = None
    if "play_delete_wo_beep" not in st.session_state:
        st.session_state["play_delete_wo_beep"] = False
    if "agr_wo_mgr_preview_rec" not in st.session_state:
        st.session_state["agr_wo_mgr_preview_rec"] = None
    if "agr_projects_mgr_open" not in st.session_state:
        st.session_state["agr_projects_mgr_open"] = False
    if "agr_proj_pending_del_name" not in st.session_state:
        st.session_state["agr_proj_pending_del_name"] = ""
    if "play_delete_proj_beep" not in st.session_state:
        st.session_state["play_delete_proj_beep"] = False
    if "opened_wo_key" not in st.session_state:
        st.session_state["opened_wo_key"] = None
    if "_agr_last_mgr_select" not in st.session_state:
        st.session_state["_agr_last_mgr_select"] = ""
    if "wo_edit_mode" not in st.session_state:
        st.session_state["wo_edit_mode"] = False
    if "editing_wo_original_key" not in st.session_state:
        st.session_state["editing_wo_original_key"] = None
    if "wo_form_hydration_ver" not in st.session_state:
        st.session_state["wo_form_hydration_ver"] = 0
    if "agr_wo_notes_input" not in st.session_state:
        st.session_state["agr_wo_notes_input"] = ""
    if "wo_items_snapshot" not in st.session_state:
        st.session_state["wo_items_snapshot"] = []
    if "wo_items_draft" not in st.session_state:
        st.session_state["wo_items_draft"] = []
    if "wo_items_editor_ver" not in st.session_state:
        st.session_state["wo_items_editor_ver"] = 0
    if "wo_items_source_sig" not in st.session_state:
        st.session_state["wo_items_source_sig"] = ""
    if "has_pending_qty_edits" not in st.session_state:
        st.session_state["has_pending_qty_edits"] = False
    if "wo_lifecycle_mode" not in st.session_state:
        st.session_state["wo_lifecycle_mode"] = "create"
    if "manager_edit_wo_id" not in st.session_state:
        st.session_state["manager_edit_wo_id"] = ""
    if "manager_qty_snapshot" not in st.session_state:
        st.session_state["manager_qty_snapshot"] = []
    if "manager_qty_draft" not in st.session_state:
        st.session_state["manager_qty_draft"] = []
    if "manager_qty_editor_ver" not in st.session_state:
        st.session_state["manager_qty_editor_ver"] = 0
    if "manager_edit_snapshot" not in st.session_state:
        st.session_state["manager_edit_snapshot"] = {}
    if "manager_edit_draft" not in st.session_state:
        st.session_state["manager_edit_draft"] = {}
    if "manager_edit_version" not in st.session_state:
        st.session_state["manager_edit_version"] = 0
    if "show_mgr_qty_confirm_popup" not in st.session_state:
        st.session_state["show_mgr_qty_confirm_popup"] = False
    if "play_mgr_qty_confirm_beep" not in st.session_state:
        st.session_state["play_mgr_qty_confirm_beep"] = False
    if "wo_manager_expanded" not in st.session_state:
        st.session_state["wo_manager_expanded"] = False
    if "prev_wo_manager_expanded" not in st.session_state:
        st.session_state["prev_wo_manager_expanded"] = False
    if "wo_package_panel_open" not in st.session_state:
        st.session_state["wo_package_panel_open"] = False
    if "is_creating_wo" not in st.session_state:
        st.session_state["is_creating_wo"] = False
    if "is_editing_wo" not in st.session_state:
        st.session_state["is_editing_wo"] = False
    if "agr_wo_copy_panel_open" not in st.session_state:
        st.session_state["agr_wo_copy_panel_open"] = False
    if "agr_wo_copy_seg_ver" not in st.session_state:
        st.session_state["agr_wo_copy_seg_ver"] = 0
    if "show_cancel_wo_creation_modal" not in st.session_state:
        st.session_state["show_cancel_wo_creation_modal"] = False
    if "play_cancel_wo_creation_beep" not in st.session_state:
        st.session_state["play_cancel_wo_creation_beep"] = False

    # Apply any committed Cost Plus quantity edits from Work Order Items BEFORE number_input widgets render
    _pending_cp_qty_updates = st.session_state.pop("_agr_pending_cp_qty_updates", None)
    if isinstance(_pending_cp_qty_updates, dict):
        for _cp_k, _cp_q in _pending_cp_qty_updates.items():
            try:
                _cp_idx_u = int(_cp_k)
                if _cp_idx_u >= 1:
                    st.session_state[f"agr_cp_qty_{_cp_idx_u}"] = round(max(0.0, clean_float(_cp_q, 0.0)), 2)
            except (TypeError, ValueError):
                pass

    if st.session_state.pop("_agr_reset_wo_mgr_select", False):
        st.session_state["agr_wo_mgr_select"] = _WO_NONE_OPTION

    _pending_proj_val = st.session_state.pop("_agr_pending_project_site_val", None)
    if _pending_proj_val is not None:
        st.session_state["agr_wo_project_site_input"] = str(_pending_proj_val) or _PROJECT_NONE_OPTION

    # Apply confirmed Cost Plus row deletion BEFORE instantiating any Cost Plus widgets
    _commit_del_cp_idx = st.session_state.pop("_agr_commit_delete_cost_plus_idx", None)
    if _commit_del_cp_idx is not None:
        _execute_delete_cost_plus_row(int(_commit_del_cp_idx))

    # Apply selected Cost Plus AI proposal BEFORE instantiating any Cost Plus description widgets
    _pending_cp_desc_upd = st.session_state.pop("_agr_pending_cp_desc_update", None)
    if isinstance(_pending_cp_desc_upd, (list, tuple)) and len(_pending_cp_desc_upd) == 2:
        _upd_idx, _upd_txt = _pending_cp_desc_upd
        if int(_upd_idx or 0) >= 1:
            _upd_i = int(_upd_idx)
            _upd_s = str(_upd_txt or "")
            _is_mgr_cp_ai = str(st.session_state.get("cp_popup_target_mode") or "create") == "manage_edit"
            if not _is_mgr_cp_ai:
                st.session_state[f"agr_cp_desc_{_upd_i}"] = _upd_s
            st.session_state[f"cp_dlg_desc_{_upd_i}"] = _upd_s
            _ai_cp_key = "mgr_cp_popup_items" if _is_mgr_cp_ai else "agr_cost_plus_items"
            _cur_cp_list = [
                dict(it) for it in (st.session_state.get(_ai_cp_key) or [])
                if isinstance(it, dict)
            ]
            for _cp_rec in _cur_cp_list:
                if int(_cp_rec.get("index", 0) or 0) == _upd_i:
                    _cp_rec["Description"] = _upd_s.strip()
                    break
            st.session_state[_ai_cp_key] = _cur_cp_list
            st.session_state["_cp_dlg_force_rehydrate"] = True

    # Apply selected Work Description AI proposal BEFORE instantiating Work Description widget
    _pending_wo_desc_upd = st.session_state.pop("_agr_pending_wo_desc_update", None)
    if _pending_wo_desc_upd is not None:
        st.session_state["agr_wo_work_desc"] = str(_pending_wo_desc_upd)
        st.session_state["_agr_wo_desc_just_applied"] = True

    # Mount browser localStorage bridge (hydrate once on fresh session, write on mutations)
    mount_wo_local_storage_bridge()

    # Apply pending Work Order load / cancel-edit BEFORE instantiating Cart, Cost Plus, or Form widgets
    _pending_wo_load = st.session_state.pop("_agr_pending_wo_load", None)
    if isinstance(_pending_wo_load, dict):
        _rec = migrate_wo_record(copy.deepcopy(_pending_wo_load))
        if _rec is not None:
            st.session_state["wo_form_hydration_ver"] = int(st.session_state.get("wo_form_hydration_ver", 0)) + 1
            st.session_state["wo_edit_mode"] = True
            st.session_state["editing_wo_original_key"] = _rec["id"]
            st.session_state["agr_wo_editing_id"] = _rec["id"]
            st.session_state["agr_wo_editing_number"] = _rec["wo_number"]
            _set_stage1_wo_segments(_rec["wo_number"], bump_version=True)
            st.session_state["wo_backdated_pending"] = False
            st.session_state["wo_backdated_payload"] = None
            try:
                st.session_state["agr_wo_issue_date_input"] = datetime.date.fromisoformat(
                    str(_rec.get("issue_date") or "")[:10]
                )
            except Exception:
                st.session_state["agr_wo_issue_date_input"] = datetime.date.today()
            _loaded_ps = str(_rec.get("project_site") or "").strip()
            st.session_state["agr_wo_project_site_input"] = _loaded_ps if _loaded_ps else _PROJECT_NONE_OPTION
            st.session_state["agr_wo_contractor_input"] = _rec.get("contractor", "")
            st.session_state["agr_wo_location_input"] = _rec.get("location", "")
            _loaded_wt = str(_rec.get("type") or _rec.get("classification") or "").strip()
            st.session_state["agr_wo_type_input"] = _loaded_wt if (_loaded_wt and _loaded_wt != _WO_TYPE_NONE_OPTION) else _WO_TYPE_NONE_OPTION
            st.session_state["agr_wo_duration_input"] = _rec.get("duration", "")
            st.session_state["agr_wo_work_desc"] = _rec.get("work_description", "")
            st.session_state["agr_wo_notes_input"] = str(_rec.get("notes") or "")

            # Restore Agreement items into Cart & Draft
            _lookup_now: Dict[str, Dict[str, Any]] = st.session_state.get("agr_row_lookup", {})
            _code_desc_to_rk: Dict[tuple, str] = {}
            _code_to_rk: Dict[str, str] = {}
            for _lk_rk, _lk_v in _lookup_now.items():
                if not isinstance(_lk_v, dict):
                    continue
                _ic = clean_cell_str(_lk_v.get("Item_Code", ""))
                _ds = clean_cell_str(_lk_v.get("Description", ""))
                if _ic:
                    _code_desc_to_rk[(_ic, _ds)] = _lk_rk
                    _code_to_rk.setdefault(_ic, _lk_rk)

            _new_cart: Dict[str, Dict[str, Any]] = {}
            _new_draft: Dict[str, Dict[str, Any]] = {}
            _cp_rows_to_load: List[Dict[str, Any]] = []

            for _i_idx, _it in enumerate(copy.deepcopy(_rec.get("items", [])), start=1):
                if str(_it.get("Source", "")).strip() == "Cost Plus":
                    _cp_rows_to_load.append(_it)
                    continue
                _ic = clean_cell_str(_it.get("Item_Code", ""))
                _ds = clean_cell_str(_it.get("Description", ""))
                _rk = clean_cell_str(_it.get("row_key", ""))
                if not _rk or _rk not in _lookup_now:
                    _rk = _code_desc_to_rk.get((_ic, _ds)) or _code_to_rk.get(_ic) or f"loaded_{_i_idx}_{_ic or 'item'}"
                _q = round(clean_float(_it.get("W.O Qty", 0.0), 0.0), 2)
                _p = round(clean_float(_it.get("Unit_Price", 0.0), 0.0), 2)
                _t = round(_q * _p, 2)
                _rt = clean_cell_str(_it.get("Rate_Type", "")) or "—"
                _new_cart[_rk] = {
                    "Item_Code": _ic,
                    "Description": _ds,
                    "Unit": clean_cell_str(_it.get("Unit", "")),
                    "Unit_Price": _p,
                    "selected_price_col": _rt,
                    "qty": _q,
                    "Total_Price": _t,
                }
                _new_draft[_rk] = {
                    "selected_price_col": _rt,
                    "qty": _q,
                }

            st.session_state["agr_cart"] = _new_cart
            st.session_state["agr_draft"] = _new_draft
            st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1

            # Restore Cost Plus items safely
            _execute_clear_all_cost_plus()
            st.session_state["_agr_suppress_cp_add_toast_once"] = True
            st.session_state["agr_cost_plus_count"] = len(_cp_rows_to_load)
            _loaded_cp_items: List[Dict[str, Any]] = []
            for _cp_i, _cp_it in enumerate(_cp_rows_to_load, start=1):
                _d_val = clean_cell_str(_cp_it.get("Description", ""))
                _u_val = clean_cell_str(_cp_it.get("Unit", ""))
                _q_val = round(clean_float(_cp_it.get("W.O Qty", 0.0), 0.0), 2)
                _r_val = round(clean_float(_cp_it.get("Unit_Price", 0.0), 0.0), 2)
                st.session_state[f"agr_cp_desc_{_cp_i}"] = _d_val
                if _u_val and _u_val != "—":
                    st.session_state[f"cost_plus_unit_{_cp_i}"] = _u_val
                st.session_state[f"agr_cp_qty_{_cp_i}"] = _q_val
                st.session_state[f"agr_cp_rate_{_cp_i}"] = _r_val
                _loaded_cp_items.append(
                    {
                        "index": _cp_i,
                        "Description": _d_val,
                        "Unit": _u_val if (_u_val and _u_val != "—") else "m²",
                        "Quantity": _q_val,
                        "Unit_Cost": _r_val,
                        "Total": round(_q_val * _r_val, 2),
                    }
                )
            st.session_state["agr_cost_plus_items"] = _loaded_cp_items
            st.session_state["_cp_dlg_force_rehydrate"] = True

            st.session_state["agr_last_wo"] = _rec
            _clear_wo_ai_proposals()
            st.session_state["agr_wo_success_msg"] = (
                f"✏️ Loaded saved Work Order '{_rec['wo_number']}' into Work Order Generation Form for editing."
            )
            show_success_banner(f"تم تحميل أمر الشغل '{_rec['wo_number']}' بنجاح", scope="screen")

    if st.session_state.pop("_agr_pending_wo_cancel_edit", False):
        # Discard pending edit changes without overwriting the saved record and return to Work Orders Manager
        st.session_state["wo_edit_mode"] = False
        st.session_state["wo_package_panel_open"] = False
        st.session_state["is_creating_wo"] = False
        st.session_state["editing_wo_original_key"] = None
        st.session_state["opened_wo_key"] = None
        st.session_state["agr_wo_editing_id"] = ""
        st.session_state["agr_wo_editing_number"] = ""
        st.session_state["agr_wo_mgr_select"] = _WO_NONE_OPTION
        st.session_state["_agr_last_mgr_select"] = _WO_NONE_OPTION
        st.session_state["agr_cart"] = {}
        st.session_state["agr_draft"] = {}
        st.session_state["agr_cart_sync_payload"] = ""
        st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
        st.session_state["wo_items_snapshot"] = []
        st.session_state["wo_items_draft"] = []
        st.session_state["wo_items_source_sig"] = ""
        st.session_state["has_pending_qty_edits"] = False
        st.session_state["wo_items_editor_ver"] = int(st.session_state.get("wo_items_editor_ver", 0)) + 1
        _execute_clear_all_cost_plus()
        _set_stage1_wo_segments(suggest_next_wo_number(get_wo_history()), bump_version=True)
        st.session_state["wo_backdated_pending"] = False
        st.session_state["wo_backdated_payload"] = None
        st.session_state["agr_wo_issue_date_input"] = datetime.date.today()
        st.session_state["agr_wo_project_site_input"] = _PROJECT_NONE_OPTION
        st.session_state["agr_wo_contractor_input"] = ""
        st.session_state["agr_wo_location_input"] = ""
        st.session_state["agr_wo_type_input"] = _WO_TYPE_NONE_OPTION
        st.session_state["agr_wo_duration_input"] = ""
        st.session_state["agr_wo_work_desc"] = ""
        st.session_state["agr_wo_notes_input"] = ""
        st.session_state["agr_wo_ai_applied_notice"] = ""
        _clear_wo_ai_proposals()
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            st.session_state[_exp_key("agr_hist_exp")] = True
        st.session_state["_agr_scroll_target"] = "wo_mgr"

    if st.session_state.pop("_agr_pending_wo_reset_after_save", False):
        # Clear Agreement Cart, Draft, Search, Filter & Pagination so Agreement Items returns to initial fresh state
        st.session_state["agr_cart"] = {}
        st.session_state["agr_draft"] = {}
        st.session_state["agr_cart_sync_payload"] = ""
        st.session_state["agr_search_query"] = ""
        st.session_state["agr_section_filter"] = "Show all"
        st.session_state["agr_page"] = 1
        st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
        st.session_state["wo_items_snapshot"] = []
        st.session_state["wo_items_draft"] = []
        st.session_state["wo_items_source_sig"] = ""
        st.session_state["has_pending_qty_edits"] = False
        st.session_state["show_woi_qty_confirm_popup"] = False
        st.session_state["play_woi_qty_confirm_beep"] = False
        st.session_state["wo_lifecycle_mode"] = "create"
        st.session_state["wo_items_editor_ver"] = int(st.session_state.get("wo_items_editor_ver", 0)) + 1
        # Clear all Cost Plus rows & inputs
        _execute_clear_all_cost_plus()
        # Reset Work Order Generation Form inputs for a new Work Order
        st.session_state["wo_edit_mode"] = False
        st.session_state["wo_package_panel_open"] = False
        st.session_state["is_creating_wo"] = False
        st.session_state["editing_wo_original_key"] = None
        st.session_state["opened_wo_key"] = None
        st.session_state["agr_wo_editing_id"] = ""
        st.session_state["agr_wo_editing_number"] = ""
        st.session_state["wo_backdated_pending"] = False
        st.session_state["wo_backdated_payload"] = None
        _set_stage1_wo_segments(suggest_next_wo_number(get_wo_history()), bump_version=True)
        st.session_state["agr_wo_issue_date_input"] = datetime.date.today()
        st.session_state["agr_wo_project_site_input"] = _PROJECT_NONE_OPTION
        st.session_state["agr_wo_contractor_input"] = ""
        st.session_state["agr_wo_location_input"] = ""
        st.session_state["agr_wo_type_input"] = _WO_TYPE_NONE_OPTION
        st.session_state["agr_wo_duration_input"] = ""
        st.session_state["agr_wo_work_desc"] = ""
        st.session_state["agr_wo_notes_input"] = ""
        st.session_state["agr_wo_ai_applied_notice"] = ""
        _clear_wo_ai_proposals()

    if "agr_changelog" not in st.session_state:
        st.session_state["agr_changelog"] = pd.DataFrame()
    if "agr_sync_status" not in st.session_state:
        st.session_state["agr_sync_status"] = ""
    if "agr_last_wo" not in st.session_state:
        st.session_state["agr_last_wo"] = None
    if "agr_page" not in st.session_state:
        st.session_state["agr_page"] = 1

    # ── 1. Automatic Real-Time Sync (Lightweight mtime+size check on every rerun) ──
    _excel_path_live = st.session_state["agr_excel_path"]
    _upload_meta_auto = load_upload_meta()
    _excel_exists_auto = bool(_excel_path_live) and os.path.exists(_excel_path_live)

    if _upload_meta_auto and _excel_exists_auto:
        try:
            _st_stat = os.stat(_excel_path_live)
            _cur_file_sig = (int(_st_stat.st_mtime_ns), int(_st_stat.st_size))
        except Exception:
            _cur_file_sig = None

        _need_auto_sync = (
            (not st.session_state.get("agr_synced_once", False))
            or (st.session_state.get("agr_last_file_sig") != _cur_file_sig)
            or (not os.path.exists(JSON_CACHE_PATH))
            or (not isinstance(st.session_state.get("agr_df"), pd.DataFrame))
            or st.session_state["agr_df"].empty
        )

        if _need_auto_sync:
            df_synced, chg_df, status_msg, used_sheet = sync_agreement_excel(
                excel_path=_excel_path_live,
                force=False,
                sheet_name=st.session_state.get("agr_sheet_name") or None,
            )
            try:
                _disk_md5_auto = compute_file_md5(_excel_path_live)
                if _disk_md5_auto and _disk_md5_auto != str(_upload_meta_auto.get("md5", "")).strip():
                    save_upload_meta(
                        filename=str(_upload_meta_auto.get("filename") or "agreement.xlsx"),
                        md5_hex=_disk_md5_auto,
                        sheet_name=used_sheet,
                        rows_count=len(df_synced),
                    )
            except Exception:
                pass
            st.session_state["agr_df"] = df_synced
            st.session_state["agr_sheet_name"] = used_sheet
            up_fname = str(_upload_meta_auto.get("filename") or "")
            st.session_state["agr_sync_status"] = (
                f"{status_msg} [Uploaded: {up_fname}]" if up_fname else status_msg
            )
            if not chg_df.empty:
                st.session_state["agr_changelog"] = chg_df
            st.session_state["agr_has_uploaded"] = True
            st.session_state["agr_last_file_sig"] = _cur_file_sig
            st.session_state["agr_synced_once"] = True
    else:
        st.session_state["agr_df"] = pd.DataFrame()
        st.session_state["agr_sheet_name"] = ""
        st.session_state["agr_has_uploaded"] = False
        st.session_state["agr_last_file_sig"] = None
        st.session_state["agr_sync_status"] = (
            "⚠️ No uploaded Agreement Excel file — please upload a valid Excel file (.xlsx) below."
        )
        st.session_state["agr_synced_once"] = True

    # Show 3-second green success panel after a valid Excel upload
    _ok_toast = st.session_state.pop("agr_upload_success_toast", None)
    if isinstance(_ok_toast, dict):
        _render_upload_success_toast(
            filename=str(_ok_toast.get("filename", "")),
            rows_count=int(_ok_toast.get("rows", 0)),
            sheet_name=str(_ok_toast.get("sheet", "")),
        )

    # ── Prompt #46: Central Create/Edit Focus Lock Mode Flags & Top Status Banner ──
    _pending_collapse_mode = str(st.session_state.pop("_agr_pending_collapse_mode", "") or "").strip()
    if _pending_collapse_mode in ("create", "edit"):
        _collapse_locked_sections_for_mode(_pending_collapse_mode)
    is_creating_wo, is_editing_wo = _sync_wo_workflow_mode_flags()
    _pending_open_exp = str(st.session_state.pop("_agr_pending_open_expander", "") or "").strip()
    if _pending_open_exp == "agr_hist_exp" and not is_creating_wo:
        st.session_state["wo_manager_expanded"] = True
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            st.session_state[_exp_key("agr_hist_exp")] = True
    elif _pending_open_exp == "agr_wo_sf_exp" and not (is_creating_wo or is_editing_wo) and not _has_active_mgr_wo_edit_state():
        st.session_state["wo_sf_expanded"] = True
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            st.session_state[_exp_key("agr_wo_sf_exp")] = True
    _wo_any_focus_lock = is_creating_wo or is_editing_wo
    _render_wo_workflow_lock_banner(is_creating_wo, is_editing_wo)

    # ── 2. Persistent Change-Detection Warning Banner ──
    chg_df_live: pd.DataFrame = st.session_state.get("agr_changelog", pd.DataFrame())
    if isinstance(chg_df_live, pd.DataFrame) and not chg_df_live.empty:
        st.warning(
            f"⚠️ **{len(chg_df_live)} change(s) detected in the Agreement Excel file compared to the previous cached version!** "
            "Review the details below."
        )
        _chg_ek = _exp_key("agr_changes_exp")
        _enforce_locked_expander_state(_chg_ek, allow_in_edit=False)
        if _wo_any_focus_lock:
            _render_locked_section_bar(
                f"🔎 View Detected Changes ({len(chg_df_live)} change(s))",
                "locked_bar_agr_changes_exp",
            )
        else:
            chg_exp_kwargs: Dict[str, Any] = {"expanded": False}
            if _EXPANDER_SUPPORTS_ON_CHANGE:
                chg_exp_kwargs["key"] = _chg_ek
                chg_exp_kwargs["on_change"] = _on_locked_expander_change
                chg_exp_kwargs["args"] = (_chg_ek,)
                chg_exp_kwargs["kwargs"] = {"allow_in_edit": False}
            with st.expander(f"🔎 View Detected Changes ({len(chg_df_live)} change(s))", **chg_exp_kwargs):
                if (not _EXPANDER_SUPPORTS_ON_CHANGE) or st.session_state.get(_chg_ek, False):
                    st.dataframe(chg_df_live, hide_index=True, **_DF_STRETCH_KWARGS)
                    if st.button(
                        "✔️ Dismiss Changes Banner",
                        key="agr_dismiss_chg_btn",
                        disabled=_wo_any_focus_lock,
                    ):
                        if _wo_any_focus_lock:
                            _trigger_wo_workflow_lock_rule03()
                            st.rerun()
                        st.session_state["agr_changelog"] = pd.DataFrame()
                        st.rerun()

    # ── 3. Direct Excel Upload Control (Polished Compact Card) ──
    _has_persisted_up, _persisted_meta, _ = is_uploaded_file_synced(
        st.session_state["agr_excel_path"]
    )
    _show_persisted_card = (
        _has_persisted_up
        and isinstance(_persisted_meta, dict)
        and not st.session_state.get("agr_uploader_had_file", False)
    )

    uploaded_xlsx = None
    _is_mgr_editing_any_top = is_editing_wo
    _up_panel_col, _up_proj_btn_col = st.columns([3.8, 1.2], gap="medium", vertical_alignment="center")
    with _up_panel_col:
        with st.container(key="agr_upload_panel"):
            if _show_persisted_card:
                _p_fname = str(_persisted_meta.get("filename") or "agreement.xlsx")
                _p_rows = int(_persisted_meta.get("rows_count") or 0)
                _p_at = str(_persisted_meta.get("uploaded_at") or "")
                try:
                    _p_kb = os.path.getsize(st.session_state["agr_excel_path"]) / 1024.0
                    _p_size_txt = f"{_p_kb:.1f} KB"
                except Exception:
                    _p_size_txt = ""

                st.markdown(
                    f"""<div class="agr-up-panel-hdr">
                        <span class="agr-up-panel-title">📤 Upload Agreement Excel File (.xlsx):</span>
                        <span class="agr-up-status-pill">✅ Uploaded &amp; Synced{f' ({html.escape(_p_at)})' if _p_at else ''}</span>
                    </div>""",
                    unsafe_allow_html=True,
                )
                _chip_row_kwargs: Dict[str, Any] = {"key": "agr_upload_chip_row"}
                if "horizontal" in inspect.signature(st.container).parameters:
                    _chip_row_kwargs["horizontal"] = True
                    _chip_row_kwargs["horizontal_alignment"] = "left"
                    _chip_row_kwargs["vertical_alignment"] = "center"
                with st.container(**_chip_row_kwargs):
                    st.markdown(
                        f"""<div class="agr-up-file-pill">
                            <span>📄 <strong style="color:#ffffff;">{html.escape(_p_fname)}</strong></span>
                            {f'<span style="color:#94a3b8;">&nbsp;•&nbsp; {_p_size_txt}</span>' if _p_size_txt else ''}
                            <span style="color:#6ee7b7;">&nbsp;•&nbsp; {_p_rows} items</span>
                        </div>""",
                        unsafe_allow_html=True,
                    )
                    if st.button(
                        "✕",
                        key="agr_remove_uploaded_file_btn",
                        disabled=_wo_any_focus_lock,
                        help=(
                            _WO_LOCK_RULE03_MSG
                            if _wo_any_focus_lock
                            else "Remove uploaded Excel file"
                        ),
                    ):
                        if _wo_any_focus_lock:
                            _trigger_wo_workflow_lock_rule03()
                            st.rerun()
                        st.session_state["pending_delete_action"] = "remove_uploaded_file"
                        st.session_state["pending_delete_cost_plus_idx"] = None
                        st.session_state["pending_delete_agr_rk"] = None
                        st.session_state["play_delete_cost_plus_beep"] = True
                        st.rerun()
            else:
                uploaded_xlsx = st.file_uploader(
                    "📤 Upload Agreement Excel File (.xlsx):",
                    type=["xlsx"],
                    key="agr_file_uploader",
                    disabled=_wo_any_focus_lock,
                )
    with _up_proj_btn_col:
        if st.button(
            "⚙️ Projects Name Manager",
            key="agr_open_projects_mgr_btn",
            disabled=_wo_any_focus_lock,
            help=(
                _WO_LOCK_RULE03_MSG
                if _wo_any_focus_lock
                else "Open Projects Name Manager (Projects, Contractors & Budget AFE)"
            ),
            width="stretch",
        ):
            trigger_open_projects_manager_action()

    if not _show_persisted_card and uploaded_xlsx is None:
        st.session_state["agr_last_processed_upload_token"] = None
        if st.session_state.get("agr_uploader_had_file", False):
            st.session_state["agr_uploader_had_file"] = False
            st.session_state["agr_df"] = pd.DataFrame()
            st.session_state["agr_sheet_name"] = ""
            st.session_state["agr_has_uploaded"] = False
            st.session_state["agr_last_file_sig"] = None
            st.session_state["agr_cart"] = {}
            st.session_state["agr_cart_ver"] += 1
            st.session_state["agr_sync_status"] = (
                "⚠️ No uploaded Agreement Excel file — please upload a valid Excel file (.xlsx) below."
            )
            try:
                if os.path.exists(UPLOAD_META_PATH):
                    os.remove(UPLOAD_META_PATH)
            except Exception:
                pass
            st.rerun()
    elif uploaded_xlsx is not None:
        uploaded_bytes = uploaded_xlsx.getvalue()
        uploaded_md5 = hashlib.md5(uploaded_bytes).hexdigest()
        upload_token = (
            getattr(uploaded_xlsx, "file_id", None),
            getattr(uploaded_xlsx, "name", ""),
            len(uploaded_bytes),
            uploaded_md5,
        )
        if st.session_state.get("agr_last_processed_upload_token") != upload_token:
            st.session_state["agr_last_processed_upload_token"] = upload_token

            cur_df_ref = st.session_state.get("agr_df")
            if isinstance(cur_df_ref, pd.DataFrame) and not cur_df_ref.empty:
                cur_df_clean = clean_exact_dataframe(cur_df_ref)
                expected_upload_cols = [
                    c for c in cur_df_clean.columns
                    if not str(c).startswith("_") and str(c).strip().lower() not in FORBIDDEN_UPLOAD_COLS
                ]
            else:
                expected_upload_cols = ["Item", "Description", "Unit", "Supply & Apply", "Manpower"]

            try:
                is_ok, found_hdrs, diff_list, chk_sheet = validate_uploaded_excel_headers(
                    file_bytes=uploaded_bytes,
                    expected_cols=expected_upload_cols,
                    sheet_name=None,
                )
            except Exception as val_exc:
                is_ok = False
                found_hdrs = []
                diff_list = [f"Could not read the uploaded Excel file: {val_exc}"]
                chk_sheet = ""

            if not is_ok:
                play_warning_sound(force=True)
                _render_upload_error_modal(
                    expected_cols=expected_upload_cols,
                    found_cols=found_hdrs,
                    diffs=diff_list,
                    filename=getattr(uploaded_xlsx, "name", "uploaded.xlsx"),
                    sheet_name=chk_sheet,
                )
            else:
                st.session_state["agr_uploader_had_file"] = True
                ensure_data_dir()
                target_xlsx = st.session_state["agr_excel_path"] or DEFAULT_EXCEL_PATH
                os.makedirs(os.path.dirname(os.path.abspath(target_xlsx)), exist_ok=True)
                with open(target_xlsx, "wb") as f_out:
                    f_out.write(uploaded_bytes)
                df_synced, chg_df, status_msg, used_sheet = sync_agreement_excel(
                    excel_path=target_xlsx,
                    force=True,
                    sheet_name=None,
                )
                up_name = getattr(uploaded_xlsx, "name", "agreement.xlsx")
                save_upload_meta(
                    filename=up_name,
                    md5_hex=uploaded_md5,
                    sheet_name=used_sheet,
                    rows_count=len(df_synced),
                )
                show_success_banner(f"تم رفع ومزامنة ملف الإكسيل ({up_name}) بنجاح", scope="screen")
                st.session_state["agr_df"] = df_synced
                st.session_state["agr_sheet_name"] = used_sheet
                st.session_state["agr_sync_status"] = f"{status_msg} [Uploaded: {up_name}]"
                st.session_state["agr_has_uploaded"] = True
                try:
                    _st_up = os.stat(target_xlsx)
                    st.session_state["agr_last_file_sig"] = (int(_st_up.st_mtime_ns), int(_st_up.st_size))
                except Exception:
                    st.session_state["agr_last_file_sig"] = None
                st.session_state["agr_synced_once"] = True
                st.session_state["agr_cart"] = {}
                st.session_state["agr_cart_ver"] += 1
                st.session_state["agr_page"] = 1
                if not chg_df.empty:
                    st.session_state["agr_changelog"] = chg_df
                st.session_state["agr_upload_success_toast"] = {
                    "filename": up_name,
                    "rows": len(df_synced),
                    "sheet": used_sheet,
                }
                st.rerun()

    has_upload_live, _upload_meta_live, _upload_err_live = is_uploaded_file_synced(
        st.session_state["agr_excel_path"]
    )
    agr_df: pd.DataFrame = st.session_state.get("agr_df", pd.DataFrame())
    if (not has_upload_live) or agr_df is None or agr_df.empty:
        st.info(
            "📤 Please upload a valid **Agreement Excel file (.xlsx)** with columns "
            "`Item`, `Description`, `Unit`, `Supply & Apply`, `Manpower` to load the items table and generate Work Orders."
        )
        return

    agr_df = clean_exact_dataframe(agr_df)

    excel_cols = [
        c for c in agr_df.columns
        if not str(c).startswith("_") and c not in ("Select", "Req. Quantity", "اختيار", "الكمية المطلوبة")
    ]
    roles = resolve_column_roles(agr_df[excel_cols])
    code_col = roles["code_col"]
    desc_col = roles["desc_col"]
    unit_col = roles["unit_col"]
    price_cols = roles["price_cols"]
    numeric_cols = roles["numeric_cols"]

    key_map = build_unique_key_map(agr_df[excel_cols])
    all_rows = []
    section_titles: List[str] = []
    seen_sections: set = set()
    current_section: str = ""
    for u_key, r_dict in key_map.items():
        row_copy = {c: r_dict.get(c, "") for c in excel_cols}
        row_copy["_row_key"] = u_key
        code_val_r = clean_cell_str(row_copy.get(code_col, "")) if code_col else ""
        desc_val_r = clean_cell_str(row_copy.get(desc_col, "")) if desc_col else ""
        unit_val_r = clean_cell_str(row_copy.get(unit_col, "")) if unit_col else ""
        all_prices_empty_r = (
            all(clean_cell_str(row_copy.get(pc, "")) == "" for pc in price_cols)
            if price_cols else True
        )
        is_sec_banner_r = (code_val_r == "") and (unit_val_r == "") and all_prices_empty_r and (desc_val_r != "")
        if is_sec_banner_r:
            current_section = desc_val_r
            if desc_val_r not in seen_sections:
                seen_sections.add(desc_val_r)
                section_titles.append(desc_val_r)
        row_copy["_is_section_banner"] = is_sec_banner_r
        row_copy["_section_title"] = current_section
        all_rows.append(row_copy)
    full_df = pd.DataFrame(all_rows)

    # ── 4. Styled Panel 1: Agreement Items (Sapphire Blue Theme) ──
    st.markdown(
        """<style>
        /* Panel 1: Agreement Items — Calm Soft Slate Theme */
        .st-key-agr_items_panel {
            background: linear-gradient(160deg, #162032 0%, #1b2638 100%) !important;
            border: 1px solid rgba(148, 163, 184, 0.30) !important;
            border-radius: 14px !important;
            padding: 16px 18px 14px 18px !important;
            margin: 6px 0 18px 0 !important;
            box-shadow: 0 8px 22px rgba(2, 6, 23, 0.32) !important;
        }
        .st-key-agr_items_panel label,
        .st-key-agr_items_panel label p {
            color: #cbd5e1 !important;
            font-weight: 700 !important;
        }
        .agr-panel-hdr {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            padding: 10px 14px;
            margin-bottom: 10px;
            border-radius: 10px;
            background: rgba(30, 41, 59, 0.78);
            border: 1px solid rgba(148, 163, 184, 0.28);
            direction: ltr;
        }
        .agr-panel-title {
            font-size: 1.08rem;
            font-weight: 800;
            color: #7dd3fc;
            letter-spacing: 0.01em;
        }
        .agr-panel-sub {
            font-size: 0.79rem;
            font-weight: 600;
            color: #94a3b8;
        }
        .agr-panel-pill {
            padding: 4px 12px;
            border-radius: 999px;
            background: #334155;
            border: 1px solid rgba(148, 163, 184, 0.38);
            color: #e2e8f0;
            font-size: 0.78rem;
            font-weight: 700;
            white-space: nowrap;
        }
        /* Panel 2: Cost Plus Items — Matching Calm Soft Slate Theme */
        .st-key-cost_plus_panel {
            background: linear-gradient(160deg, #162032 0%, #1b2638 100%) !important;
            border: 1px solid rgba(148, 163, 184, 0.30) !important;
            border-radius: 14px !important;
            padding: 16px 18px 16px 18px !important;
            margin: 6px 0 18px 0 !important;
            box-shadow: 0 8px 22px rgba(2, 6, 23, 0.32) !important;
        }
        .st-key-cost_plus_panel label,
        .st-key-cost_plus_panel label p {
            color: #fde047 !important;
            font-weight: 700 !important;
        }
        /* Inner Dark Navy Table Container Inside Cost Plus Panel */
        .st-key-cp_items_inner_table {
            background: #0f172a !important;
            border: 1px solid rgba(148, 163, 184, 0.30) !important;
            border-radius: 10px !important;
            padding: 10px 12px 12px 12px !important;
            margin-top: 10px !important;
            box-shadow: 0 4px 16px rgba(2, 6, 23, 0.32) !important;
        }
        .cp-panel-hdr {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            padding: 10px 14px;
            margin-bottom: 12px;
            border-radius: 10px;
            background: rgba(30, 41, 59, 0.78);
            border: 1px solid rgba(148, 163, 184, 0.28);
            direction: ltr;
        }
        .cp-panel-title {
            font-size: 1.08rem;
            font-weight: 800;
            color: #7dd3fc;
            letter-spacing: 0.01em;
        }
        .cp-panel-sub {
            font-size: 0.79rem;
            font-weight: 600;
            color: #94a3b8;
        }
        .cp-panel-pill {
            padding: 4px 12px;
            border-radius: 999px;
            background: #334155;
            border: 1px solid rgba(148, 163, 184, 0.38);
            color: #e2e8f0;
            font-size: 0.78rem;
            font-weight: 700;
            white-space: nowrap;
        }
        /* Outer Calm Slate Frame Wrapping Work Order Items & Generation Form */
        .st-key-wo_combined_outer_frame {
            background: linear-gradient(160deg, #111827 0%, #162033 55%, #0f172a 100%) !important;
            border: 1.5px solid rgba(148, 163, 184, 0.32) !important;
            border-radius: 14px !important;
            padding: 10px 14px 10px 14px !important;
            margin: 4px 0 12px 0 !important;
            box-shadow: 0 10px 28px rgba(2, 6, 23, 0.42) !important;
        }
        .st-key-wo_combined_outer_frame > [data-testid="stVerticalBlock"] {
            gap: 6px !important;
        }
        .wo-outer-frame-hdr {
            display: flex;
            align-items: center;
            justify-content: space-between;
            flex-wrap: wrap;
            gap: 6px;
            padding: 5px 12px;
            margin-bottom: 4px;
            border-radius: 9px;
            background: rgba(30, 41, 59, 0.75);
            border: 1px solid rgba(148, 163, 184, 0.28);
            color: #7dd3fc;
            font-size: 0.88rem;
            font-weight: 800;
            direction: ltr;
        }
        /* 3D Raised Action Buttons inside Work Order Items Header Row & Manager Edit Mode */
        .st-key-wo_pkg_add_agr_items_btn button,
        [class*="st-key-mgr_edit_add_agr_btn_"] button {
            background: linear-gradient(180deg, #a855f7 0%, #7c3aed 55%, #6d28d9 100%) !important;
            color: #ffffff !important;
            border: 2px solid #e9d5ff !important;
            border-bottom: 4px solid #4c1d95 !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            padding: 4px 12px !important;
            font-size: 0.88rem !important;
            font-weight: 900 !important;
            white-space: nowrap !important;
            letter-spacing: 0.01em !important;
            box-shadow: 0 5px 14px rgba(124, 58, 237, 0.48), inset 0 2px 0 rgba(255, 255, 255, 0.35), inset 0 -2px 4px rgba(0, 0, 0, 0.22) !important;
            transition: transform 0.12s ease, box-shadow 0.12s ease, filter 0.12s ease !important;
        }
        .st-key-wo_pkg_add_agr_items_btn button:hover,
        [class*="st-key-mgr_edit_add_agr_btn_"] button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 8px 18px rgba(124, 58, 237, 0.62), inset 0 2px 0 rgba(255, 255, 255, 0.42) !important;
        }
        .st-key-wo_pkg_add_agr_items_btn button:active,
        [class*="st-key-mgr_edit_add_agr_btn_"] button:active {
            transform: translateY(2px) !important;
            border-bottom-width: 2px !important;
            box-shadow: 0 3px 8px rgba(124, 58, 237, 0.42) !important;
        }
        .st-key-wo_pkg_add_agr_items_btn button p,
        .st-key-wo_pkg_add_agr_items_btn button span,
        [class*="st-key-mgr_edit_add_agr_btn_"] button p,
        [class*="st-key-mgr_edit_add_agr_btn_"] button span {
            color: #ffffff !important;
            font-weight: 900 !important;
            font-size: 0.88rem !important;
            text-shadow: 0 1px 2px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-wo_pkg_add_cp_items_btn button,
        [class*="st-key-mgr_edit_add_cp_btn_"] button {
            background: linear-gradient(180deg, #f59e0b 0%, #d97706 55%, #b45309 100%) !important;
            color: #ffffff !important;
            border: 2px solid #fde68a !important;
            border-bottom: 4px solid #78350f !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            padding: 4px 12px !important;
            font-size: 0.88rem !important;
            font-weight: 900 !important;
            white-space: nowrap !important;
            letter-spacing: 0.01em !important;
            box-shadow: 0 5px 14px rgba(217, 119, 6, 0.42), inset 0 2px 0 rgba(255, 255, 255, 0.35), inset 0 -2px 4px rgba(0, 0, 0, 0.22) !important;
            transition: transform 0.12s ease, box-shadow 0.12s ease, filter 0.12s ease !important;
        }
        .st-key-wo_pkg_add_cp_items_btn button:hover,
        [class*="st-key-mgr_edit_add_cp_btn_"] button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 8px 18px rgba(217, 119, 6, 0.55), inset 0 2px 0 rgba(255, 255, 255, 0.42) !important;
        }
        .st-key-wo_pkg_add_cp_items_btn button:active,
        [class*="st-key-mgr_edit_add_cp_btn_"] button:active {
            transform: translateY(2px) !important;
            border-bottom-width: 2px !important;
            box-shadow: 0 3px 8px rgba(217, 119, 6, 0.38) !important;
        }
        .st-key-wo_pkg_add_cp_items_btn button p,
        .st-key-wo_pkg_add_cp_items_btn button span,
        [class*="st-key-mgr_edit_add_cp_btn_"] button p,
        [class*="st-key-mgr_edit_add_cp_btn_"] button span {
            color: #ffffff !important;
            font-weight: 900 !important;
            font-size: 0.88rem !important;
            text-shadow: 0 1px 2px rgba(0, 0, 0, 0.35) !important;
        }
        /* Centered Framed & Double-Underlined Panel Section Titles */
        .section-center-wrap {
            text-align: center;
            margin: 18px 0 8px 0;
            direction: ltr;
        }
        .section-center-title {
            display: inline-block;
            text-align: center;
            font-size: 1.28rem;
            font-weight: 900;
            letter-spacing: 0.02em;
            padding: 7px 26px 9px 26px;
            border-radius: 12px;
            background: rgba(15, 23, 42, 0.82);
            box-shadow: 0 6px 18px rgba(0, 0, 0, 0.40);
            text-shadow: 0 2px 6px rgba(0, 0, 0, 0.45);
        }
        .section-center-title-agr {
            color: #7dd3fc;
            border: 1.5px solid rgba(125, 211, 252, 0.55);
            border-bottom: 5px double #38bdf8;
        }
        .section-center-title-cp {
            color: #7dd3fc;
            border: 1.5px solid rgba(125, 211, 252, 0.55);
            border-bottom: 5px double #38bdf8;
        }
        .section-center-title-wo {
            color: #7dd3fc;
            border: 1.5px solid rgba(125, 211, 252, 0.55);
            border-bottom: 5px double #38bdf8;
        }
        /* Prominent Bold 3D Red Styling for 'Generate & Review Work Order' Primary Button */
        .st-key-agr_wo_generate_submit_btn button {
            background: linear-gradient(180deg, #ef4444 0%, #dc2626 52%, #b91c1c 100%) !important;
            background-color: #dc2626 !important;
            min-height: 60px !important;
            border-radius: 14px !important;
            border: 2px solid #fca5a5 !important;
            border-bottom: 6px solid #7f1d1d !important;
            box-shadow: 0 9px 24px rgba(220, 38, 38, 0.52), inset 0 2px 0 rgba(255, 255, 255, 0.35), inset 0 -3px 5px rgba(0, 0, 0, 0.25) !important;
            transition: transform 0.12s ease, filter 0.15s ease, box-shadow 0.15s ease !important;
        }
        .st-key-agr_wo_generate_submit_btn button,
        .st-key-agr_wo_generate_submit_btn button p,
        .st-key-agr_wo_generate_submit_btn button span {
            font-size: 1.49rem !important;
            font-weight: 900 !important;
            letter-spacing: 0.02em !important;
            color: #fef08a !important;
            text-shadow: 0 2px 4px rgba(0, 0, 0, 0.55) !important;
        }
        .st-key-agr_wo_generate_submit_btn button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 12px 28px rgba(239, 68, 68, 0.65), inset 0 2px 0 rgba(255, 255, 255, 0.42) !important;
        }
        .st-key-agr_wo_generate_submit_btn button:active {
            transform: translateY(3px) !important;
            border-bottom-width: 2px !important;
            box-shadow: 0 4px 10px rgba(185, 28, 28, 0.45) !important;
        }
        /* Work Order Form AI Buttons (Translate & Correct) — Calm Soft Slate-Blue & Slate-Teal */
        .st-key-agr_wo_ai_translate_btn button,
        div[class*="st-key-agr_wo_ai_translate_btn"] button {
            background: linear-gradient(135deg, #1d3557 0%, #1e4268 100%) !important;
            background-image: linear-gradient(135deg, #1d3557 0%, #1e4268 100%) !important;
            color: #e0f2fe !important;
            border: 1.5px solid rgba(125, 211, 252, 0.52) !important;
            font-weight: 800 !important;
            font-size: 0.96rem !important;
            border-radius: 999px !important;
            min-height: 46px !important;
            box-shadow: 0 4px 12px rgba(2, 6, 23, 0.34), inset 0 1px 0 rgba(186, 230, 253, 0.16) !important;
            transition: transform 0.15s ease, filter 0.15s ease, box-shadow 0.15s ease !important;
        }
        .st-key-agr_wo_ai_translate_btn button p,
        div[class*="st-key-agr_wo_ai_translate_btn"] button p,
        .st-key-agr_wo_ai_translate_btn button span,
        div[class*="st-key-agr_wo_ai_translate_btn"] button span {
            color: #e0f2fe !important;
            font-weight: 800 !important;
            font-size: 0.96rem !important;
            text-shadow: none !important;
        }
        .st-key-agr_wo_ai_translate_btn button:hover,
        div[class*="st-key-agr_wo_ai_translate_btn"] button:hover {
            background: linear-gradient(135deg, #23436e 0%, #265382 100%) !important;
            border-color: rgba(125, 211, 252, 0.78) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 16px rgba(14, 165, 233, 0.24) !important;
        }
        .st-key-agr_wo_ai_refine_btn button,
        div[class*="st-key-agr_wo_ai_refine_btn"] button {
            background: linear-gradient(135deg, #1b433f 0%, #1f534c 100%) !important;
            background-image: linear-gradient(135deg, #1b433f 0%, #1f534c 100%) !important;
            color: #ecfdf5 !important;
            border: 1.5px solid rgba(110, 231, 183, 0.48) !important;
            font-weight: 800 !important;
            font-size: 0.96rem !important;
            border-radius: 999px !important;
            min-height: 46px !important;
            box-shadow: 0 4px 12px rgba(2, 6, 23, 0.34), inset 0 1px 0 rgba(167, 243, 208, 0.16) !important;
            transition: transform 0.15s ease, filter 0.15s ease, box-shadow 0.15s ease !important;
        }
        .st-key-agr_wo_ai_refine_btn button p,
        div[class*="st-key-agr_wo_ai_refine_btn"] button p,
        .st-key-agr_wo_ai_refine_btn button span,
        div[class*="st-key-agr_wo_ai_refine_btn"] button span {
            color: #ecfdf5 !important;
            font-weight: 800 !important;
            font-size: 0.96rem !important;
            text-shadow: none !important;
        }
        .st-key-agr_wo_ai_refine_btn button:hover,
        div[class*="st-key-agr_wo_ai_refine_btn"] button:hover {
            background: linear-gradient(135deg, #22544f 0%, #27665e 100%) !important;
            border-color: rgba(110, 231, 183, 0.74) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 16px rgba(16, 185, 129, 0.22) !important;
        }
        /* Panel 3: Unified Work Order Items — Calm Soft Slate Frame */
        .st-key-wo_items_unified_panel {
            background: linear-gradient(160deg, #131d2b 0%, #172334 100%) !important;
            border: 1.5px solid rgba(148, 163, 184, 0.34) !important;
            border-radius: 10px !important;
            padding: 10px 12px 10px 12px !important;
            margin: 0 0 8px 0 !important;
            box-sizing: border-box !important;
            box-shadow: 0 6px 18px rgba(2, 6, 23, 0.34) !important;
        }
        .st-key-wo_items_unified_panel > [data-testid="stVerticalBlock"] {
            gap: 5px !important;
        }
        .woi-native-banner {
            background: #1b2738;
            border: 1px solid rgba(148, 163, 184, 0.30);
            border-radius: 10px;
            padding: 9px 13px;
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 8px;
            direction: ltr;
        }
        .woi-native-title {
            font-size: 0.96rem;
            font-weight: 800;
            color: #7dd3fc;
            letter-spacing: 0.01em;
        }
        .woi-native-sub {
            font-size: 0.74rem;
            font-weight: 600;
            color: #94a3b8;
        }
        .woi-native-pills {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 6px;
        }
        .woi-native-pill {
            padding: 3px 9px;
            border-radius: 7px;
            background: rgba(51, 65, 85, 0.55);
            border: 1px solid rgba(148, 163, 184, 0.32);
            color: #cbd5e1;
            font-size: 0.75rem;
            font-weight: 700;
            white-space: nowrap;
        }
        .woi-native-pill-agr {
            background: rgba(30, 58, 95, 0.45);
            border: 1px solid rgba(125, 211, 252, 0.32);
            color: #bae6fd;
        }
        .woi-native-pill-cp {
            background: rgba(71, 60, 48, 0.48);
            border: 1px solid rgba(214, 180, 138, 0.35);
            color: #e7d3b8;
        }
        .woi-native-pill-grand {
            background: rgba(30, 64, 54, 0.50);
            border: 1px solid rgba(110, 185, 148, 0.40);
            color: #a7f3d0;
        }
        .woi-native-pill-draft {
            background: rgba(82, 68, 45, 0.45);
            border: 1px solid rgba(214, 180, 120, 0.42);
            color: #e7d3b8;
        }
        .woi-editable-qty-note {
            display: flex;
            align-items: center;
            gap: 8px;
            padding: 7px 12px;
            margin: 2px 0 4px 0;
            border-radius: 8px;
            background: rgba(30, 41, 59, 0.65);
            border: 1px solid rgba(148, 163, 184, 0.30);
            color: #cbd5e1;
            font-size: 0.80rem;
            font-weight: 600;
            line-height: 1.45;
            direction: ltr;
        }
        .woi-native-totals-bar {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            padding: 9px 14px;
            margin-top: 4px;
            border-radius: 9px;
            background: #1a2b2d;
            border: 1px solid rgba(110, 185, 148, 0.38);
            direction: ltr;
        }
        .woi-native-totals-subs {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 14px;
            font-size: 0.80rem;
            font-weight: 700;
            color: #cbd5e1;
        }
        .woi-native-grand-val {
            font-size: 0.92rem;
            font-weight: 800;
            color: #a7f3d0;
        }
        .woi-qty-confirm-bar {
            padding: 9px 13px;
            margin-top: 6px;
            border-radius: 10px;
            background: rgba(51, 65, 85, 0.55);
            border: 1px solid rgba(214, 180, 120, 0.42);
            color: #e2e8f0;
            font-size: 0.84rem;
            font-weight: 700;
            line-height: 1.45;
        }
        .st-key-woi_clear_all_native_btn button {
            background: rgba(220, 38, 38, 0.24) !important;
            border: 1.5px solid rgba(239, 68, 68, 0.75) !important;
            color: #fecaca !important;
            font-weight: 800 !important;
            font-size: 0.80rem !important;
            border-radius: 8px !important;
            min-height: 38px !important;
        }
        .st-key-woi_clear_all_native_btn button:hover:not(:disabled) {
            background: rgba(220, 38, 38, 0.52) !important;
            border-color: #ef4444 !important;
            color: #ffffff !important;
        }
        .st-key-woi_save_qty_edits_btn button {
            background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
            border: 1.5px solid #86efac !important;
            color: #ffffff !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
            min-height: 40px !important;
            box-shadow: 0 4px 14px rgba(22, 163, 74, 0.35) !important;
        }
        .st-key-woi_save_qty_edits_btn button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-woi_cancel_qty_edits_btn button {
            background: rgba(30, 41, 59, 0.90) !important;
            border: 1.5px solid rgba(148, 163, 184, 0.65) !important;
            color: #f1f5f9 !important;
            font-weight: 800 !important;
            border-radius: 9px !important;
            min-height: 40px !important;
        }
        .st-key-woi_cancel_qty_edits_btn button:hover {
            background: rgba(51, 65, 85, 0.95) !important;
            border-color: #cbd5e1 !important;
            color: #ffffff !important;
        }
        /* Centered Calm Slate Pop-up Modal for Unsaved Work Order Quantity Edits */
        div[data-testid="stDialog"] div[role="dialog"]:has(.woi-qty-dialog-marker) {
            background: linear-gradient(145deg, #1b2232 0%, #161d2b 55%, #121826 100%) !important;
            border: 1.5px solid rgba(214, 180, 120, 0.50) !important;
            border-radius: 14px !important;
            box-shadow: 0 20px 56px rgba(2, 6, 23, 0.72) !important;
            color: #e2e8f0 !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.woi-qty-dialog-marker) h1,
        div[data-testid="stDialog"] div[role="dialog"]:has(.woi-qty-dialog-marker) h2,
        div[data-testid="stDialog"] div[role="dialog"]:has(.woi-qty-dialog-marker) h3,
        div[data-testid="stDialog"] div[role="dialog"]:has(.woi-qty-dialog-marker) [data-testid="stDialogHeader"] {
            color: #fef3c7 !important;
            font-weight: 900 !important;
        }
        .st-key-woi_popup_save_btn button,
        .st-key-mgr_qty_popup_confirm_btn button {
            background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
            border: 1.5px solid #86efac !important;
            color: #ffffff !important;
            font-weight: 900 !important;
            font-size: 0.96rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.30) !important;
        }
        .st-key-woi_popup_save_btn button:hover,
        .st-key-mgr_qty_popup_confirm_btn button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-woi_popup_cancel_btn button,
        .st-key-mgr_qty_popup_cancel_btn button {
            background: rgba(15, 23, 42, 0.82) !important;
            border: 1.5px solid rgba(255, 255, 255, 0.55) !important;
            color: #ffffff !important;
            font-weight: 800 !important;
            font-size: 0.96rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
        }
        .st-key-woi_popup_cancel_btn button:hover,
        .st-key-mgr_qty_popup_cancel_btn button:hover {
            background: rgba(15, 23, 42, 0.98) !important;
            border-color: #ffffff !important;
        }
        div[data-testid="stTextInput"]:has(input[aria-label="agr_cart_sync_payload"]) {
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
        }
        div[data-testid="stTextInput"]:has(input[aria-label="🔎 Search (Item, Description, Unit...) and create W.O"]) div[data-testid="InputInstructions"] {
            display: none !important;
        }
        </style>""",
        unsafe_allow_html=True,
    )
    st.text_input(
        "agr_cart_sync_payload",
        key="agr_cart_sync_payload",
        label_visibility="collapsed",
        on_change=_process_agr_cart_sync,
    )

    row_lookup: Dict[str, Dict[str, Any]] = {}
    for _, r_all in full_df.iterrows():
        rk_all = str(r_all["_row_key"])
        prices_dict = {pc: round(clean_float(r_all[pc], 0.0), 2) for pc in price_cols}
        default_price = prices_dict[price_cols[0]] if price_cols else 0.0
        row_lookup[rk_all] = {
            "Item_Code": (clean_cell_str(r_all[code_col]) if code_col else "") or rk_all,
            "Description": clean_cell_str(r_all[desc_col]) if desc_col else "",
            "Unit": clean_cell_str(r_all[unit_col]) if unit_col else "",
            "Unit_Price": default_price,
            "prices": prices_dict,
        }
    st.session_state["agr_row_lookup"] = row_lookup

    cart: Dict[str, Dict[str, Any]] = st.session_state["agr_cart"]
    draft: Dict[str, Dict[str, Any]] = st.session_state["agr_draft"]
    for rk_c, c_item in cart.items():
        if rk_c in row_lookup:
            sel_pc = str(c_item.get("selected_price_col") or (price_cols[0] if price_cols else ""))
            c_item["selected_price_col"] = sel_pc
            c_item["Unit_Price"] = row_lookup[rk_c]["prices"].get(sel_pc, row_lookup[rk_c]["Unit_Price"])

    is_creating_wo, is_editing_wo = _sync_wo_workflow_mode_flags()
    _is_mgr_editing_any = is_editing_wo
    _wo_is_open = is_creating_wo
    _wo_any_focus_lock = is_creating_wo or is_editing_wo
    _agr_h_l, _agr_h_l2 = st.columns(2, gap="medium", vertical_alignment="center")
    with _agr_h_l:
        if st.button(
            "➕ Create new Work Order",
            key="agr_create_new_wo_btn",
            disabled=_wo_any_focus_lock,
            help=(
                "التعديل نشط حالياً في Work Orders Manager — أنهِ التعديل أولاً"
                if is_editing_wo
                else (
                    "يوجد أمر شغل مفتوح حالياً — قم بإنشائه أو إلغائه أولاً لفتح أمر شغل جديد"
                    if is_creating_wo
                    else "فتح بانيل إنشاء أمر شغل جديد (Agreement Items + Cost Plus + Work Order Package)"
                )
            ),
            width="stretch",
        ):
            trigger_create_new_wo_action()
    with _agr_h_l2:
        if st.button(
            "✖️ Cancel Creation of Work Order",
            key="agr_cancel_create_wo_btn",
            disabled=(not is_creating_wo or is_editing_wo),
            help=(
                "إلغاء أمر الشغل الجاري العمل عليه ومسح الشاشة والعودة للشاشة الرئيسية"
                if is_creating_wo
                else "لا يوجد أمر شغل مفتوح حالياً لإلغائه"
            ),
            width="stretch",
        ):
            trigger_cancel_wo_creation_action()

    c_cart_info_ph = None
    cp_items_live: List[Dict[str, Any]] = list(st.session_state.get("agr_cost_plus_items") or [])
    st.markdown(
        """<style>
        div[data-testid="stTextArea"]:has(textarea[aria-label^="CP_DESC_"]) {
            margin: 0 !important;
            padding: 0 !important;
        }
        div[data-testid="stTextArea"]:has(textarea[aria-label^="CP_DESC_"]) div[data-baseweb="textarea"],
        div[data-testid="stTextArea"]:has(textarea[aria-label^="CP_DESC_"]) div[data-baseweb="base-input"] {
            min-height: 38px !important;
            height: auto !important;
            max-height: none !important;
        }
        div[data-testid="stTextArea"]:has(textarea[aria-label^="CP_DESC_"]) textarea {
            unicode-bidi: plaintext !important;
            direction: auto !important;
            white-space: pre-wrap !important;
            overflow-wrap: break-word !important;
            word-break: break-word !important;
            line-height: 1.42 !important;
            font-size: 0.88rem !important;
            min-height: 38px !important;
            max-height: none !important;
            height: 38px;
            padding-top: 7px !important;
            padding-bottom: 7px !important;
            overflow-y: hidden !important;
            resize: none !important;
            field-sizing: content;
        }
        div[data-testid="stTextArea"]:has(textarea[aria-label^="CP_DESC_"]) div[data-testid="InputInstructions"] {
            display: none !important;
        }
        div[class*="st-key-cp_ai_t_"] button {
            background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #7dd3fc !important;
            font-weight: 900 !important;
            font-size: 0.80rem !important;
            border-radius: 7px !important;
            height: 38px !important;
            min-height: 38px !important;
            padding: 0 2px !important;
            transition: all 0.14s ease !important;
        }
        div[class*="st-key-cp_ai_t_"] button:hover {
            filter: brightness(1.14) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 4px 10px rgba(2, 132, 199, 0.50) !important;
        }
        div[class*="st-key-cp_ai_c_"] button {
            background: linear-gradient(135deg, #7c3aed 0%, #6d28d9 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #c4b5fd !important;
            font-weight: 900 !important;
            font-size: 0.80rem !important;
            border-radius: 7px !important;
            height: 38px !important;
            min-height: 38px !important;
            padding: 0 2px !important;
            transition: all 0.14s ease !important;
        }
        div[class*="st-key-cp_ai_c_"] button:hover {
            filter: brightness(1.14) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 4px 10px rgba(124, 58, 237, 0.50) !important;
        }
        div[class*="st-key-delete_cost_plus_"] button {
            background: rgba(220, 53, 69, 0.22) !important;
            color: #fecaca !important;
            border: 1.5px solid rgba(239, 68, 68, 0.72) !important;
            font-weight: 900 !important;
            font-size: 0.92rem !important;
            border-radius: 7px !important;
            height: 38px !important;
            min-height: 38px !important;
            padding: 0 6px !important;
            transition: all 0.14s ease !important;
        }
        div[class*="st-key-delete_cost_plus_"] button:hover {
            background: #dc3545 !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 4px 12px rgba(220, 53, 69, 0.50) !important;
        }
        /* Centered Calm Warning Modal for Cost Plus Row Delete */
        div[data-testid="stDialog"] div[role="dialog"]:has(.cp-del-dialog-marker) {
            background: linear-gradient(145deg, #1f1b24 0%, #261e26 100%) !important;
            border: 1.5px solid rgba(196, 126, 134, 0.55) !important;
            border-radius: 14px !important;
            box-shadow: 0 20px 56px rgba(2, 6, 23, 0.72) !important;
            color: #f1f5f9 !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.cp-del-dialog-marker) h1,
        div[data-testid="stDialog"] div[role="dialog"]:has(.cp-del-dialog-marker) h2,
        div[data-testid="stDialog"] div[role="dialog"]:has(.cp-del-dialog-marker) h3,
        div[data-testid="stDialog"] div[role="dialog"]:has(.cp-del-dialog-marker) [data-testid="stDialogHeader"] {
            color: #ffffff !important;
            font-weight: 900 !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.cp-del-dialog-marker) button[aria-label="Close"] {
            color: #ffffff !important;
        }
        /* Exact Same-Line Alignment for Cost Plus Top Controls Row */
        .st-key-cp_top_controls_row [data-testid="stHorizontalBlock"] {
            align-items: center !important;
        }
        .st-key-cp_top_controls_row [data-testid="stColumn"] > div,
        .st-key-cp_top_controls_row [data-testid="stVerticalBlock"],
        .st-key-cp_top_controls_row [data-testid="stElementContainer"],
        .st-key-cp_top_controls_row [data-testid="stMarkdown"],
        .st-key-cp_top_controls_row [data-testid="stMarkdownContainer"],
        .st-key-cp_top_controls_row [data-testid="stNumberInput"] {
            margin: 0 !important;
            padding: 0 !important;
            display: flex !important;
            align-items: center !important;
            width: 100% !important;
        }
        .st-key-cp_top_controls_row [data-testid="stNumberInput"] > label,
        .st-key-cp_top_controls_row [data-testid="stNumberInput"] [data-testid="InputInstructions"] {
            display: none !important;
            height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
        }
        .st-key-cp_top_controls_row [data-testid="stNumberInput"] [data-baseweb="input"],
        .st-key-cp_top_controls_row [data-testid="stNumberInput"] [data-baseweb="base-input"] {
            height: 40px !important;
            min-height: 40px !important;
            margin: 0 !important;
        }
        .st-key-cp_del_confirm_btn button {
            background: linear-gradient(135deg, #991b1b 0%, #7f1d1d 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            font-weight: 900 !important;
            font-size: 1.02rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-cp_del_confirm_btn button:hover {
            background: linear-gradient(135deg, #7f1d1d 0%, #450a0a 100%) !important;
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-cp_del_cancel_btn button {
            background: #000000 !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255, 255, 255, 0.78) !important;
            font-weight: 800 !important;
            font-size: 1.02rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.40) !important;
        }
        .st-key-cp_del_cancel_btn button:hover {
            background: #18181b !important;
            border-color: #ffffff !important;
        }
        /* Centered Calm Warning Modal for Saved Work Order Delete */
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-del-dialog-marker) {
            background: linear-gradient(145deg, #1f1b24 0%, #261e26 100%) !important;
            border: 1.5px solid rgba(196, 126, 134, 0.55) !important;
            border-radius: 14px !important;
            box-shadow: 0 20px 56px rgba(2, 6, 23, 0.72) !important;
            color: #f1f5f9 !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-del-dialog-marker) h1,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-del-dialog-marker) h2,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-del-dialog-marker) h3,
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-del-dialog-marker) [data-testid="stDialogHeader"] {
            color: #ffffff !important;
            font-weight: 900 !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-del-dialog-marker) button[aria-label="Close"] {
            color: #ffffff !important;
        }
        .st-key-wo_del_confirm_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            font-weight: 900 !important;
            font-size: 0.98rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-wo_del_confirm_btn button:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #7f1d1d 100%) !important;
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-wo_del_cancel_btn button {
            background: #000000 !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255, 255, 255, 0.78) !important;
            font-weight: 800 !important;
            font-size: 1.02rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.40) !important;
        }
        .st-key-wo_del_cancel_btn button:hover {
            background: #18181b !important;
            border-color: #ffffff !important;
        }
        /* Hide any lingering Streamlit hover tooltips whenever a modal dialog is open */
        body:has(div[data-testid="stDialog"]) div[data-baseweb="tooltip"],
        body:has(div[data-testid="stDialog"]) [data-testid="stTooltipContent"] {
            display: none !important;
            visibility: hidden !important;
            opacity: 0 !important;
            pointer-events: none !important;
        }
        /* Global Auto-Scroll on Expand: consistent top offset for all collapsible section anchors */
        [data-testid="stExpander"],
        [data-testid="stExpander"] details,
        [data-testid="stExpander"] summary {
            scroll-margin-top: 72px !important;
        }
        /* Saved Work Orders Manager, Detailed Estimated Cost & Backup/Restore Expanders — Compact Crisp White Header */
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"],
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"],
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"],
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"],
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"],
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"],
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"],
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"],
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] {
            border: 2px solid #cbd5e1 !important;
            border-radius: 10px !important;
            overflow: hidden !important;
        }
        [class*="st-key-agr_hist_exp"] {
            margin-bottom: 4px !important;
            scroll-margin-top: 72px !important;
        }
        /* Hero 3D Animated 8-Color Spectrum 'Create new Work Order' Button */
        @keyframes agrCreateWoPrism {
            0%   { background-position: 0% 0%, 0% 50%; }
            50%  { background-position: 0% 0%, 100% 50%; }
            100% { background-position: 0% 0%, 0% 50%; }
        }
        .st-key-agr_create_new_wo_btn button {
            background:
                linear-gradient(180deg, rgba(255, 255, 255, 0.30) 0%, rgba(255, 255, 255, 0.06) 45%, rgba(0, 0, 0, 0.22) 100%),
                linear-gradient(110deg, #E11D48 0%, #F97316 14%, #FACC15 28%, #22C55E 42%, #06B6D4 56%, #4F46E5 72%, #C026D3 86%, #FB7185 100%) !important;
            background-size: 100% 100%, 240% 240% !important;
            animation: agrCreateWoPrism 7s ease-in-out infinite !important;
            color: #FFFFFF !important;
            border-top: 2.5px solid rgba(255, 255, 255, 0.75) !important;
            border-left: 2px solid rgba(251, 113, 133, 0.70) !important;
            border-right: 2px solid rgba(192, 38, 211, 0.70) !important;
            border-bottom: 6px solid #090D1A !important;
            font-weight: 900 !important;
            font-size: 1.12rem !important;
            letter-spacing: 0.025em !important;
            border-radius: 14px !important;
            min-height: 50px !important;
            padding: 0.45rem 1.25rem !important;
            box-shadow:
                0 6px 0 #090D1A,
                0 12px 28px rgba(225, 29, 72, 0.40),
                0 6px 20px rgba(79, 70, 229, 0.40),
                inset 0 2px 1px rgba(255, 255, 255, 0.50),
                inset 0 -3px 7px rgba(0, 0, 0, 0.34) !important;
            transition: transform 0.14s ease, filter 0.16s ease, box-shadow 0.14s ease !important;
        }
        .st-key-agr_create_new_wo_btn button p,
        .st-key-agr_create_new_wo_btn button span {
            color: #FFFFFF !important;
            font-weight: 900 !important;
            font-size: 1.12rem !important;
            letter-spacing: 0.025em !important;
            text-shadow: 0 2px 6px rgba(0, 0, 0, 0.80), 0 0 2px rgba(0, 0, 0, 0.90) !important;
        }
        .st-key-agr_create_new_wo_btn button:hover:not(:disabled),
        .st-key-agr_create_new_wo_btn button:focus-visible:not(:disabled) {
            filter: brightness(1.10) saturate(1.16) !important;
            color: #FFFFFF !important;
            transform: translateY(-2px) !important;
            box-shadow:
                0 8px 0 #090D1A,
                0 16px 32px rgba(192, 38, 211, 0.52),
                0 6px 22px rgba(249, 115, 22, 0.42),
                inset 0 2px 1px rgba(255, 255, 255, 0.58),
                inset 0 -3px 7px rgba(0, 0, 0, 0.28) !important;
        }
        .st-key-agr_create_new_wo_btn button:active:not(:disabled) {
            transform: translateY(3px) !important;
            box-shadow:
                0 2px 0 #090D1A,
                0 4px 10px rgba(0, 0, 0, 0.50),
                inset 0 2px 5px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-agr_create_new_wo_btn button:disabled {
            background: rgba(30, 41, 59, 0.72) !important;
            color: #94a3b8 !important;
            border: 1.5px solid rgba(148, 163, 184, 0.35) !important;
            box-shadow: none !important;
            opacity: 0.62 !important;
            cursor: not-allowed !important;
        }
        .st-key-agr_create_new_wo_btn button:disabled p,
        .st-key-agr_create_new_wo_btn button:disabled span {
            color: #94a3b8 !important;
            text-shadow: none !important;
        }
        /* Standard Clean 'Cancel Creation of Work Order' Button beside 'Create new Work Order' */
        .st-key-agr_cancel_create_wo_btn button {
            background: #991B1B !important;
            color: #FFFFFF !important;
            border: 1.5px solid #FCA5A5 !important;
            font-weight: 800 !important;
            font-size: 1.00rem !important;
            letter-spacing: 0.015em !important;
            border-radius: 12px !important;
            min-height: 48px !important;
            padding: 0.45rem 1.05rem !important;
            box-shadow: 0 4px 12px rgba(153, 27, 27, 0.32) !important;
            transition: transform 0.12s ease, background 0.14s ease, box-shadow 0.14s ease !important;
        }
        .st-key-agr_cancel_create_wo_btn button p,
        .st-key-agr_cancel_create_wo_btn button span {
            color: #FFFFFF !important;
            font-weight: 800 !important;
            font-size: 1.00rem !important;
            letter-spacing: 0.015em !important;
        }
        .st-key-agr_cancel_create_wo_btn button:hover:not(:disabled) {
            background: #B91C1C !important;
            border-color: #FECACA !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 16px rgba(185, 28, 28, 0.44) !important;
        }
        .st-key-agr_cancel_create_wo_btn button:disabled {
            background: rgba(30, 41, 59, 0.72) !important;
            color: #94a3b8 !important;
            border: 1.5px solid rgba(148, 163, 184, 0.35) !important;
            box-shadow: none !important;
            opacity: 0.52 !important;
            cursor: not-allowed !important;
        }
        .st-key-agr_cancel_create_wo_btn button:disabled p,
        .st-key-agr_cancel_create_wo_btn button:disabled span {
            color: #94a3b8 !important;
        }
        /* Distinct 3D Emerald-Teal Button for 'ادارة اسماء المشاريع' in Top Action Row */
        .st-key-agr_open_projects_mgr_btn button {
            height: 42px !important;
            min-height: 42px !important;
            padding-top: 0 !important;
            padding-bottom: 0 !important;
            margin: 0 !important;
            background: linear-gradient(180deg, #14b8a6 0%, #0f766e 48%, #0a4f4a 100%) !important;
            color: #FEF08A !important;
            border-top: 3px solid #5eead4 !important;
            border-left: 3px solid #2dd4bf !important;
            border-right: 3px solid #2dd4bf !important;
            border-bottom: 5px solid #042f2e !important;
            border-radius: 12px !important;
            box-shadow:
                0 5px 0 #022c22,
                0 9px 18px rgba(0, 0, 0, 0.55),
                inset 0 2px 1px rgba(255, 255, 255, 0.40),
                inset 0 -2px 4px rgba(0, 0, 0, 0.30) !important;
            text-shadow: 0 1.5px 3px rgba(0, 0, 0, 0.78) !important;
            font-weight: 900 !important;
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
            box-sizing: border-box !important;
            transition: background 0.14s ease, border-color 0.14s ease, box-shadow 0.12s ease, transform 0.10s ease !important;
        }
        .st-key-agr_open_projects_mgr_btn button p,
        .st-key-agr_open_projects_mgr_btn button span {
            color: #FEF08A !important;
            font-weight: 900 !important;
            letter-spacing: 0.2px !important;
            text-shadow: 0 1.5px 3px rgba(0, 0, 0, 0.78) !important;
        }
        .st-key-agr_open_projects_mgr_btn button:hover:not(:disabled) {
            background: linear-gradient(180deg, #2dd4bf 0%, #14b8a6 46%, #0f766e 100%) !important;
            border-top-color: #ccfbf1 !important;
            border-left-color: #99f6e4 !important;
            border-right-color: #99f6e4 !important;
            border-bottom-color: #064e3b !important;
            box-shadow:
                0 7px 0 #022c22,
                0 12px 24px rgba(45, 212, 191, 0.45),
                inset 0 2px 2px rgba(255, 255, 255, 0.50),
                inset 0 -2px 4px rgba(0, 0, 0, 0.25) !important;
            transform: translateY(-2px) !important;
        }
        .st-key-agr_open_projects_mgr_btn button:hover:not(:disabled) p,
        .st-key-agr_open_projects_mgr_btn button:hover:not(:disabled) span {
            color: #FFFFFF !important;
        }
        .st-key-agr_open_projects_mgr_btn button:active:not(:disabled) {
            transform: translateY(3px) !important;
            border-bottom-width: 3px !important;
            box-shadow:
                0 2px 0 #022c22,
                0 3px 8px rgba(0, 0, 0, 0.45),
                inset 0 2px 4px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-agr_open_projects_mgr_btn button:disabled {
            background: rgba(30, 41, 59, 0.72) !important;
            color: #94a3b8 !important;
            border: 1.5px solid rgba(148, 163, 184, 0.35) !important;
            box-shadow: none !important;
            opacity: 0.52 !important;
            cursor: not-allowed !important;
        }
        .st-key-cancel_wo_create_confirm_btn button {
            background: linear-gradient(135deg, #991b1b 0%, #7f1d1d 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            font-weight: 900 !important;
            font-size: 0.96rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-cancel_wo_create_confirm_btn button:hover {
            background: linear-gradient(135deg, #7f1d1d 0%, #450a0a 100%) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-cancel_wo_create_continue_btn button {
            background: #000000 !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255, 255, 255, 0.78) !important;
            font-weight: 800 !important;
            font-size: 0.96rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.40) !important;
        }
        .st-key-cancel_wo_create_continue_btn button:hover {
            background: #18181b !important;
            border-color: #ffffff !important;
        }
        /* Sleek Manager Edit Mode Banner Panel + Action-Row 'إنهاء التعديل' Button */
        .st-key-mgr_edit_mode_banner_panel {
            background: #1a2436 !important;
            border: 1px solid rgba(148, 163, 184, 0.35) !important;
            border-radius: 12px !important;
            padding: 10px 14px !important;
            margin: 6px 0 10px 0 !important;
            box-shadow: 0 4px 14px rgba(2, 6, 23, 0.28) !important;
        }
        div[class*="st-key-mgr_exit_edit_hdr_btn_"] button {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            color: #ffffff !important;
            border: 2px solid #fca5a5 !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
            box-shadow: 0 4px 14px rgba(220, 38, 38, 0.42), inset 0 1px 0 rgba(255, 255, 255, 0.24) !important;
            transition: transform 0.14s ease, filter 0.14s ease, box-shadow 0.14s ease !important;
        }
        div[class*="st-key-mgr_exit_edit_hdr_btn_"] button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 18px rgba(220, 38, 38, 0.58) !important;
        }
        div[class*="st-key-mgr_exit_edit_hdr_btn_"] button p,
        div[class*="st-key-mgr_exit_edit_hdr_btn_"] button span {
            color: #ffffff !important;
            font-weight: 900 !important;
        }
        /* Editable Metadata & Work Description Frame Matching 'Required Quantity' Amber/Gold Style */
        .st-key-mgr_edit_fields_frame {
            background: rgba(245, 158, 11, 0.14) !important;
            border: 2px solid #f59e0b !important;
            border-radius: 10px !important;
            padding: 12px 14px 10px 14px !important;
            margin: 4px 0 10px 0 !important;
            box-shadow: 0 6px 18px rgba(180, 83, 9, 0.22), inset 0 1px 0 rgba(254, 243, 199, 0.18) !important;
        }
        .st-key-mgr_edit_fields_frame label,
        .st-key-mgr_edit_fields_frame label p,
        .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"],
        .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"] p,
        .st-key-mgr_edit_fields_frame .wo-seg-field-lbl,
        .st-key-mgr_edit_fields_frame .wo-seg-field-lbl > span:first-child {
            color: #fde047 !important;
            font-weight: 800 !important;
        }
        .st-key-mgr_edit_fields_frame [data-baseweb="input"],
        .st-key-mgr_edit_fields_frame [data-baseweb="base-input"],
        .st-key-mgr_edit_fields_frame [data-baseweb="textarea"],
        .st-key-mgr_edit_fields_frame [data-baseweb="input"] > div,
        .st-key-mgr_edit_fields_frame [data-baseweb="base-input"] > div,
        .st-key-mgr_edit_fields_frame [data-baseweb="textarea"] > div {
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
            border: 1px solid #9CA3AF !important;
            border-radius: 7px !important;
            box-shadow: none !important;
        }
        .st-key-mgr_edit_fields_frame [data-baseweb="input"] > div,
        .st-key-mgr_edit_fields_frame [data-baseweb="base-input"] > div,
        .st-key-mgr_edit_fields_frame [data-baseweb="textarea"] > div {
            border: none !important;
        }
        .st-key-mgr_edit_fields_frame [data-baseweb="input"]:focus-within,
        .st-key-mgr_edit_fields_frame [data-baseweb="base-input"]:focus-within,
        .st-key-mgr_edit_fields_frame [data-baseweb="textarea"]:focus-within {
            background: #DCE1E7 !important;
            background-color: #DCE1E7 !important;
            border-color: #374151 !important;
            box-shadow: 0 0 0 2px rgba(55, 65, 81, 0.22) !important;
        }
        .st-key-mgr_edit_fields_frame [data-baseweb="input"]:focus-within > div,
        .st-key-mgr_edit_fields_frame [data-baseweb="base-input"]:focus-within > div,
        .st-key-mgr_edit_fields_frame [data-baseweb="textarea"]:focus-within > div {
            background: #DCE1E7 !important;
            background-color: #DCE1E7 !important;
        }
        .st-key-mgr_edit_fields_frame input,
        .st-key-mgr_edit_fields_frame textarea {
            background: transparent !important;
            background-color: transparent !important;
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
            font-weight: 800 !important;
            caret-color: #000000 !important;
        }
        .st-key-mgr_edit_fields_frame input::placeholder,
        .st-key-mgr_edit_fields_frame textarea::placeholder {
            color: #4B5563 !important;
            -webkit-text-fill-color: #4B5563 !important;
            opacity: 1 !important;
        }
        /* Project Site Dropdown in Manager Edit: Select from list only (disable typing inside box) */
        div[class*="st-key-mgr_ed_proj_site_"] input {
            pointer-events: none !important;
            caret-color: transparent !important;
            user-select: none !important;
        }
        div[class*="st-key-mgr_ed_proj_site_"] [data-baseweb="select"] {
            cursor: pointer !important;
        }
        /* Visually Distinct Financial Card for 'Actual Work Order Value' in Work Orders Manager Edit Mode */
        .st-key-mgr_actual_wo_value_card {
            background: #162332 !important;
            border: 1px solid rgba(110, 185, 148, 0.36) !important;
            border-radius: 12px !important;
            padding: 12px 16px 12px 16px !important;
            margin: 6px 0 12px 0 !important;
            box-shadow: 0 4px 14px rgba(2, 6, 23, 0.28) !important;
        }
        .st-key-mgr_actual_wo_value_card [data-testid="stWidgetLabel"] p {
            color: #fde047 !important;
            font-weight: 900 !important;
            font-size: 0.96rem !important;
        }
        .st-key-mgr_actual_wo_value_card [data-testid="stTextInput"] {
            max-width: 245px !important;
        }
        .st-key-mgr_actual_wo_value_card [data-baseweb="input"],
        .st-key-mgr_actual_wo_value_card [data-baseweb="base-input"] {
            background: #ecfdf5 !important;
            border: 2px solid #10b981 !important;
            border-radius: 8px !important;
            max-width: 245px !important;
        }
        .st-key-mgr_actual_wo_value_card [data-baseweb="input"]:focus-within,
        .st-key-mgr_actual_wo_value_card [data-baseweb="base-input"]:focus-within {
            border-color: #34d399 !important;
            box-shadow: 0 0 0 3px rgba(16, 185, 129, 0.36) !important;
        }
        .st-key-mgr_actual_wo_value_card input {
            background: #ecfdf5 !important;
            color: #064e3b !important;
            font-size: 1.16rem !important;
            font-weight: 900 !important;
            font-variant-numeric: tabular-nums !important;
            direction: ltr !important;
            text-align: left !important;
            caret-color: #047857 !important;
            min-height: 44px !important;
        }
        .st-key-mgr_actual_wo_value_card input::placeholder {
            color: #047857 !important;
            opacity: 0.62 !important;
        }
        /* Read-Only Agreement Preview Panel + Close Buttons */
        .st-key-agr_preview_panel {
            background: rgba(19, 28, 46, 0.90) !important;
            border: 1px solid rgba(148, 163, 184, 0.32) !important;
            border-radius: 12px !important;
            padding: 14px 16px 14px 16px !important;
            margin: 6px 0 18px 0 !important;
            box-shadow: 0 6px 18px rgba(2, 6, 23, 0.32) !important;
        }
        .st-key-agr_prev_close_top_btn button,
        .st-key-agr_prev_close_bot_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fca5a5 !important;
            font-weight: 900 !important;
            border-radius: 10px !important;
            min-height: 42px !important;
            box-shadow: 0 4px 14px rgba(220, 38, 38, 0.38) !important;
        }
        .st-key-agr_prev_close_top_btn button:hover,
        .st-key-agr_prev_close_bot_btn button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-agr_prev_search_query [data-testid="stWidgetLabel"] p {
            color: #fde047 !important;
            font-weight: 800 !important;
        }
        [class*="st-key-agr_detailed_cost_exp"],
        [class*="st-key-agr_wo_sf_exp"] {
            margin-top: 4px !important;
            margin-bottom: 4px !important;
        }
        [class*="st-key-agr_backup_restore_exp"] {
            margin-top: 4px !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] details:not([open]),
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] details:not([open]) {
            background: #1b2537 !important;
            background-color: #1b2537 !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary,
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] summary,
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] summary,
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] summary,
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] summary,
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] summary,
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] summary,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary {
            background: #1b2537 !important;
            background-color: #1b2537 !important;
            color: #7dd3fc !important;
            font-weight: 800 !important;
            font-size: 1.02rem !important;
            line-height: 1.2 !important;
            min-height: 0 !important;
            height: auto !important;
            padding: 0.28rem 0.85rem !important;
            border-radius: 8px !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] details[open] > summary,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] details[open] > summary,
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] details[open] > summary,
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] details[open] > summary,
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] details[open] > summary,
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] details[open] > summary,
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] details[open] > summary,
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] details[open] > summary,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] details[open] > summary {
            border-bottom: 1px solid rgba(148, 163, 184, 0.30) !important;
            border-radius: 8px 8px 0 0 !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] summary:hover,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary:hover {
            background: #243247 !important;
            background-color: #243247 !important;
            color: #bae6fd !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary p,
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary span,
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary div,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary p,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary span,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary div,
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] summary p,
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] summary p,
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] summary span,
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] summary span,
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] summary div,
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] summary div,
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] summary p,
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] summary p,
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] summary span,
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] summary span,
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] summary div,
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] summary div,
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] summary p,
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] summary span,
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] summary div,
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] summary p,
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] summary span,
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] summary div,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary p,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary span,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary div {
            color: #7dd3fc !important;
            font-weight: 800 !important;
            font-size: 1.02rem !important;
            line-height: 1.2 !important;
            margin: 0 !important;
            padding: 0 !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary svg,
        [class*="st-key-agr_detailed_cost_exp"][data-testid="stExpander"] summary svg,
        [class*="st-key-agr_wo_sf_exp"][data-testid="stExpander"] summary svg,
        [class*="st-key-agr_detailed_cost_exp"] [data-testid="stExpander"] summary svg,
        [class*="st-key-agr_wo_sf_exp"] [data-testid="stExpander"] summary svg,
        [class*="st-key-agr_backup_restore_exp"][data-testid="stExpander"] summary svg,
        [class*="st-key-agr_backup_restore_exp"] [data-testid="stExpander"] summary svg,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary svg {
            color: #cbd5e1 !important;
            fill: #cbd5e1 !important;
        }
        /* Prompt #46: Non-expandable Locked Section Header Bars during Create/Edit Modes */
        .st-key-locked_bar_agr_changes_exp,
        .st-key-locked_bar_agr_hist_exp,
        .st-key-locked_bar_agr_detailed_cost_exp,
        .st-key-locked_bar_agr_wo_sf_exp,
        .st-key-locked_bar_agr_backup_restore_exp {
            margin-top: 4px !important;
            margin-bottom: 4px !important;
        }
        .st-key-locked_bar_agr_changes_exp button,
        .st-key-locked_bar_agr_hist_exp button,
        .st-key-locked_bar_agr_detailed_cost_exp button,
        .st-key-locked_bar_agr_wo_sf_exp button,
        .st-key-locked_bar_agr_backup_restore_exp button {
            background: #e2e8f0 !important;
            background-color: #e2e8f0 !important;
            color: #475569 !important;
            border: 1.5px solid #94a3b8 !important;
            border-radius: 8px !important;
            font-weight: 900 !important;
            font-size: 0.98rem !important;
            line-height: 1.25 !important;
            min-height: 36px !important;
            padding: 0.32rem 0.85rem !important;
            justify-content: flex-start !important;
            text-align: left !important;
            cursor: not-allowed !important;
            opacity: 0.86 !important;
            box-shadow: none !important;
        }
        .st-key-locked_bar_agr_changes_exp button:hover,
        .st-key-locked_bar_agr_hist_exp button:hover,
        .st-key-locked_bar_agr_detailed_cost_exp button:hover,
        .st-key-locked_bar_agr_wo_sf_exp button:hover,
        .st-key-locked_bar_agr_backup_restore_exp button:hover {
            background: #cbd5e1 !important;
            border-color: #f59e0b !important;
            color: #1e293b !important;
            opacity: 0.95 !important;
        }
        /* Unified Global Dropdown Styling — Yellow Labels for All st.selectbox & st.multiselect across Agreement */
        [data-testid="stSelectbox"] [data-testid="stWidgetLabel"] p,
        [data-testid="stSelectbox"] > label,
        [data-testid="stMultiSelect"] [data-testid="stWidgetLabel"] p,
        [data-testid="stMultiSelect"] > label,
        .st-key-agr_wo_sf_months [data-testid="stWidgetLabel"] p,
        .st-key-agr_wo_sf_months > label,
        .st-key-agr_section_filter [data-testid="stWidgetLabel"],
        .st-key-agr_section_filter [data-testid="stWidgetLabel"] p,
        .st-key-agr_section_filter > label {
            color: #fde047 !important;
            font-weight: 800 !important;
        }
        /* Unified Global Dropdown Styling — Palette #2: Muted Cool Mist (All st.selectbox & st.multiselect across Agreement) */
        [data-testid="stSelectbox"] div:has(> input[role="combobox"]),
        [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
        [data-testid="stMultiSelect"] div:has(> [data-testid="stMultiSelectTagsContainer"]),
        [data-testid="stMultiSelect"] div[data-baseweb="select"] > div {
            background: #dce4ee !important;
            background-color: #dce4ee !important;
            border: 1.5px solid #7c93b0 !important;
            border-radius: 9px !important;
            box-shadow: 0 0 0 2px rgba(124, 147, 176, 0.18) !important;
            color: #1e293b !important;
            font-weight: 700 !important;
            transition: border-color 0.16s ease, box-shadow 0.16s ease !important;
        }
        [data-testid="stMultiSelect"] [data-testid="stMultiSelectTagsContainer"],
        [data-testid="stMultiSelect"] div[data-baseweb="select"] > div > div {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
        }
        [data-testid="stSelectbox"] div:has(> input[role="combobox"])[data-focus-within],
        [data-testid="stSelectbox"] div:has(> input[role="combobox"]):focus-within,
        [data-testid="stSelectbox"] div[data-baseweb="select"] > div:focus-within,
        [data-testid="stMultiSelect"] div:has(> [data-testid="stMultiSelectTagsContainer"]):focus-within,
        [data-testid="stMultiSelect"] div:has(> [data-testid="stMultiSelectTagsContainer"])[data-focus-within],
        [data-testid="stMultiSelect"] div[data-baseweb="select"] > div:focus-within {
            border-color: #475569 !important;
            box-shadow: 0 0 0 3px rgba(124, 147, 176, 0.34) !important;
        }
        [data-testid="stSelectbox"] input,
        [data-testid="stSelectbox"] input[role="combobox"],
        [data-testid="stSelectbox"] div[data-baseweb="select"] span,
        [data-testid="stSelectbox"] div[data-baseweb="select"] input,
        [data-testid="stSelectbox"] div[data-baseweb="select"] div,
        [data-testid="stMultiSelect"] input,
        [data-testid="stMultiSelect"] input[role="combobox"],
        [data-testid="stMultiSelect"] div[data-baseweb="select"] input {
            color: #1e293b !important;
            -webkit-text-fill-color: #1e293b !important;
            caret-color: #334155 !important;
            font-weight: 700 !important;
            background: transparent !important;
        }
        [data-testid="stMultiSelect"] input::placeholder,
        .st-key-agr_wo_sf_months input::placeholder {
            color: #1e293b !important;
            -webkit-text-fill-color: #1e293b !important;
            opacity: 1 !important;
            font-weight: 700 !important;
        }
        .st-key-agr_wo_sf_months div[data-baseweb="select"] div:not([data-baseweb="tag"]),
        .st-key-agr_wo_sf_months div[data-baseweb="select"] span:not([data-baseweb="tag"] *) {
            color: #1e293b !important;
            -webkit-text-fill-color: #1e293b !important;
            opacity: 1 !important;
            font-weight: 700 !important;
        }
        [data-testid="stSelectbox"] div[data-baseweb="select"] svg,
        [data-testid="stMultiSelect"] div[data-baseweb="select"] svg {
            color: #334155 !important;
            fill: #334155 !important;
        }
        [data-testid="stSelectbox"] [data-testid="stTooltipIcon"] svg,
        [data-testid="stSelectbox"] [data-testid="stTooltipHoverTarget"] svg,
        [data-testid="stMultiSelect"] [data-testid="stTooltipIcon"] svg,
        [data-testid="stMultiSelect"] [data-testid="stTooltipHoverTarget"] svg,
        .st-key-mgr_edit_fields_frame [data-testid="stTooltipIcon"] svg,
        .st-key-mgr_edit_fields_frame [data-testid="stTooltipHoverTarget"] svg {
            color: #ffffff !important;
            stroke: #ffffff !important;
            fill: none !important;
        }
        [data-testid="stMultiSelect"] [data-tag],
        [data-testid="stMultiSelect"] [data-baseweb="tag"] {
            background: #334155 !important;
            background-color: #334155 !important;
            color: #f8fafc !important;
            border: 1px solid #475569 !important;
            border-radius: 6px !important;
            font-weight: 700 !important;
        }
        [data-testid="stMultiSelect"] [data-tag] *,
        [data-testid="stMultiSelect"] [data-baseweb="tag"] span {
            color: #f8fafc !important;
            -webkit-text-fill-color: #f8fafc !important;
            font-weight: 700 !important;
        }
        [data-testid="stMultiSelect"] [data-tag] svg,
        [data-testid="stMultiSelect"] [data-baseweb="tag"] svg {
            color: #f8fafc !important;
            fill: #f8fafc !important;
        }
        /* Unified Global Opened Dropdown Menu Options — Muted Cool Mist (Streamlit 1.57+ React Aria & BaseWeb) */
        [data-testid="stSelectboxVirtualDropdown"],
        [data-testid="stMultiSelectDropdown"],
        div[data-baseweb="popover"] ul[role="listbox"],
        div[data-baseweb="popover"] [data-baseweb="menu"] {
            background: #dce4ee !important;
            background-color: #dce4ee !important;
            border: 1.5px solid #7c93b0 !important;
            border-radius: 9px !important;
            box-shadow: 0 10px 26px rgba(2, 6, 23, 0.42) !important;
        }
        [data-testid="stSelectboxVirtualDropdown"] [role="option"],
        [data-testid="stSelectboxVirtualDropdown"] [role="option"] *,
        [data-testid="stMultiSelectDropdown"] [role="option"],
        [data-testid="stMultiSelectDropdown"] [role="option"] *,
        div[data-baseweb="popover"] li[role="option"],
        div[data-baseweb="popover"] li[role="option"] * {
            background: #dce4ee !important;
            background-color: #dce4ee !important;
            color: #1e293b !important;
            -webkit-text-fill-color: #1e293b !important;
            font-weight: 700 !important;
        }
        [data-testid="stSelectboxVirtualDropdown"] [role="option"]:hover,
        [data-testid="stSelectboxVirtualDropdown"] [role="option"]:hover *,
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][data-focused="true"],
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][data-focused="true"] *,
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][aria-selected="true"],
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][aria-selected="true"] *,
        [data-testid="stMultiSelectDropdown"] [role="option"]:hover,
        [data-testid="stMultiSelectDropdown"] [role="option"]:hover *,
        [data-testid="stMultiSelectDropdown"] [role="option"][data-focused="true"],
        [data-testid="stMultiSelectDropdown"] [role="option"][data-focused="true"] *,
        [data-testid="stMultiSelectDropdown"] [role="option"][aria-selected="true"],
        [data-testid="stMultiSelectDropdown"] [role="option"][aria-selected="true"] *,
        div[data-baseweb="popover"] li[role="option"]:hover,
        div[data-baseweb="popover"] li[role="option"]:hover *,
        div[data-baseweb="popover"] li[role="option"][aria-selected="true"],
        div[data-baseweb="popover"] li[role="option"][aria-selected="true"] * {
            background: #c5d4e6 !important;
            background-color: #c5d4e6 !important;
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            font-weight: 800 !important;
        }
        /* Backup & Restore JSON Card — Calm Dark Slate Frame */
        .st-key-agr_wo_backup_restore_card {
            background: #162032 !important;
            background-color: #162032 !important;
            border: 1px solid rgba(148, 163, 184, 0.32) !important;
            border-radius: 10px !important;
            padding: 12px 14px !important;
            margin-top: 8px !important;
            box-shadow: 0 4px 12px rgba(2, 6, 23, 0.28) !important;
        }
        .st-key-agr_wo_backup_restore_card .bk-card-title {
            font-size: 0.98rem;
            font-weight: 700;
            color: #7dd3fc !important;
            margin: 0 0 0.5rem 0;
            line-height: 1.25;
        }
        .st-key-agr_wo_backup_restore_card .bk-col-lbl {
            font-size: 0.82rem;
            font-weight: 700;
            color: #fde047 !important;
            margin: 0 0 0.28rem 0;
            line-height: 1.2;
            letter-spacing: 0.01em;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploader"] {
            margin: 0 !important;
            padding: 0 !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploaderDropzone"] {
            padding: 0.32rem 0.65rem !important;
            min-height: 40px !important;
            border-radius: 8px !important;
            background: #1e293b !important;
            border: 1px dashed rgba(148, 163, 184, 0.45) !important;
            color: #e2e8f0 !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploader"] small,
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploader"] span,
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploader"] div {
            color: #cbd5e1 !important;
        }
        /* Automatically hide the '+' ('Add files') button & upload dropzone once a JSON file is uploaded, keeping only filename + '×' */
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploader"] button[aria-label="Add files"],
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploader"]:has(button[aria-label="Add files"]) [data-testid="stFileUploaderDropzoneInstructions"],
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploader"]:has([data-testid="stFileUploaderFile"]) [data-testid="stFileUploaderDropzone"] {
            display: none !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploaderDropzoneInstructions"] {
            margin: 0 !important;
            padding: 0 !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stDownloadButton"] button,
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploaderDropzone"] button {
            min-height: 40px !important;
            border-radius: 8px !important;
            background: #78350F !important;
            background-color: #78350F !important;
            border: 1.5px solid #B45309 !important;
            color: #FFFFFF !important;
            font-weight: 700 !important;
            box-shadow: 0 3px 10px rgba(120, 53, 15, 0.34) !important;
            transition: background 0.15s ease, border-color 0.15s ease, transform 0.12s ease !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stDownloadButton"] button:hover:not(:disabled),
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploaderDropzone"] button:hover:not(:disabled) {
            background: #5C280B !important;
            background-color: #5C280B !important;
            border-color: #D97706 !important;
            color: #FFFFFF !important;
            transform: translateY(-1px) !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stDownloadButton"] button:disabled {
            background: #78350F !important;
            background-color: #78350F !important;
            border-color: #92400E !important;
            color: #FFFFFF !important;
            opacity: 0.55 !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stDownloadButton"] button p,
        .st-key-agr_wo_backup_restore_card [data-testid="stDownloadButton"] button span,
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploaderDropzone"] button p,
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploaderDropzone"] button span {
            color: #FFFFFF !important;
            font-weight: 700 !important;
        }
        .st-key-agr_wo_backup_restore_card [data-testid="stDownloadButton"] button svg,
        .st-key-agr_wo_backup_restore_card [data-testid="stFileUploaderDropzone"] button svg {
            color: #FFFFFF !important;
            fill: #FFFFFF !important;
        }
        /* Post-Upload Merge Backup & Replace All Buttons — Red Background with 1.2x Larger Bold White Text */
        .st-key-agr_wo_mgr_restore_merge_btn button,
        .st-key-agr_wo_mgr_restore_replace_btn button {
            min-height: 48px !important;
            border-radius: 8px !important;
            background: #DC2626 !important;
            background-color: #DC2626 !important;
            border: 1.5px solid #991B1B !important;
            color: #FFFFFF !important;
            font-size: calc(1.08rem * 1.2) !important;
            font-weight: 900 !important;
            text-shadow: 0 1px 2px rgba(15, 23, 42, 0.45) !important;
            box-shadow: 0 3px 10px rgba(220, 38, 38, 0.34) !important;
            transition: background 0.15s ease, border-color 0.15s ease, transform 0.12s ease !important;
        }
        .st-key-agr_wo_mgr_restore_merge_btn button:hover,
        .st-key-agr_wo_mgr_restore_replace_btn button:hover {
            background: #B91C1C !important;
            background-color: #B91C1C !important;
            border-color: #7F1D1D !important;
            color: #FFFFFF !important;
            transform: translateY(-1px) !important;
        }
        .st-key-agr_wo_mgr_restore_merge_btn button p,
        .st-key-agr_wo_mgr_restore_merge_btn button span,
        .st-key-agr_wo_mgr_restore_replace_btn button p,
        .st-key-agr_wo_mgr_restore_replace_btn button span {
            color: #FFFFFF !important;
            font-size: calc(1.08rem * 1.2) !important;
            font-weight: 900 !important;
        }
        /* Danger Zone Data Purge Panel & Reset Buttons — Calm Dark Slate + Soft Rose Border */
        .st-key-agr_wo_data_purge_card {
            background: #1c1b22 !important;
            background-color: #1c1b22 !important;
            border: 1px solid rgba(185, 110, 118, 0.42) !important;
            border-radius: 10px !important;
            padding: 12px 14px !important;
            margin-top: 6px !important;
            box-shadow: 0 4px 12px rgba(2, 6, 23, 0.28) !important;
        }
        .st-key-agr_wo_data_purge_card .purge-card-title {
            direction: ltr !important;
            text-align: left !important;
            font-size: 0.98rem !important;
            font-weight: 800 !important;
            color: #e2e8f0 !important;
            margin: 0 0 10px 0 !important;
            line-height: 1.35 !important;
        }
        .st-key-agr_wo_reset_wos_only_btn button:not(:disabled),
        .st-key-agr_wo_reset_full_btn button:not(:disabled) {
            min-height: 44px !important;
            border-radius: 8px !important;
            background: linear-gradient(135deg, #DC2626 0%, #991B1B 100%) !important;
            background-color: #DC2626 !important;
            border: 1.5px solid #F87171 !important;
            color: #FFFFFF !important;
            font-weight: 800 !important;
            box-shadow: 0 3px 10px rgba(220, 38, 38, 0.34) !important;
            transition: background 0.15s ease, border-color 0.15s ease, transform 0.12s ease !important;
        }
        .st-key-agr_wo_reset_wos_only_btn button:not(:disabled):hover,
        .st-key-agr_wo_reset_full_btn button:not(:disabled):hover {
            background: linear-gradient(135deg, #B91C1C 0%, #7F1D1D 100%) !important;
            background-color: #B91C1C !important;
            border-color: #FCA5A5 !important;
            transform: translateY(-1px) !important;
        }
        .st-key-agr_wo_reset_wos_only_btn button:not(:disabled) p,
        .st-key-agr_wo_reset_wos_only_btn button:not(:disabled) span,
        .st-key-agr_wo_reset_full_btn button:not(:disabled) p,
        .st-key-agr_wo_reset_full_btn button:not(:disabled) span {
            color: #FFFFFF !important;
            font-weight: 800 !important;
        }
        /* Muted Gray Disabled State for Delete Work Orders & Delete All (visible, non-interactive when empty) */
        .st-key-agr_wo_reset_wos_only_btn button:disabled,
        .st-key-agr_wo_reset_wos_only_btn button[disabled],
        .st-key-agr_wo_reset_full_btn button:disabled,
        .st-key-agr_wo_reset_full_btn button[disabled] {
            min-height: 44px !important;
            border-radius: 8px !important;
            background: #E2E8F0 !important;
            background-color: #E2E8F0 !important;
            background-image: none !important;
            border: 1.5px solid #94A3B8 !important;
            color: #64748B !important;
            font-weight: 700 !important;
            box-shadow: none !important;
            opacity: 0.80 !important;
            cursor: not-allowed !important;
            transform: none !important;
        }
        .st-key-agr_wo_reset_wos_only_btn button:disabled p,
        .st-key-agr_wo_reset_wos_only_btn button:disabled span,
        .st-key-agr_wo_reset_wos_only_btn button[disabled] p,
        .st-key-agr_wo_reset_wos_only_btn button[disabled] span,
        .st-key-agr_wo_reset_full_btn button:disabled p,
        .st-key-agr_wo_reset_full_btn button:disabled span,
        .st-key-agr_wo_reset_full_btn button[disabled] p,
        .st-key-agr_wo_reset_full_btn button[disabled] span {
            color: #64748B !important;
            -webkit-text-fill-color: #64748B !important;
            font-weight: 700 !important;
        }
        /* Distinct Borders & Bold Typography — Open, Edit, Preview, Download Excel & Delete in Work Orders Manager */
        div[class*="st-key-agr_wo_mgr_open_"] button {
            border: 2px solid #F59E0B !important;
            border-radius: 9px !important;
            font-weight: 800 !important;
            box-shadow: 0 0 0 2px rgba(245, 158, 11, 0.20) !important;
            transition: border-color 0.15s ease, box-shadow 0.15s ease, transform 0.12s ease !important;
        }
        div[class*="st-key-agr_wo_mgr_open_"] button:hover {
            border-color: #FBBF24 !important;
            box-shadow: 0 0 0 3px rgba(245, 158, 11, 0.36) !important;
            transform: translateY(-1px) !important;
        }
        div[class*="st-key-agr_wo_mgr_edit_"] button {
            border: 2px solid #16A34A !important;
            border-radius: 9px !important;
            font-weight: 800 !important;
            box-shadow: 0 0 0 2px rgba(22, 163, 74, 0.22) !important;
            transition: border-color 0.15s ease, box-shadow 0.15s ease, transform 0.12s ease, opacity 0.15s ease !important;
        }
        div[class*="st-key-agr_wo_mgr_edit_"] button:hover:not(:disabled) {
            border-color: #4ADE80 !important;
            box-shadow: 0 0 0 3px rgba(34, 197, 94, 0.38) !important;
            transform: translateY(-1px) !important;
        }
        div[class*="st-key-agr_wo_mgr_edit_"] button:disabled {
            opacity: 0.42 !important;
            border-color: #64748B !important;
            box-shadow: none !important;
            cursor: not-allowed !important;
        }
        div[class*="st-key-agr_wo_mgr_open_"] button p,
        div[class*="st-key-agr_wo_mgr_open_"] button span,
        div[class*="st-key-agr_wo_mgr_edit_"] button p,
        div[class*="st-key-agr_wo_mgr_edit_"] button span {
            font-weight: 800 !important;
        }
        .st-key-agr_wo_cancel_edit_bottom_btn button {
            min-height: 46px !important;
            background: #475569 !important;
            background-color: #475569 !important;
            color: #FFFFFF !important;
            border: 2px solid #CBD5E1 !important;
            border-radius: 10px !important;
            font-weight: 800 !important;
        }
        .st-key-agr_wo_cancel_edit_bottom_btn button:hover {
            background: #334155 !important;
            background-color: #334155 !important;
            border-color: #FFFFFF !important;
        }
        .st-key-agr_wo_update_submit_btn button {
            min-height: 46px !important;
            border-radius: 10px !important;
            border: 2px solid #FDBA74 !important;
            font-weight: 800 !important;
        }
        div[class*="st-key-agr_wo_mgr_close_"] button {
            background: #dc2626 !important;
            background-color: #dc2626 !important;
            color: #ffffff !important;
            border: 1.5px solid #f87171 !important;
            border-radius: 9px !important;
            font-weight: 800 !important;
            box-shadow: 0 3px 10px rgba(185, 28, 28, 0.34) !important;
            transition: background 0.15s ease, border-color 0.15s ease, color 0.15s ease, transform 0.12s ease !important;
        }
        div[class*="st-key-agr_wo_mgr_close_"] button:hover:not(:disabled) {
            background: #b91c1c !important;
            background-color: #b91c1c !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
            box-shadow: 0 4px 12px rgba(220, 38, 38, 0.44) !important;
            transform: translateY(-1px) !important;
        }
        div[class*="st-key-agr_wo_mgr_close_"] button p,
        div[class*="st-key-agr_wo_mgr_close_"] button span {
            color: #ffffff !important;
            font-weight: 800 !important;
        }
        div[class*="st-key-agr_wo_mgr_preview_"] button {
            border: 2px solid #0284C7 !important;
            border-radius: 9px !important;
            font-weight: 700 !important;
            box-shadow: 0 0 0 2px rgba(2, 132, 199, 0.18) !important;
            transition: border-color 0.15s ease, box-shadow 0.15s ease, transform 0.12s ease !important;
        }
        div[class*="st-key-agr_wo_mgr_preview_"] button:hover {
            border-color: #38BDF8 !important;
            box-shadow: 0 0 0 3px rgba(2, 132, 199, 0.34) !important;
            transform: translateY(-1px) !important;
        }
        div[class*="st-key-agr_wo_mgr_preview_"] button p,
        div[class*="st-key-agr_wo_mgr_preview_"] button span {
            font-weight: 700 !important;
        }
        /* Unified Export/Download Excel & PDF Buttons — Calm Forest/Emerald Green + White Text (Distinct from Red Close) */
        div[class*="st-key-agr_wo_mgr_dl_"] button,
        .st-key-agr_wo_mgr_export_selected_xlsx_btn button,
        .st-key-agr_dc_dl_excel_btn button,
        .st-key-agr_dc_dl_pdf_btn button,
        .st-key-agr_wo_sf_dl_excel_btn button,
        .st-key-agr_wo_sf_dl_pdf_btn button {
            background: linear-gradient(135deg, #1b4d3e 0%, #14532d 100%) !important;
            background-color: #166534 !important;
            color: #ffffff !important;
            border: 1.5px solid #4ade80 !important;
            border-radius: 9px !important;
            font-weight: 800 !important;
            box-shadow: 0 3px 10px rgba(20, 83, 45, 0.34) !important;
            transition: background 0.15s ease, border-color 0.15s ease, transform 0.12s ease !important;
        }
        div[class*="st-key-agr_wo_mgr_dl_"] button:hover:not(:disabled),
        .st-key-agr_wo_mgr_export_selected_xlsx_btn button:hover:not(:disabled),
        .st-key-agr_dc_dl_excel_btn button:hover:not(:disabled),
        .st-key-agr_dc_dl_pdf_btn button:hover:not(:disabled),
        .st-key-agr_wo_sf_dl_excel_btn button:hover:not(:disabled),
        .st-key-agr_wo_sf_dl_pdf_btn button:hover:not(:disabled) {
            background: linear-gradient(135deg, #166534 0%, #15803d 100%) !important;
            background-color: #15803d !important;
            border-color: #86efac !important;
            color: #ffffff !important;
            transform: translateY(-1px) !important;
        }
        div[class*="st-key-agr_wo_mgr_dl_"] button p,
        div[class*="st-key-agr_wo_mgr_dl_"] button span,
        .st-key-agr_wo_mgr_export_selected_xlsx_btn button p,
        .st-key-agr_wo_mgr_export_selected_xlsx_btn button span,
        .st-key-agr_dc_dl_excel_btn button p,
        .st-key-agr_dc_dl_excel_btn button span,
        .st-key-agr_dc_dl_pdf_btn button p,
        .st-key-agr_dc_dl_pdf_btn button span,
        .st-key-agr_wo_sf_dl_excel_btn button p,
        .st-key-agr_wo_sf_dl_excel_btn button span,
        .st-key-agr_wo_sf_dl_pdf_btn button p,
        .st-key-agr_wo_sf_dl_pdf_btn button span {
            color: #ffffff !important;
            font-weight: 800 !important;
        }
        .st-key-agr_wo_sf_toggle_btn button {
            background: linear-gradient(135deg, #1E3A8A 0%, #0369A1 100%) !important;
            color: #FFFFFF !important;
            border: 1.5px solid #38BDF8 !important;
            border-radius: 10px !important;
            font-weight: 800 !important;
            font-size: 0.90rem !important;
            box-shadow: 0 3px 10px rgba(3, 105, 161, 0.30) !important;
        }
        .st-key-agr_wo_sf_toggle_btn button p,
        .st-key-agr_wo_sf_toggle_btn button span {
            color: #FFFFFF !important;
            font-weight: 800 !important;
        }
        div[class*="st-key-agr_wo_sf_load_"] button {
            background: #1D4ED8 !important;
            color: #FFFFFF !important;
            border: 1.5px solid #60A5FA !important;
            border-radius: 8px !important;
            font-weight: 700 !important;
            font-size: 0.78rem !important;
            padding: 0.22rem 0.55rem !important;
            min-height: 30px !important;
        }
        div[class*="st-key-agr_wo_sf_load_"] button:hover:not(:disabled) {
            background: #1E40AF !important;
            border-color: #93C5FD !important;
        }
        div[class*="st-key-agr_wo_sf_load_"] button p,
        div[class*="st-key-agr_wo_sf_load_"] button span {
            color: #FFFFFF !important;
            font-weight: 700 !important;
            font-size: 0.78rem !important;
        }
        /* Work Orders Filter & Sort Toolbar — Balanced Horizontal Proportions & Unified Row Height */
        .st-key-agr_wo_sf_toolbar [data-testid="stHorizontalBlock"] {
            align-items: flex-end !important;
        }
        .st-key-agr_wo_sf_toolbar [data-testid="stColumn"] {
            min-width: 0 !important;
        }
        .st-key-agr_wo_sf_toolbar [data-testid="stSelectbox"],
        .st-key-agr_wo_sf_toolbar [data-testid="stMultiSelect"],
        .st-key-agr_wo_sf_toolbar [data-testid="stButton"] {
            width: 100% !important;
            min-width: 0 !important;
        }
        .st-key-agr_wo_sf_toolbar [data-testid="stWidgetLabel"] p {
            white-space: normal !important;
            line-height: 1.25 !important;
            overflow-wrap: break-word !important;
        }
        .st-key-agr_wo_sf_toolbar [data-testid="stSelectbox"] div:has(> input[role="combobox"]),
        .st-key-agr_wo_sf_toolbar [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
        .st-key-agr_wo_sf_toolbar [data-testid="stMultiSelect"] div:has(> [data-testid="stMultiSelectTagsContainer"]),
        .st-key-agr_wo_sf_toolbar [data-testid="stMultiSelect"] div[data-baseweb="select"] > div {
            width: 100% !important;
            min-width: 0 !important;
            min-height: 42px !important;
            box-sizing: border-box !important;
        }
        .st-key-agr_wo_sf_toolbar [data-testid="stSelectbox"] input,
        .st-key-agr_wo_sf_toolbar [data-testid="stSelectbox"] div[data-baseweb="select"] span,
        .st-key-agr_wo_sf_toolbar [data-testid="stMultiSelect"] input {
            overflow: hidden !important;
            text-overflow: ellipsis !important;
            white-space: nowrap !important;
        }
        .st-key-agr_wo_sf_toolbar .st-key-agr_wo_sf_reset_btn button {
            min-height: 42px !important;
            height: 42px !important;
            width: 100% !important;
            white-space: nowrap !important;
            overflow: hidden !important;
            text-overflow: ellipsis !important;
        }
        .st-key-agr_dc_open_new_proj_btn button {
            background: #1D4ED8 !important;
            background-color: #1D4ED8 !important;
            color: #FFFFFF !important;
            border: 2px solid #1E3A8A !important;
            border-radius: 9px !important;
            font-weight: 700 !important;
            box-shadow: 0 3px 10px rgba(29, 78, 216, 0.28) !important;
            transition: background 0.15s ease, border-color 0.15s ease, transform 0.12s ease !important;
        }
        .st-key-agr_dc_open_new_proj_btn button:hover:not(:disabled) {
            background: #1E40AF !important;
            background-color: #1E40AF !important;
            border-color: #172554 !important;
            color: #FFFFFF !important;
            transform: translateY(-1px) !important;
        }
        .st-key-agr_dc_open_new_proj_btn button p,
        .st-key-agr_dc_open_new_proj_btn button span {
            color: #FFFFFF !important;
            font-weight: 700 !important;
        }
        .st-key-agr_dc_close_btn button {
            background: #dc2626 !important;
            background-color: #dc2626 !important;
            color: #ffffff !important;
            border: 1.5px solid #f87171 !important;
            border-radius: 9px !important;
            font-weight: 800 !important;
            box-shadow: 0 3px 10px rgba(185, 28, 28, 0.34) !important;
            transition: background 0.15s ease, border-color 0.15s ease, transform 0.12s ease !important;
        }
        .st-key-agr_dc_close_btn button:hover:not(:disabled) {
            background: #b91c1c !important;
            background-color: #b91c1c !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
            transform: translateY(-1px) !important;
        }
        .st-key-agr_dc_close_btn button p,
        .st-key-agr_dc_close_btn button span {
            color: #ffffff !important;
            font-weight: 800 !important;
        }
        div[class*="st-key-agr_wo_mgr_del_"] button {
            background: #991B1B !important;
            background-color: #991B1B !important;
            color: #FFFFFF !important;
            border: 2px solid #7F1D1D !important;
            border-radius: 9px !important;
            font-weight: 800 !important;
            box-shadow: 0 3px 10px rgba(153, 27, 27, 0.34) !important;
            transition: background 0.15s ease, border-color 0.15s ease, color 0.15s ease, transform 0.12s ease !important;
        }
        div[class*="st-key-agr_wo_mgr_del_"] button:hover:not(:disabled) {
            background: #B91C1C !important;
            background-color: #B91C1C !important;
            border-color: #DC2626 !important;
            color: #FFFFFF !important;
            box-shadow: 0 4px 12px rgba(185, 28, 28, 0.44) !important;
            transform: translateY(-1px) !important;
        }
        div[class*="st-key-agr_wo_mgr_del_"] button p,
        div[class*="st-key-agr_wo_mgr_del_"] button span {
            color: #FFFFFF !important;
            font-weight: 800 !important;
        }
        div[class*="st-key-agr_wo_mgr_copy_"] button {
            background: rgba(2, 132, 199, 0.22) !important;
            color: #000000 !important;
            border: 2px solid #0284C7 !important;
            border-radius: 9px !important;
            font-weight: 800 !important;
            box-shadow: 0 0 0 2px rgba(2, 132, 199, 0.20) !important;
            transition: background 0.15s ease, border-color 0.15s ease, color 0.15s ease, transform 0.12s ease !important;
        }
        div[class*="st-key-agr_wo_mgr_copy_"] button:hover:not(:disabled) {
            background: #0284C7 !important;
            border-color: #38BDF8 !important;
            color: #FFFFFF !important;
            box-shadow: 0 0 0 3px rgba(56, 189, 248, 0.36) !important;
            transform: translateY(-1px) !important;
        }
        div[class*="st-key-agr_wo_mgr_copy_"] button p,
        div[class*="st-key-agr_wo_mgr_copy_"] button span,
        div[class*="st-key-agr_wo_mgr_copy_"] button svg {
            color: #000000 !important;
            fill: #000000 !important;
            font-weight: 800 !important;
        }
        div[class*="st-key-agr_wo_mgr_copy_"] button:hover:not(:disabled) p,
        div[class*="st-key-agr_wo_mgr_copy_"] button:hover:not(:disabled) span,
        div[class*="st-key-agr_wo_mgr_copy_"] button:hover:not(:disabled) svg {
            color: #FFFFFF !important;
            fill: #FFFFFF !important;
        }
        .st-key-mgr_copy_wo_panel {
            background: rgba(15, 23, 42, 0.86) !important;
            border: 2px solid #38BDF8 !important;
            border-radius: 12px !important;
            padding: 12px 14px !important;
            margin-top: 10px !important;
            box-shadow: 0 6px 20px rgba(2, 132, 199, 0.28) !important;
        }
        /* Unified Disabled Gray State for Work Orders Manager Action Buttons (Edit, Copy, Download Excel, Download PDF, Close, Delete) */
        div[class*="st-key-agr_wo_mgr_edit_"] button:disabled,
        div[class*="st-key-agr_wo_mgr_copy_"] button:disabled,
        div[class*="st-key-agr_wo_mgr_dl_"] button:disabled,
        div[class*="st-key-agr_wo_mgr_close_"] button:disabled,
        div[class*="st-key-agr_wo_mgr_del_"] button:disabled {
            background: #334155 !important;
            background-color: #334155 !important;
            color: #94A3B8 !important;
            border: 2px solid #64748B !important;
            opacity: 0.42 !important;
            box-shadow: none !important;
            transform: none !important;
            cursor: not-allowed !important;
        }
        div[class*="st-key-agr_wo_mgr_edit_"] button:disabled p,
        div[class*="st-key-agr_wo_mgr_edit_"] button:disabled span,
        div[class*="st-key-agr_wo_mgr_copy_"] button:disabled p,
        div[class*="st-key-agr_wo_mgr_copy_"] button:disabled span,
        div[class*="st-key-agr_wo_mgr_dl_"] button:disabled p,
        div[class*="st-key-agr_wo_mgr_dl_"] button:disabled span,
        div[class*="st-key-agr_wo_mgr_close_"] button:disabled p,
        div[class*="st-key-agr_wo_mgr_close_"] button:disabled span,
        div[class*="st-key-agr_wo_mgr_del_"] button:disabled p,
        div[class*="st-key-agr_wo_mgr_del_"] button:disabled span {
            color: #94A3B8 !important;
        }
        .st-key-agr_wo_backup_restore_card .bk-upload-summary {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 8px;
            padding: 0.42rem 0.72rem;
            margin: 0.55rem 0 0.42rem 0;
            border-radius: 8px;
            background: #DCFCE7;
            border: 1.5px solid #16A34A;
            color: #065F46;
            font-size: 0.83rem;
            font-weight: 800;
        }
        /* Selected Work Order Preview Table (Full Multi-Line Wrapping on Description) */
        .wo-sel-items-table-wrap {
            width: 100%;
            overflow-x: auto;
            margin: 6px 0 10px 0;
            border-radius: 10px;
            border: 1px solid rgba(148, 163, 184, 0.30);
            background: #0f172a;
        }
        table.wo-sel-items-table {
            width: 100%;
            border-collapse: collapse;
            font-family: "Segoe UI", Tahoma, Arial, sans-serif;
            font-size: 0.85rem;
            color: #e2e8f0;
        }
        table.wo-sel-items-table thead th {
            background: #1e293b;
            color: #7dd3fc;
            font-weight: 800;
            font-size: 0.81rem;
            padding: 8px 9px;
            border-bottom: 1.5px solid rgba(148, 163, 184, 0.35);
            text-align: center;
            white-space: normal;
            line-height: 1.25;
        }
        table.wo-sel-items-table tbody tr td {
            padding: 7px 9px;
            border-bottom: 1px solid rgba(148, 163, 184, 0.22);
            vertical-align: top;
            line-height: 1.45;
        }
        table.wo-sel-items-table tbody tr:nth-child(even) {
            background: rgba(30, 41, 59, 0.44);
        }
        table.wo-sel-items-table tbody tr:hover {
            background: rgba(56, 189, 248, 0.12);
        }
        table.wo-sel-items-table td.sel-compact {
            text-align: center;
            white-space: nowrap;
            vertical-align: top;
        }
        table.wo-sel-items-table td.sel-desc {
            white-space: normal !important;
            word-break: break-word;
            overflow-wrap: anywhere;
            vertical-align: top;
            text-align: start;
            min-width: 260px;
            max-width: 460px;
        }
        table.wo-sel-items-table td.sel-num {
            text-align: right;
            font-variant-numeric: tabular-nums;
            white-space: nowrap;
            vertical-align: top;
            font-weight: 700;
        }
        /* Selected Work Order Detail Table: Auto Text Wrapping inside cells (single row per record) */
        table.wo-sel-items-table.wo-sel-details-table {
            width: 100%;
            table-layout: auto;
        }
        table.wo-sel-items-table.wo-sel-details-table thead th,
        table.wo-sel-items-table.wo-sel-details-table tbody td {
            white-space: normal !important;
            word-break: break-word !important;
            overflow-wrap: anywhere !important;
            text-align: center;
            vertical-align: middle;
        }
        table.wo-sel-items-table.wo-sel-details-table tbody td.sel-num {
            white-space: nowrap !important;
            text-align: right;
        }
        /* Standalone Section: Detailed Estimated Cost for Work Orders/Projects */
        .detailed-cost-divider {
            border: 0;
            height: 1px;
            background: linear-gradient(90deg, transparent, rgba(148, 163, 184, 0.45), transparent);
            margin: 14px 0 6px 0;
        }
        .section-center-title-cost {
            color: #7dd3fc;
            border: 1.5px solid rgba(125, 211, 252, 0.55);
            border-bottom: 5px double #38bdf8;
        }
        .st-key-agr_detailed_cost_section {
            background: rgba(15, 23, 42, 0.52) !important;
            border: 1.5px solid rgba(96, 165, 250, 0.35) !important;
            border-radius: 12px !important;
            padding: 0.75rem 0.95rem 0.85rem 0.95rem !important;
            margin-top: 0.25rem !important;
        }
        .st-key-agr_dc_top_bar [data-testid="stHorizontalBlock"] {
            display: flex !important;
            flex-wrap: nowrap !important;
            align-items: flex-end !important;
            gap: 8px !important;
        }
        .st-key-agr_dc_top_bar [data-testid="stColumn"] {
            min-width: 0 !important;
        }
        .st-key-agr_dc_top_bar [data-testid="stColumn"] [data-testid="stVerticalBlock"],
        .st-key-agr_dc_top_bar [data-testid="stColumn"] [data-testid="stElementContainer"],
        .st-key-agr_dc_top_bar [data-testid="stColumn"] [data-testid="stMarkdownContainer"] {
            min-width: 0 !important;
            max-width: 100% !important;
            margin-bottom: 0 !important;
        }
        .st-key-agr_detailed_cost_section .dc-summary-pill {
            display: flex;
            flex-wrap: nowrap;
            align-items: center;
            justify-content: space-between;
            gap: 6px;
            width: 100%;
            max-width: 100%;
            height: 40px;
            min-height: 40px;
            padding: 0 10px;
            margin: 0;
            border-radius: 9px;
            background: rgba(30, 58, 138, 0.32);
            border: 1px solid rgba(96, 165, 250, 0.50);
            color: #e0f2fe;
            font-size: 0.78rem;
            font-weight: 800;
            white-space: nowrap;
            overflow: hidden;
            box-sizing: border-box;
        }
        .st-key-agr_detailed_cost_section .dc-summary-pill > span {
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            min-width: 0;
        }
        .dc-cost-table-wrap {
            width: 100%;
            overflow-x: auto;
            margin-top: 8px;
            border-radius: 10px;
            border: 1px solid rgba(148, 163, 184, 0.30);
            background: #0f172a;
        }
        table.dc-cost-table {
            width: 100%;
            border-collapse: collapse;
            font-family: "Segoe UI", Tahoma, Arial, sans-serif;
            font-size: 0.85rem;
            color: #e2e8f0;
        }
        table.dc-cost-table thead th {
            background: #1e293b;
            color: #7dd3fc;
            font-weight: 800;
            font-size: 0.82rem;
            padding: 8px 10px;
            border-bottom: 1.5px solid rgba(148, 163, 184, 0.35);
            text-align: center;
            white-space: normal;
            line-height: 1.25;
        }
        table.dc-cost-table tbody tr.dc-item-row td {
            padding: 7px 10px;
            border-bottom: 1px solid rgba(148, 163, 184, 0.20);
            vertical-align: middle;
        }
        table.dc-cost-table tbody tr.dc-item-row:nth-child(even) {
            background: rgba(30, 41, 59, 0.42);
        }
        table.dc-cost-table tbody tr.dc-item-row:hover {
            background: rgba(56, 189, 248, 0.12);
        }
        table.dc-cost-table td.dc-num {
            text-align: right;
            font-variant-numeric: tabular-nums;
            white-space: nowrap;
            font-weight: 700;
        }
        table.dc-cost-table td.dc-center {
            text-align: center;
            white-space: nowrap;
        }
        table.dc-cost-table td.dc-loc {
            text-align: start;
            white-space: normal;
            word-break: break-word;
            min-width: 110px;
            max-width: 175px;
        }
        table.dc-cost-table td.dc-desc {
            text-align: start;
            white-space: normal;
            word-break: break-word;
            min-width: 145px;
        }
        table.dc-cost-table tbody tr.dc-subtotal-row td {
            background: rgba(51, 65, 85, 0.45);
            border-top: 1px solid rgba(148, 163, 184, 0.32);
            border-bottom: 1px solid rgba(148, 163, 184, 0.32);
            color: #e2e8f0;
            font-weight: 800;
            padding: 8px 10px;
            font-size: 0.87rem;
        }
        table.dc-cost-table tbody tr.dc-sep-row td {
            padding: 0;
            height: 10px;
            background: rgba(15, 23, 42, 0.92);
            border-bottom: 1px dashed rgba(148, 163, 184, 0.32);
        }
        table.dc-cost-table tfoot tr.dc-grand-total-row td {
            background: #1a2b2d;
            border-top: 1.5px solid rgba(110, 185, 148, 0.40);
            color: #e2e8f0;
            font-weight: 800;
            font-size: 0.96rem;
            padding: 10px 12px;
        }
        /* Work Order Generation Form Header Row — Centered Title (1.3x) & Adjacent Wrapped Preview Button */
        .st-key-wo_gen_form_hdr_row {
            padding: 2px 6px 0 6px !important;
            margin: 0 !important;
            min-height: 0 !important;
            width: 100% !important;
        }
        .st-key-wo_gen_form_hdr_row [data-testid="stHorizontalBlock"] {
            align-items: center !important;
            gap: 10px !important;
            width: 100% !important;
        }
        .st-key-wo_gen_form_hdr_row [data-testid="stColumn"] {
            min-width: 0 !important;
        }
        .st-key-wo_gen_form_hdr_row [data-testid="stColumn"]:nth-child(2) {
            display: flex !important;
            justify-content: center !important;
            align-items: center !important;
        }
        .st-key-wo_gen_form_hdr_row [data-testid="stColumn"]:nth-child(3) {
            display: flex !important;
            justify-content: flex-start !important;
            align-items: center !important;
        }
        .st-key-wo_gen_form_hdr_row [data-testid="stElementContainer"],
        .st-key-wo_gen_form_hdr_row [data-testid="stMarkdown"],
        .st-key-wo_gen_form_hdr_row [data-testid="stMarkdownContainer"],
        .st-key-wo_gen_form_hdr_row [data-testid="stButton"] {
            margin: 0 !important;
            padding: 0 !important;
        }
        .st-key-wo_gen_form_hdr_row .wo-gen-hdr-title {
            font-size: calc(1.04rem * 1.2 * 1.2 * 1.3) !important;
            font-weight: 900;
            color: #fbbf24;
            line-height: 1.2;
            white-space: nowrap;
            text-align: center;
            width: 100%;
            margin: 0;
            padding: 0;
        }
        .st-key-agr_preview_wo_names_btn button {
            display: inline-flex !important;
            align-items: center !important;
            justify-content: center !important;
            gap: 6px !important;
            padding: 5px 14px !important;
            min-height: 36px !important;
            height: auto !important;
            width: auto !important;
            min-width: max-content !important;
            max-width: none !important;
            line-height: 1.22 !important;
            border-radius: 8px !important;
            background: #4C1D95 !important;
            background-color: #4C1D95 !important;
            border: 1.5px solid #7C3AED !important;
            color: #FEF08A !important;
            font-weight: 700 !important;
            font-size: 0.86rem !important;
            white-space: nowrap !important;
            overflow: visible !important;
            text-align: center !important;
            box-shadow: 0 3px 10px rgba(76, 29, 149, 0.36) !important;
            transition: background 0.16s ease, border-color 0.16s ease, transform 0.12s ease !important;
        }
        .st-key-agr_preview_wo_names_btn button::before {
            content: "" !important;
            display: inline-block !important;
            width: 24px !important;
            height: 24px !important;
            flex-shrink: 0 !important;
            background-repeat: no-repeat !important;
            background-position: center !important;
            background-size: 24px 24px !important;
            background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23FEF08A' stroke-width='2.2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M2 12s3.8-7 10-7 10 7 10 7-3.8 7-10 7-10-7-10-7Z'/%3E%3Ccircle cx='12' cy='12' r='3.2'/%3E%3C/svg%3E") !important;
        }
        .st-key-agr_preview_wo_names_btn button:hover {
            background: #5B21B6 !important;
            background-color: #5B21B6 !important;
            border-color: #A78BFA !important;
            color: #FEF9C3 !important;
            transform: translateY(-1px) !important;
        }
        .st-key-agr_preview_wo_names_btn button p {
            margin: 0 !important;
            line-height: 1.2 !important;
            font-weight: 700 !important;
            font-size: 0.86rem !important;
            color: inherit !important;
            white-space: nowrap !important;
            overflow: visible !important;
            text-overflow: clip !important;
        }
        /* Exact Vertical Alignment for Read-Only AFE Panel in Work Order Generation Form */
        div[data-testid="stElementContainer"]:has(.wo-proj-afe-readonly-note),
        div[data-testid="stMarkdownContainer"]:has(.wo-proj-afe-readonly-note),
        div[data-testid="stMarkdown"]:has(.wo-proj-afe-readonly-note) {
            margin-top: 0 !important;
            margin-bottom: 0 !important;
            padding-top: 0 !important;
            padding-bottom: 0 !important;
        }
        .wo-proj-afe-readonly-note {
            height: 42px !important;
            min-height: 42px !important;
            margin: 0 !important;
            box-sizing: border-box !important;
        }
        /* ═════════════════════════════════════════════════════════════════════════
           SCOPED HIGH-CONTRAST LIGHT THEME — WORK ORDERS MANAGER ONLY
           Strictly isolated to [class*="st-key-agr_hist_exp"] (zero leakage)
           Preserves established action button colors (Green Export, Red Close/Del)
           ═════════════════════════════════════════════════════════════════════════ */
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"],
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"],
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] details,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] details,
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] details:not([open]),
        [class*="st-key-agr_hist_exp"] [data-testid="stExpanderDetails"] {
            background: #FFFFFF !important;
            background-color: #FFFFFF !important;
            border-color: #D1D5DB !important;
            color: #111827 !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary {
            background: linear-gradient(135deg, #0f2137 0%, #163252 100%) !important;
            background-color: #132944 !important;
            color: #7dd3fc !important;
            border-bottom: 1.5px solid #1e3a5f !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary:hover,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary:hover {
            background: linear-gradient(135deg, #152d4a 0%, #1d4068 100%) !important;
            background-color: #1a3759 !important;
            color: #bae6fd !important;
        }
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary p,
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary span,
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary div,
        [class*="st-key-agr_hist_exp"][data-testid="stExpander"] summary svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary p,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary span,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary div,
        [class*="st-key-agr_hist_exp"] [data-testid="stExpander"] summary svg {
            color: #7dd3fc !important;
            fill: #7dd3fc !important;
        }
        /* Cards & Panels inside Work Orders Manager */
        [class*="st-key-agr_hist_exp"] .st-key-mgr_edit_mode_banner_panel,
        [class*="st-key-agr_hist_exp"] .st-key-mgr_edit_fields_frame,
        [class*="st-key-agr_hist_exp"] .st-key-mgr_actual_wo_value_card {
            background: #FFFFFF !important;
            background-color: #FFFFFF !important;
            border: 1px solid #D1D5DB !important;
            box-shadow: 0 2px 8px rgba(0, 0, 0, 0.06) !important;
            color: #111827 !important;
        }
        /* Typography & Labels inside Work Orders Manager (strictly excluding buttons) */
        [class*="st-key-agr_hist_exp"] [data-testid="stMarkdown"] [data-testid="stMarkdownContainer"] p,
        [class*="st-key-agr_hist_exp"] [data-testid="stMarkdown"] [data-testid="stMarkdownContainer"] strong,
        [class*="st-key-agr_hist_exp"] [data-testid="stMarkdown"] [data-testid="stMarkdownContainer"] h1,
        [class*="st-key-agr_hist_exp"] [data-testid="stMarkdown"] [data-testid="stMarkdownContainer"] h2,
        [class*="st-key-agr_hist_exp"] [data-testid="stMarkdown"] [data-testid="stMarkdownContainer"] h3,
        [class*="st-key-agr_hist_exp"] [data-testid="stCaptionContainer"],
        [class*="st-key-agr_hist_exp"] [data-testid="stCaptionContainer"] p,
        [class*="st-key-agr_hist_exp"] [data-testid="stWidgetLabel"],
        [class*="st-key-agr_hist_exp"] [data-testid="stWidgetLabel"] label,
        [class*="st-key-agr_hist_exp"] [data-testid="stWidgetLabel"] p,
        [class*="st-key-agr_hist_exp"] [data-testid="stWidgetLabel"] span,
        [class*="st-key-agr_hist_exp"] .wo-seg-field-lbl,
        [class*="st-key-agr_hist_exp"] .wo-seg-field-lbl > span:first-child,
        [class*="st-key-agr_hist_exp"] .st-key-mgr_edit_fields_frame label,
        [class*="st-key-agr_hist_exp"] .st-key-mgr_edit_fields_frame label p,
        [class*="st-key-agr_hist_exp"] .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"],
        [class*="st-key-agr_hist_exp"] .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"] p,
        [class*="st-key-agr_hist_exp"] .st-key-mgr_actual_wo_value_card [data-testid="stWidgetLabel"] p {
            color: #111827 !important;
        }
        [class*="st-key-agr_hist_exp"] .wo-proj-afe-readonly-note {
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
            border: 1px solid #9CA3AF !important;
            color: #000000 !important;
        }
        [class*="st-key-agr_hist_exp"] .wo-proj-afe-readonly-note * {
            color: #000000 !important;
        }
        /* Unified Light Gray (#E5E7EB) Surface + Black (#000000) Text for ALL Inputs in Work Orders Manager (incl. Edit Mode) */
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInputRootElement"],
        [class*="st-key-agr_hist_exp"] [data-testid="stTextAreaRootElement"],
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInput"] div[data-baseweb="input"],
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInput"] div[data-baseweb="base-input"],
        [class*="st-key-agr_hist_exp"] [data-testid="stTextArea"] div[data-baseweb="textarea"],
        [class*="st-key-agr_hist_exp"] [data-testid="stTextArea"] div[data-baseweb="base-input"],
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] > div > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] div[data-baseweb="input"],
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] div[data-baseweb="base-input"],
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] > div > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div:has(> input[role="combobox"]),
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div:has(> [data-testid="stMultiSelectTagsContainer"]),
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="input"],
        [class*="st-key-agr_hist_exp"] [data-baseweb="base-input"],
        [class*="st-key-agr_hist_exp"] [data-baseweb="textarea"],
        [class*="st-key-agr_hist_exp"] .st-key-mgr_actual_wo_value_card [data-baseweb="input"],
        [class*="st-key-agr_hist_exp"] .st-key-mgr_actual_wo_value_card [data-baseweb="base-input"] {
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
            border: 1px solid #9CA3AF !important;
            box-shadow: none !important;
            color: #000000 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInputRootElement"] > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stTextAreaRootElement"] > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="input"] > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="base-input"] > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="textarea"] > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] div[data-baseweb="input"] > div {
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
            border: none !important;
            box-shadow: none !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInputRootElement"]:hover,
        [class*="st-key-agr_hist_exp"] [data-testid="stTextAreaRootElement"]:hover,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] div[data-baseweb="input"]:hover,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] > div:hover {
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
            border-color: #6B7280 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInputRootElement"]:focus-within,
        [class*="st-key-agr_hist_exp"] [data-testid="stTextAreaRootElement"]:focus-within,
        [class*="st-key-agr_hist_exp"] [data-baseweb="input"]:focus-within,
        [class*="st-key-agr_hist_exp"] [data-baseweb="base-input"]:focus-within,
        [class*="st-key-agr_hist_exp"] [data-baseweb="textarea"]:focus-within,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] div[data-baseweb="input"]:focus-within,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] > div:focus-within,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div[data-baseweb="select"] > div:focus-within {
            background: #DCE1E7 !important;
            background-color: #DCE1E7 !important;
            border-color: #374151 !important;
            box-shadow: 0 0 0 2px rgba(55, 65, 81, 0.22) !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInputRootElement"]:focus-within > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stTextAreaRootElement"]:focus-within > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="input"]:focus-within > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="base-input"]:focus-within > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="textarea"]:focus-within > div {
            background: #DCE1E7 !important;
            background-color: #DCE1E7 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInput"] input,
        [class*="st-key-agr_hist_exp"] [data-testid="stTextArea"] textarea,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] input,
        [class*="st-key-agr_hist_exp"] input,
        [class*="st-key-agr_hist_exp"] textarea,
        [class*="st-key-agr_hist_exp"] .st-key-mgr_actual_wo_value_card input {
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
            caret-color: #000000 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInput"] input:focus,
        [class*="st-key-agr_hist_exp"] [data-testid="stTextArea"] textarea:focus,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] input:focus,
        [class*="st-key-agr_hist_exp"] input:focus,
        [class*="st-key-agr_hist_exp"] textarea:focus {
            background: #DCE1E7 !important;
            background-color: #DCE1E7 !important;
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] span,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] div,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] input {
            background: transparent !important;
            background-color: transparent !important;
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
            caret-color: #000000 !important;
        }
        [class*="st-key-agr_hist_exp"] input::placeholder,
        [class*="st-key-agr_hist_exp"] textarea::placeholder {
            color: #4B5563 !important;
            -webkit-text-fill-color: #4B5563 !important;
            opacity: 1 !important;
        }
        /* Disabled / Readonly Input State inside Work Orders Manager (#D1D5DB surface + #374151 text) */
        [class*="st-key-agr_hist_exp"] [data-testid="stTextInputRootElement"]:has(input:disabled),
        [class*="st-key-agr_hist_exp"] [data-testid="stTextAreaRootElement"]:has(textarea:disabled),
        [class*="st-key-agr_hist_exp"] [data-baseweb="input"]:has(input:disabled),
        [class*="st-key-agr_hist_exp"] [data-baseweb="base-input"]:has(input:disabled),
        [class*="st-key-agr_hist_exp"] [data-baseweb="textarea"]:has(textarea:disabled),
        [class*="st-key-agr_hist_exp"] [data-baseweb="select"][aria-disabled="true"] > div,
        [class*="st-key-agr_hist_exp"] [data-baseweb="select"]:has(input:disabled) > div {
            background: #D1D5DB !important;
            background-color: #D1D5DB !important;
            border: 1px solid #9CA3AF !important;
        }
        [class*="st-key-agr_hist_exp"] input:disabled,
        [class*="st-key-agr_hist_exp"] input[readonly],
        [class*="st-key-agr_hist_exp"] textarea:disabled,
        [class*="st-key-agr_hist_exp"] textarea[readonly] {
            background: #D1D5DB !important;
            background-color: #D1D5DB !important;
            color: #374151 !important;
            -webkit-text-fill-color: #374151 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-baseweb="select"][aria-disabled="true"] span,
        [class*="st-key-agr_hist_exp"] [data-baseweb="select"]:has(input:disabled) span {
            color: #374151 !important;
            -webkit-text-fill-color: #374151 !important;
        }
        /* Force Crisp Black (#000000) Text inside Issued Date (stDateInput — React Aria & BaseWeb) in Work Orders Manager */
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] [data-testid="stDateInputField"],
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] [data-testid="stDateInputField"] *,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] [role="spinbutton"],
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] input,
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] input[readonly],
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] div:not([data-testid="stWidgetLabel"]),
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] span,
        div[class*="st-key-mgr_ed_issue_date_"] [data-testid="stDateInputField"],
        div[class*="st-key-mgr_ed_issue_date_"] [data-testid="stDateInputField"] *,
        div[class*="st-key-mgr_ed_issue_date_"] [role="spinbutton"],
        div[class*="st-key-mgr_ed_issue_date_"] input,
        div[class*="st-key-mgr_ed_issue_date_"] input[readonly],
        div[class*="st-key-mgr_ed_issue_date_"] span,
        div[class*="st-key-mgr_ed_issue_date_"] [data-baseweb="input"],
        div[class*="st-key-mgr_ed_issue_date_"] [data-baseweb="input"] * {
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
            opacity: 1 !important;
            caret-color: #000000 !important;
            font-weight: 800 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] input,
        div[class*="st-key-mgr_ed_issue_date_"] input {
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stDateInput"] input:focus,
        div[class*="st-key-mgr_ed_issue_date_"] input:focus {
            background: #DCE1E7 !important;
            background-color: #DCE1E7 !important;
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
        }
        /* Distinct Darker (#BFC7D1) Dropdowns + Pitch-Black (#000000) Text & Chevron Arrow in Work Orders Manager */
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] > div > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div:has(> input[role="combobox"]),
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div:has(> [data-testid="stMultiSelectTagsContainer"]),
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div[data-baseweb="select"] > div {
            background: #BFC7D1 !important;
            background-color: #BFC7D1 !important;
            border: 1px solid #6B7280 !important;
            color: #000000 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] > div > div:hover,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] > div:hover,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div[data-baseweb="select"] > div:hover {
            background: #B3BCC8 !important;
            background-color: #B3BCC8 !important;
            border-color: #4B5563 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] > div > div:focus-within,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] > div:focus-within,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div[data-baseweb="select"] > div:focus-within {
            background: #AAB4C2 !important;
            background-color: #AAB4C2 !important;
            border-color: #374151 !important;
            box-shadow: 0 0 0 2px rgba(55, 65, 81, 0.24) !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] > div > div *,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] span,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] div,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] input {
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
            opacity: 1 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] > div svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] > div svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div[data-baseweb="select"] svg {
            color: #000000 !important;
            fill: #000000 !important;
            stroke: #000000 !important;
            opacity: 1 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] [data-testid="stTooltipIcon"] svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] [data-testid="stTooltipHoverTarget"] svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] [data-testid="stTooltipIcon"] svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] [data-testid="stTooltipHoverTarget"] svg {
            color: #374151 !important;
            stroke: #374151 !important;
            fill: none !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stSelectbox"] div[data-baseweb="select"] svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stMultiSelect"] div[data-baseweb="select"] svg {
            color: #111827 !important;
            fill: #111827 !important;
        }
        [class*="st-key-agr_hist_exp"] [data-testid="stTooltipIcon"] svg,
        [class*="st-key-agr_hist_exp"] [data-testid="stTooltipHoverTarget"] svg {
            color: #374151 !important;
            stroke: #374151 !important;
            fill: none !important;
        }
        /* Tables inside Work Orders Manager */
        [class*="st-key-agr_hist_exp"] .wo-sel-items-table-wrap {
            background: #FFFFFF !important;
            border: 1px solid #D1D5DB !important;
        }
        [class*="st-key-agr_hist_exp"] table.wo-sel-items-table {
            background: #FFFFFF !important;
            color: #111827 !important;
        }
        [class*="st-key-agr_hist_exp"] table.wo-sel-items-table thead th {
            background: #F3F4F6 !important;
            color: #111827 !important;
            border-bottom: 1.5px solid #D1D5DB !important;
        }
        [class*="st-key-agr_hist_exp"] table.wo-sel-items-table tbody tr td {
            color: #111827 !important;
            border-bottom: 1px solid #D1D5DB !important;
        }
        [class*="st-key-agr_hist_exp"] table.wo-sel-items-table tbody tr:nth-child(even) {
            background: #F9FAFB !important;
        }
        [class*="st-key-agr_hist_exp"] table.wo-sel-items-table tbody tr:hover {
            background: #F3F4F6 !important;
        }
    </style>""",
        unsafe_allow_html=True,
    )

    if _wo_is_open:
        # ── 4a & 4b. Agreement Items & Cost Plus Items (Managed via Pop-up Modals) ──
        cp_items_live = [
            dict(it) for it in (st.session_state.get("agr_cost_plus_items") or [])
            if isinstance(it, dict)
        ]

    # Trigger Cost Plus AI Translate (T) / Correct (C) floating modal when clicked
    _cp_ai_trig = st.session_state.pop("_agr_trigger_cp_ai", None)
    if isinstance(_cp_ai_trig, (list, tuple)) and len(_cp_ai_trig) == 2:
        _ai_row_idx, _ai_mode = int(_cp_ai_trig[0]), str(_cp_ai_trig[1])
        _ai_src_text = str(
            st.session_state.get(f"cp_dlg_desc_{_ai_row_idx}")
            or st.session_state.get(f"agr_cp_desc_{_ai_row_idx}")
            or ""
        ).strip()
        if not _ai_src_text:
            for _cp_it in (st.session_state.get("agr_cost_plus_items") or []):
                if isinstance(_cp_it, dict) and int(_cp_it.get("index", 0) or 0) == _ai_row_idx:
                    _ai_src_text = str(_cp_it.get("Description") or "").strip()
                    break
        _has_arabic_chars = bool(re.search(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]", _ai_src_text))
        if _ai_mode == "translate" and not _has_arabic_chars:
            # Translate (T) only translates Arabic -> English; do nothing for English/non-Arabic text
            pass
        else:
            _ai_spin_msg = (
                f"🌐 Translating Cost Plus Item #{_ai_row_idx} into 3 English engineering proposals..."
                if _ai_mode == "translate"
                else f"✨ Proofreading & refining Cost Plus Item #{_ai_row_idx} into 3 proposals..."
            )
            with st.spinner(_ai_spin_msg):
                _cp_props, _cp_err = call_wo_ai_assistant(
                    text=_ai_src_text,
                    mode=_ai_mode,
                    model_name=st.session_state.get("agr_wo_gemini_model", GEMINI_WO_MODELS[0]),
                )
            st.session_state["cp_ai_modal_row_idx"] = _ai_row_idx
            st.session_state["cp_ai_modal_mode"] = _ai_mode
            st.session_state["cp_ai_modal_proposals"] = _cp_props or []
            st.session_state["cp_ai_modal_error"] = str(_cp_err or "")
            st.session_state["wo_ai_modal_open"] = False
            st.session_state["cp_ai_modal_open"] = True

    # Prompt #46 Rule_03 guard: block removing uploaded Excel file while Create/Edit mode is active
    if _wo_any_focus_lock and st.session_state.get("pending_delete_action") == "remove_uploaded_file":
        st.session_state["pending_delete_action"] = None
        st.session_state["play_delete_cost_plus_beep"] = False
        _trigger_wo_workflow_lock_rule03()

    # Trigger audio beep once & open centered red confirmation modal when any delete action is pending (RULE_02)
    _dialog_opened_this_run = False
    if (
        st.session_state.get("pending_delete_cost_plus_idx") is not None
        or st.session_state.get("pending_delete_agr_rk")
        or st.session_state.get("pending_delete_mgr_item_idx") is not None
        or st.session_state.get("pending_delete_action")
    ):
        if st.session_state.get("play_delete_cost_plus_beep", False):
            st.session_state["play_delete_cost_plus_beep"] = False
            play_warning_sound(force=True)
        _show_delete_cost_plus_dialog()
        _dialog_opened_this_run = True
    elif st.session_state.get("show_cancel_wo_creation_modal", False):
        if st.session_state.get("play_cancel_wo_creation_beep", False):
            st.session_state["play_cancel_wo_creation_beep"] = False
            play_warning_sound(force=True)
        _show_cancel_wo_creation_dialog()
        _dialog_opened_this_run = True
    elif (
        st.session_state.get("wo_backdated_pending", False)
        and isinstance(st.session_state.get("wo_backdated_payload"), dict)
    ):
        if st.session_state.get("play_wo_backdated_beep", False):
            st.session_state["play_wo_backdated_beep"] = False
            play_warning_sound(force=True)
        _show_wo_backdated_confirm_dialog()
        _dialog_opened_this_run = True
    elif st.session_state.get("cp_ai_modal_open", False):
        _show_cost_plus_ai_dialog()
        _dialog_opened_this_run = True
    elif (
        st.session_state.get("show_mgr_qty_confirm_popup", False)
        and str(st.session_state.get("wo_lifecycle_mode", "create")) == "manage_edit"
    ):
        if st.session_state.get("play_mgr_qty_confirm_beep", False):
            st.session_state["play_mgr_qty_confirm_beep"] = False
            play_warning_sound(force=True)
        _show_manager_qty_confirm_dialog()
        _dialog_opened_this_run = True
    elif (
        st.session_state.get("show_woi_qty_confirm_popup", False)
        and st.session_state.get("has_pending_qty_edits", False)
        and str(st.session_state.get("wo_lifecycle_mode", "create")) == "create"
    ):
        if st.session_state.get("play_woi_qty_confirm_beep", False):
            st.session_state["play_woi_qty_confirm_beep"] = False
            play_warning_sound(force=True)
        _show_woi_qty_confirm_dialog()
        _dialog_opened_this_run = True

    # Update top live count pill with combined Agreement + active Cost Plus count
    active_cp_live = _get_active_cost_plus_items(cp_items_live)
    _cur_active_cp_indices = {int(cp.get("index", 0)) for cp in active_cp_live if int(cp.get("index", 0)) > 0}
    _suppress_cp_toast = bool(st.session_state.pop("_agr_suppress_cp_add_toast_once", False))
    if "_agr_prev_active_cp_indices" not in st.session_state or _suppress_cp_toast:
        st.session_state["_agr_prev_active_cp_indices"] = set(_cur_active_cp_indices)
    else:
        _prev_active_cp_indices = set(st.session_state.get("_agr_prev_active_cp_indices") or set())
        _newly_added_cp_indices = sorted(_cur_active_cp_indices - _prev_active_cp_indices)
        if _newly_added_cp_indices:
            _latest_cp_idx = _newly_added_cp_indices[-1]
            _latest_cp_item = next(
                (cp for cp in active_cp_live if int(cp.get("index", 0)) == _latest_cp_idx),
                None,
            )
            _cp_desc_txt = str((_latest_cp_item or {}).get("Description") or "").strip()
            _cp_label = _cp_desc_txt if _cp_desc_txt else f"Cost Plus Item #{_latest_cp_idx}"
            if len(_cp_label) > 95:
                _cp_label = _cp_label[:92].rstrip() + "..."
            show_success_banner(f"تم إضافة البند: {_cp_label}", scope="screen")
        st.session_state["_agr_prev_active_cp_indices"] = set(_cur_active_cp_indices)
    valid_agr_count = sum(
        1 for it in cart.values()
        if isinstance(it, dict) and round(clean_float(it.get("qty", 0.0), 0.0), 2) > 0
    )
    unified_wo_count = valid_agr_count + len(active_cp_live)
    if c_cart_info_ph is not None:
        c_cart_info_ph.markdown(
            f"""<div dir="ltr" style="direction:ltr; margin-top:26px; padding:7px 10px; border-radius:8px;
                background:#065f46; border:1.5px solid #047857; color:#ecfdf5;
                font-weight:800; text-align:center; box-shadow:0 3px 10px rgba(6, 95, 70, 0.25);">
                Work Order Items: {unified_wo_count}
            </div>""",
            unsafe_allow_html=True,
        )

    # ── 4c & 5. Combined Gray Outer Frame Wrapping Both Work Order Items & Work Order Generation Form ──
    history = get_wo_history()
    suggested_wo_no = suggest_next_wo_number(history)

    st.session_state.setdefault("wo_seg_version", 0)
    st.session_state.setdefault("wo_backdated_pending", False)
    st.session_state.setdefault("wo_backdated_payload", None)

    if "_agr_pending_wo_number" in st.session_state:
        _pend_no = str(st.session_state.pop("_agr_pending_wo_number") or suggested_wo_no)
        _set_stage1_wo_segments(_pend_no, history=history, bump_version=True)
    else:
        _cur_seg_v = int(st.session_state.get("wo_seg_version", 0))
        if f"wo_seg_d_v{_cur_seg_v}" not in st.session_state:
            _init_src = st.session_state.get("agr_wo_number_input") or suggested_wo_no
            _set_stage1_wo_segments(_init_src, history=history, bump_version=False)
    if "agr_wo_editing_id" not in st.session_state:
        st.session_state["agr_wo_editing_id"] = ""
    if "agr_wo_editing_number" not in st.session_state:
        st.session_state["agr_wo_editing_number"] = ""
    if "agr_wo_project_site_input" not in st.session_state:
        st.session_state["agr_wo_project_site_input"] = _PROJECT_NONE_OPTION
    if "agr_wo_duration_input" not in st.session_state:
        st.session_state["agr_wo_duration_input"] = ""
    if "agr_wo_location_input" not in st.session_state:
        st.session_state["agr_wo_location_input"] = ""
    if "agr_wo_type_input" not in st.session_state:
        st.session_state["agr_wo_type_input"] = _WO_TYPE_NONE_OPTION
    if "agr_wo_work_desc" not in st.session_state:
        st.session_state["agr_wo_work_desc"] = ""
    if "agr_wo_ai_proposals" not in st.session_state:
        st.session_state["agr_wo_ai_proposals"] = []
    if "agr_wo_ai_mode" not in st.session_state:
        st.session_state["agr_wo_ai_mode"] = ""
    if "agr_wo_ai_error" not in st.session_state:
        st.session_state["agr_wo_ai_error"] = ""
    if "agr_wo_ai_applied_notice" not in st.session_state:
        st.session_state["agr_wo_ai_applied_notice"] = ""
    if "agr_wo_gemini_model" not in st.session_state:
        st.session_state["agr_wo_gemini_model"] = GEMINI_WO_MODELS[0]

    # Shared CSS for Compact Locked Segmented Dash Inputs ([D] - [MM] - [YYYY] - [S]) & Inline Read-Only Preview
    st.markdown(
        """<style>
        .wo-seg-field-lbl {
            font-size: 0.875rem;
            font-weight: 800;
            color: #f8fafc;
            margin: 0 0 3px 0;
            line-height: 1.3;
        }
        .wo-seg-legend {
            display: inline-block;
            font-size: 0.73rem;
            font-weight: 800;
            color: #fde68a;
            background: rgba(15, 23, 42, 0.72);
            border: 1px solid rgba(251, 191, 36, 0.42);
            border-radius: 6px;
            padding: 2px 8px;
            margin: 0 0 5px 0;
            line-height: 1.35;
        }
        .wo-seg-dash {
            display: flex;
            align-items: center;
            justify-content: center;
            height: 34px;
            font-size: 1.15rem;
            font-weight: 900;
            color: #fbbf24;
            user-select: none;
            -webkit-user-select: none;
            pointer-events: none;
            line-height: 1;
            margin: 0;
            padding: 0;
        }
        .st-key-wo_seg_input_row_frame,
        .st-key-mgr_copy_wo_seg_input_row_frame {
            max-width: 295px !important;
            background: rgba(15, 23, 42, 0.82) !important;
            border: 1.5px solid rgba(251, 191, 36, 0.75) !important;
            border-radius: 10px !important;
            padding: 3px 7px !important;
            box-shadow: 0 2px 10px rgba(0, 0, 0, 0.25), inset 0 1px 0 rgba(251, 191, 36, 0.18) !important;
            box-sizing: border-box !important;
        }
        .st-key-mgr_wo_seg_input_row_frame {
            max-width: 295px !important;
            background: #E5E7EB !important;
            background-color: #E5E7EB !important;
            border: 1px solid #9CA3AF !important;
            border-radius: 10px !important;
            padding: 3px 7px !important;
            box-shadow: none !important;
            box-sizing: border-box !important;
        }
        .st-key-mgr_wo_seg_input_row_frame .wo-seg-dash {
            color: #111827 !important;
        }
        .st-key-wo_seg_input_row_frame [data-testid="stHorizontalBlock"],
        .st-key-mgr_wo_seg_input_row_frame [data-testid="stHorizontalBlock"],
        .st-key-mgr_copy_wo_seg_input_row_frame [data-testid="stHorizontalBlock"] {
            direction: ltr !important;
            gap: 2px !important;
            align-items: center !important;
            flex-wrap: nowrap !important;
        }
        .st-key-wo_seg_input_row_frame [data-testid="stColumn"],
        .st-key-mgr_wo_seg_input_row_frame [data-testid="stColumn"],
        .st-key-mgr_copy_wo_seg_input_row_frame [data-testid="stColumn"] {
            min-width: 0 !important;
            padding: 0 !important;
        }
        .st-key-wo_seg_input_row_frame [data-baseweb="input"],
        .st-key-mgr_wo_seg_input_row_frame [data-baseweb="input"],
        .st-key-mgr_copy_wo_seg_input_row_frame [data-baseweb="input"] {
            height: 34px !important;
            min-height: 34px !important;
        }
        .st-key-wo_seg_input_row_frame input,
        .st-key-mgr_wo_seg_input_row_frame input,
        .st-key-mgr_copy_wo_seg_input_row_frame input {
            direction: ltr !important;
            text-align: center !important;
            font-weight: 900 !important;
            font-size: 0.94rem !important;
            font-variant-numeric: tabular-nums !important;
            padding: 2px 3px !important;
            min-width: 0 !important;
        }
        .st-key-wo_gen_inner_form_box {
            margin-top: -16px !important;
            padding: 6px 10px 6px 10px !important;
        }
        .st-key-wo_gen_inner_form_box > [data-testid="stVerticalBlock"] {
            gap: 4px !important;
        }
        .st-key-wo_desc_row_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"],
        .st-key-wo_desc_row_wrap [data-testid="stHorizontalBlock"] {
            align-items: flex-start !important;
            justify-content: space-between !important;
            column-gap: 14px !important;
            gap: 14px !important;
            padding-inline-end: 0 !important;
            margin-right: 0 !important;
        }
        .st-key-wo_desc_row_wrap [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:first-child {
            flex: 1 1 auto !important;
            width: auto !important;
            max-width: calc(100% - 226px) !important;
            min-width: 0 !important;
            align-self: flex-start !important;
            margin-top: -6px !important;
            box-sizing: border-box !important;
        }
        .st-key-wo_desc_row_wrap [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:last-child {
            flex: 0 0 212px !important;
            width: 212px !important;
            min-width: 192px !important;
            max-width: 232px !important;
            align-self: flex-start !important;
            margin-left: auto !important;
            margin-right: 0 !important;
            padding-inline-end: 0 !important;
            padding-right: 0 !important;
            box-sizing: border-box !important;
        }
        .st-key-wo_desc_row_wrap [data-testid="stColumn"]:first-child [data-testid="stTextArea"],
        .st-key-wo_desc_row_wrap [data-testid="stColumn"]:first-child [data-baseweb="textarea"],
        .st-key-wo_desc_row_wrap [data-testid="stColumn"]:first-child textarea {
            width: 100% !important;
            max-width: 100% !important;
            min-width: 0 !important;
            box-sizing: border-box !important;
            overflow-x: hidden !important;
            overflow-wrap: anywhere !important;
            word-break: break-word !important;
        }
        .st-key-wo_ai_btn_row {
            width: 100% !important;
            min-width: 0 !important;
            padding-top: 25px !important;
            padding-inline-end: 0 !important;
            margin-left: auto !important;
            margin-right: 0 !important;
            align-self: flex-start !important;
            transform: translateY(calc(-0.5 * var(--wo-action-btn-height, 34px))) !important;
        }
        .st-key-wo_ai_btn_row [data-testid="stHorizontalBlock"] {
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            align-items: flex-start !important;
            justify-content: flex-end !important;
            gap: 6px !important;
            width: 100% !important;
            min-width: 0 !important;
            padding-inline-end: 0 !important;
            margin-right: 0 !important;
        }
        .st-key-wo_desc_row_wrap .st-key-wo_ai_btn_row [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
        .st-key-wo_desc_row_wrap .st-key-wo_ai_btn_row [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:first-child,
        .st-key-wo_desc_row_wrap .st-key-wo_ai_btn_row [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:last-child {
            flex: 1 1 0 !important;
            width: 50% !important;
            min-width: 0 !important;
            max-width: none !important;
            margin-top: 0 !important;
            margin-left: 0 !important;
            margin-right: 0 !important;
            padding: 0 !important;
        }
        .st-key-wo_ai_btn_row [data-testid="stElementContainer"],
        .st-key-wo_ai_btn_row [data-testid="stButton"] {
            width: 100% !important;
            min-width: 0 !important;
        }
        .st-key-wo_ai_btn_row button {
            width: 100% !important;
            min-width: 0 !important;
            min-height: 34px !important;
            height: 34px !important;
            padding: 2px 8px !important;
            font-size: 0.78rem !important;
            font-weight: 800 !important;
            white-space: nowrap !important;
            line-height: 1.1 !important;
        }
        .wo-seg-preview-wrap {
            display: flex;
            align-items: flex-end;
            justify-content: center;
            width: 100%;
            min-height: 40px;
        }
        .wo-seg-preview {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            flex-wrap: nowrap;
            gap: 6px;
            width: fit-content;
            max-width: 100%;
            height: 40px;
            min-height: 40px;
            margin: 0;
            padding: 0 10px;
            border-radius: 8px;
            font-size: 0.82rem;
            font-weight: 800;
            white-space: nowrap;
            user-select: text;
            cursor: default;
            box-sizing: border-box;
        }
        .wo-seg-preview-ok {
            background: rgba(6, 78, 59, 0.48);
            border: 1.5px solid rgba(52, 211, 153, 0.68);
            color: #d1fae5;
        }
        .wo-seg-preview-warn {
            background: rgba(153, 27, 27, 0.48);
            border: 1.5px solid rgba(251, 191, 36, 0.82);
            color: #fef3c7;
        }
        .wo-seg-preview-val {
            font-size: 0.92rem;
            font-weight: 900;
            letter-spacing: 0.02em;
            font-variant-numeric: tabular-nums;
            padding: 1px 8px;
            border-radius: 6px;
            background: rgba(15, 23, 42, 0.76);
            color: #ffffff;
        }
        /* Calm Slate Frame Around Work Order Header & Description Panel (Stage 1 & Manager Edit) */
        .st-key-wo_meta_compact_card,
        .st-key-mgr_edit_fields_frame {
            background: rgba(15, 23, 42, 0.72) !important;
            border: 1.5px solid rgba(148, 163, 184, 0.34) !important;
            border-radius: 10px !important;
            padding: 10px 12px 9px 12px !important;
            margin-bottom: 4px !important;
            box-sizing: border-box !important;
            box-shadow: 0 4px 14px rgba(2, 6, 23, 0.30) !important;
        }
        .st-key-wo_meta_compact_card > [data-testid="stVerticalBlock"],
        .st-key-mgr_edit_fields_frame > [data-testid="stVerticalBlock"] {
            gap: 5px !important;
        }
        .st-key-wo_meta_compact_card [data-testid="stHorizontalBlock"],
        .st-key-mgr_edit_fields_frame [data-testid="stHorizontalBlock"] {
            gap: 6px !important;
        }
        .st-key-wo_meta_compact_card [data-testid="stColumn"],
        .st-key-mgr_edit_fields_frame [data-testid="stColumn"] {
            min-width: 0 !important;
        }
        .st-key-wo_meta_compact_card label,
        .st-key-wo_meta_compact_card label p,
        .st-key-wo_meta_compact_card [data-testid="stWidgetLabel"],
        .st-key-wo_meta_compact_card [data-testid="stWidgetLabel"] [data-testid="stMarkdownContainer"],
        .st-key-wo_meta_compact_card [data-testid="stWidgetLabel"] [data-testid="stMarkdownContainer"] p,
        .st-key-wo_meta_compact_card [data-testid="stWidgetLabel"] p,
        .st-key-wo_meta_compact_card .wo-seg-field-lbl,
        .st-key-wo_meta_compact_card .wo-seg-field-lbl span,
        .st-key-mgr_edit_fields_frame label,
        .st-key-mgr_edit_fields_frame label p,
        .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"],
        .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"] [data-testid="stMarkdownContainer"],
        .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"] [data-testid="stMarkdownContainer"] p,
        .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"] p,
        .st-key-mgr_edit_fields_frame .wo-seg-field-lbl,
        .st-key-mgr_edit_fields_frame .wo-seg-field-lbl span {
            font-size: 1.014rem !important;
            font-weight: 800 !important;
            line-height: 1.28 !important;
        }
        .st-key-wo_meta_compact_card [data-testid="stWidgetLabel"],
        .st-key-wo_meta_compact_card .wo-seg-field-lbl,
        .st-key-mgr_edit_fields_frame [data-testid="stWidgetLabel"],
        .st-key-mgr_edit_fields_frame .wo-seg-field-lbl {
            margin-bottom: 3px !important;
        }
        .st-key-wo_meta_compact_card .wo-proj-afe-readonly-note.wo-meta-inline-box,
        .st-key-mgr_edit_fields_frame .wo-proj-afe-readonly-note.wo-meta-inline-box {
            font-size: 1.014rem !important;
            font-weight: 800 !important;
        }
        .st-key-wo_meta_compact_card [data-baseweb="input"],
        .st-key-wo_meta_compact_card [data-baseweb="select"] > div,
        .st-key-mgr_edit_fields_frame [data-baseweb="input"],
        .st-key-mgr_edit_fields_frame [data-baseweb="select"] > div {
            min-height: 34px !important;
            height: 34px !important;
        }
        .wo-meta-row-sep {
            height: 1px;
            background: linear-gradient(90deg, transparent 0%, rgba(148, 163, 184, 0.38) 15%, rgba(148, 163, 184, 0.38) 85%, transparent 100%);
            margin: 4px 0 4px 0;
        }
        .wo-meta-inline-box {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            gap: 5px;
            width: fit-content;
            max-width: 100%;
            height: 34px;
            min-height: 34px;
            padding: 0 8px;
            border-radius: 8px;
            font-size: 0.78rem;
            font-weight: 800;
            font-variant-numeric: tabular-nums;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            user-select: text;
            cursor: default;
            box-sizing: border-box;
        }
        .st-key-wo_meta_compact_card .st-key-wo_seg_input_row_frame {
            width: 100% !important;
            max-width: 100% !important;
        }
        .st-key-agr_wo_issue_date_input input {
            direction: ltr !important;
            text-align: center !important;
            font-size: 0.88rem !important;
            font-variant-numeric: tabular-nums !important;
            padding: 4px 6px !important;
        }
        .st-key-wo_meta_row1_wrap,
        .st-key-wo_meta_row2_wrap {
            width: 100% !important;
            max-width: 100% !important;
        }
        /* Identical 4-Track Left-Edge-Aligned Grid for Row 1 (W.O No. | Issued Date | AFE | Duration)
           and Row 2 (Project Name | Contractor | Location | Type) — Generation Form & Manager Edit Mode */
        .st-key-wo_meta_row1_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"],
        .st-key-wo_meta_row2_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"],
        .st-key-mgr_edit_row1_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"],
        .st-key-mgr_edit_row2_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"] {
            display: grid !important;
            grid-template-columns: 1.25fr 1.05fr 0.95fr 0.75fr !important;
            column-gap: 28px !important;
            row-gap: 6px !important;
            align-items: end !important;
            width: 100% !important;
        }
        .st-key-wo_meta_row1_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
        .st-key-wo_meta_row2_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
        .st-key-mgr_edit_row1_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
        .st-key-mgr_edit_row2_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
            width: auto !important;
            flex: none !important;
            min-width: 0 !important;
        }
        .st-key-mgr_edit_row1_wrap .st-key-mgr_wo_seg_input_row_frame [data-testid="stHorizontalBlock"] {
            display: flex !important;
            column-gap: 4px !important;
            gap: 4px !important;
        }
        /* Decoupled Compact Input Widths (anchored to each track's left edge with breathing room) */
        .st-key-wo_meta_row1_wrap .st-key-wo_seg_input_row_frame {
            width: 100% !important;
            max-width: 310px !important;
        }
        .st-key-wo_meta_row1_wrap .st-key-agr_wo_issue_date_input {
            max-width: 195px !important;
        }
        .st-key-wo_meta_row1_wrap .wo-proj-afe-readonly-note.wo-meta-inline-box {
            max-width: 190px !important;
        }
        .st-key-agr_wo_duration_input {
            max-width: 130px !important;
        }
        .st-key-wo_meta_row2_wrap .st-key-agr_wo_project_site_input {
            max-width: 92% !important;
        }
        .st-key-wo_meta_row2_wrap .st-key-agr_wo_contractor_input {
            max-width: 92% !important;
        }
        .st-key-wo_meta_row2_wrap .st-key-agr_wo_location_input {
            max-width: 92% !important;
        }
        .st-key-wo_meta_row2_wrap .st-key-agr_wo_type_input {
            max-width: 195px !important;
        }
        .st-key-wo_meta_row1_wrap .st-key-wo_seg_input_row_frame [data-testid="stHorizontalBlock"] {
            display: flex !important;
            column-gap: 4px !important;
            gap: 4px !important;
        }
        /* Unified Yellow Label Color across Row 1 & Row 2 */
        .st-key-wo_meta_row1_wrap label,
        .st-key-wo_meta_row1_wrap label p,
        .st-key-wo_meta_row1_wrap [data-testid="stWidgetLabel"],
        .st-key-wo_meta_row1_wrap [data-testid="stWidgetLabel"] p,
        .st-key-wo_meta_row1_wrap .wo-seg-field-lbl,
        .st-key-wo_meta_row1_wrap .wo-seg-field-lbl > span:first-child,
        .st-key-wo_meta_row2_wrap label,
        .st-key-wo_meta_row2_wrap label p,
        .st-key-wo_meta_row2_wrap [data-testid="stWidgetLabel"],
        .st-key-wo_meta_row2_wrap [data-testid="stWidgetLabel"] p {
            color: #fde047 !important;
            font-weight: 800 !important;
        }
        @media (max-width: 960px) {
            .st-key-wo_meta_row1_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"],
            .st-key-wo_meta_row2_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"],
            .st-key-mgr_edit_row1_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"],
            .st-key-mgr_edit_row2_wrap > [data-testid="stVerticalBlock"] > [data-testid="stHorizontalBlock"] {
                grid-template-columns: 1fr 1fr !important;
                column-gap: 16px !important;
            }
        }
        .st-key-agr_wo_type_input [data-baseweb="select"][aria-disabled="true"] > div,
        .st-key-agr_wo_type_input [data-baseweb="select"]:has(input:disabled) > div {
            opacity: 0.65 !important;
            cursor: not-allowed !important;
        }
        .st-key-agr_wo_duration_input input {
            direction: ltr !important;
            text-align: center !important;
            font-weight: 800 !important;
            font-variant-numeric: tabular-nums !important;
            padding: 4px 6px !important;
        }
        .st-key-wo_ai_btn_bar {
            display: flex !important;
            flex-wrap: wrap !important;
            align-items: center !important;
            gap: 8px !important;
            margin-top: 4px !important;
            margin-bottom: 6px !important;
        }
        .st-key-wo_ai_btn_bar button {
            min-height: 36px !important;
            padding: 4px 14px !important;
            font-size: 0.84rem !important;
            font-weight: 800 !important;
        }
        .st-key-wo_submit_btn_bar {
            width: 100% !important;
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            align-items: stretch !important;
            justify-content: flex-start !important;
            gap: 10px !important;
            margin-top: 4px !important;
        }
        .st-key-wo_submit_btn_bar button {
            min-height: 36px !important;
            padding: 4px 18px !important;
            font-weight: 900 !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_wo_generate_submit_btn {
            flex: 1 1 0% !important;
            width: auto !important;
            min-width: 0 !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_wo_generate_submit_btn [data-testid="stButton"],
        .st-key-wo_submit_btn_bar .st-key-agr_wo_generate_submit_btn button {
            width: 100% !important;
            min-height: 60px !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn {
            flex: 0 0 auto !important;
            width: fit-content !important;
            min-width: max-content !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn [data-testid="stButton"] {
            width: fit-content !important;
            min-width: max-content !important;
            background: transparent !important;
            border: none !important;
            padding: 0 !important;
            margin: 0 !important;
            box-shadow: none !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button {
            width: fit-content !important;
            min-width: max-content !important;
            min-height: 60px !important;
            height: 60px !important;
            padding: 0 1.25rem !important;
            border-radius: 14px !important;
            background: #991B1B !important;
            color: #FFFFFF !important;
            border: 2px solid #FCA5A5 !important;
            border-bottom: 6px solid #450a0a !important;
            white-space: nowrap !important;
            box-shadow: 0 9px 22px rgba(153, 27, 27, 0.42), inset 0 2px 0 rgba(255, 255, 255, 0.22) !important;
            transition: transform 0.12s ease, background 0.14s ease, box-shadow 0.14s ease !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button,
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button p,
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button span {
            font-size: 1.49rem !important;
            font-weight: 900 !important;
            letter-spacing: 0.02em !important;
            color: #FFFFFF !important;
            white-space: nowrap !important;
            margin: 0 !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button:hover:not(:disabled) {
            background: #B91C1C !important;
            border-color: #FECACA !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 12px 26px rgba(185, 28, 28, 0.54) !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button:disabled {
            background: rgba(30, 41, 59, 0.72) !important;
            color: #94a3b8 !important;
            border: 1.5px solid rgba(148, 163, 184, 0.35) !important;
            border-bottom: 1.5px solid rgba(148, 163, 184, 0.35) !important;
            box-shadow: none !important;
            opacity: 0.52 !important;
            cursor: not-allowed !important;
        }
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button:disabled p,
        .st-key-wo_submit_btn_bar .st-key-agr_cancel_create_wo_bottom_btn button:disabled span {
            color: #94a3b8 !important;
        }
        </style>""",
        unsafe_allow_html=True,
    )

    submitted_wo_new = False
    submitted_wo_update = False
    wo_seg_d_raw = ""
    wo_seg_mm_raw = ""
    wo_seg_yyyy_raw = ""
    wo_seg_s_raw = ""
    if _wo_is_open:
        with st.container(key="wo_combined_outer_frame"):
            # ── 5. Work Order Generation Form (with AI Translation & Proofreading Assistant) ──
            with st.container(key="wo_gen_form_hdr_row"):
                _wo_hdr_l, _wo_hdr_c, _wo_hdr_r = st.columns(
                    [0.85, 2.0, 1.35],
                    gap="small",
                    vertical_alignment="center",
                )
                with _wo_hdr_c:
                    st.markdown(
                        '<div class="wo-gen-hdr-title" dir="auto">📝 Work Order Generation Form</div>',
                        unsafe_allow_html=True,
                    )
                with _wo_hdr_r:
                    if st.button(
                        "👁️ Preview the created work orders",
                        key="agr_preview_wo_names_btn",
                        help="Preview the created work orders — عرض أوامر الشغل المنشأة لتجنب التكرار",
                    ):
                        trigger_open_wo_list_preview_action()

            if st.session_state.pop("_agr_scroll_to_wo_gen_form", False):
                _scroll_nonce = time.time_ns()
                render_html_iframe(
                    f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- scroll-wo-gen:{_scroll_nonce} --><script>
                    (function() {{
                      try {{
                        var pWin = window.parent || window;
                        var pDoc = (pWin && pWin.document) ? pWin.document : document;
                        function scrollFormToTop() {{
                          var el = pDoc.querySelector('.st-key-wo_combined_outer_frame')
                            || pDoc.querySelector('.st-key-wo_gen_form_hdr_row')
                            || pDoc.querySelector('.wo-gen-hdr-title');
                          if (!el) return;
                          var headerEl = pDoc.querySelector('header[data-testid="stHeader"]');
                          var headerH = (headerEl && headerEl.getBoundingClientRect) ? headerEl.getBoundingClientRect().height : 0;
                          var scroller = pDoc.querySelector('section[data-testid="stMain"]')
                            || pDoc.querySelector('[data-testid="stAppViewContainer"]')
                            || pDoc.scrollingElement
                            || pDoc.documentElement;
                          if (scroller && scroller.scrollHeight > scroller.clientHeight + 5) {{
                            var sRect = scroller.getBoundingClientRect();
                            var eRect = el.getBoundingClientRect();
                            var topOffset = (headerH > 0 && sRect.top < headerH) ? (headerH + 14) : 14;
                            var targetTop = scroller.scrollTop + (eRect.top - sRect.top) - topOffset;
                            scroller.scrollTo({{ top: Math.max(0, targetTop), behavior: 'smooth' }});
                          }} else {{
                            el.scrollIntoView({{ behavior: 'smooth', block: 'start' }});
                          }}
                        }}
                        setTimeout(scrollFormToTop, 80);
                        setTimeout(scrollFormToTop, 280);
                        setTimeout(scrollFormToTop, 600);
                      }} catch (e) {{}}
                    }})();
                    </script></body></html>""",
                    height=1,
                    hidden=True,
                )

            with st.container(border=True, key="wo_gen_inner_form_box"):
                _editing_wo_id = str(st.session_state.get("agr_wo_editing_id") or "").strip()
                _editing_wo_no = str(st.session_state.get("agr_wo_editing_number") or "").strip()
                _is_edit_mode_active = bool(st.session_state.get("wo_edit_mode", False)) and bool(_editing_wo_id)
                if _is_edit_mode_active:
                    eb_c1, eb_c2 = st.columns([3.4, 1.2], vertical_alignment="center")
                    with eb_c1:
                        st.markdown(
                            f"""<div dir="auto" style="padding:8px 12px; border-radius:8px;
                                background:rgba(245,158,11,0.16); border:1.5px solid rgba(251,191,36,0.65);
                                color:#fef3c7; font-size:0.9rem; font-weight:800;">
                                ✏️ Editing Saved Work Order: <span style="color:#fbbf24;">{html.escape(_editing_wo_no or _editing_wo_id)}</span>
                                — Modify items/details below, then click <em>Update Saved Work Order</em> or <em>إلغاء</em>.
                            </div>""",
                            unsafe_allow_html=True,
                        )
                    with eb_c2:
                        if st.button("✖️ إلغاء", key="agr_wo_cancel_edit_btn", **_BTN_STRETCH_KWARGS):
                            st.session_state["_agr_pending_wo_cancel_edit"] = True
                            st.rerun()

                _seg_ver = int(st.session_state.get("wo_seg_version", 0))
                _seg_k_d = f"wo_seg_d_v{_seg_ver}"
                _seg_k_mm = f"wo_seg_mm_v{_seg_ver}"
                _seg_k_yyyy = f"wo_seg_yyyy_v{_seg_ver}"
                _seg_k_s = f"wo_seg_s_v{_seg_ver}"

                def _on_stage1_wo_seg_change(
                    kd: str,
                    kmm: str,
                    kyyyy: str,
                    ks: str,
                ) -> None:
                    _ar_tr = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
                    for _sk in (kd, kmm, kyyyy, ks):
                        _raw_sk = str(st.session_state.get(_sk) or "")
                        _clean_sk = re.sub(r"[^0-9]", "", _raw_sk.translate(_ar_tr))
                        if _clean_sk != _raw_sk:
                            st.session_state[_sk] = _clean_sk
                    _d_v = str(st.session_state.get(kd) or "").strip()
                    _mm_v = str(st.session_state.get(kmm) or "").strip()
                    _yyyy_v = str(st.session_state.get(kyyyy) or "").strip()
                    _s_v = str(st.session_state.get(ks) or "").strip()
                    if not (_d_v and _mm_v and _yyyy_v and _s_v):
                        return
                    _parsed_s, _seg_errs = validate_wo_segment_inputs(_d_v, _mm_v, _yyyy_v, _s_v)
                    if _parsed_s is None:
                        st.session_state["_agr_live_wo_rule03_modal"] = {
                            "title": "⚠️ تنبيه — رقم أمر الشغل غير صالح (D-MM-YYYY-S)",
                            "messages": _seg_errs,
                            "focus_key": kd,
                        }
                        return
                    _canon = format_wo_number_canonical(*_parsed_s)
                    st.session_state["agr_wo_number_input"] = _canon
                    _cur_ed_id = str(st.session_state.get("agr_wo_editing_id") or "").strip()
                    _dup_f, _dup_s = check_wo_number_uniqueness(
                        _canon,
                        _parsed_s[3],
                        get_wo_history(),
                        exclude_wo_id=_cur_ed_id,
                    )
                    if _dup_f:
                        st.session_state["_agr_live_wo_rule03_modal"] = {
                            "title": "⚠️ تنبيه — يوجد تكرار في رقم الـ W.O",
                            "messages": [
                                f"يوجد تكرار في رقم الـ W.O — الرقم مستخدم بالفعل في أمر الشغل '{_dup_f}'، يرجى تعديله بصورة صحيحة."
                            ],
                            "focus_key": kd,
                        }
                    elif _dup_s:
                        st.session_state["_agr_live_wo_rule03_modal"] = {
                            "title": "⚠️ تنبيه — يوجد تكرار في رقم الـ W.O",
                            "messages": [
                                f"يوجد تكرار في رقم الـ W.O — الرقم مستخدم بالفعل في أمر الشغل '{_dup_s}'، يرجى تعديله بصورة صحيحة."
                            ],
                            "focus_key": ks,
                        }

                with st.container(key="wo_meta_compact_card"):
                    # ── Pre-compute Project Name / AFE / Contractor state safely before rendering widgets ──
                    saved_projects = get_projects_list()
                    proj_options: List[str] = [_PROJECT_NONE_OPTION] + saved_projects
                    cur_proj_state = str(st.session_state.get("agr_wo_project_site_input") or "").strip()
                    if not cur_proj_state:
                        st.session_state["agr_wo_project_site_input"] = _PROJECT_NONE_OPTION
                        cur_proj_state = _PROJECT_NONE_OPTION
                    elif cur_proj_state != _PROJECT_NONE_OPTION and cur_proj_state not in proj_options:
                        proj_options.append(cur_proj_state)

                    project_site = "" if cur_proj_state == _PROJECT_NONE_OPTION else cur_proj_state
                    _sel_proj_afe = get_project_afe(project_site) if project_site else None
                    _afe_is_set = _sel_proj_afe is not None
                    _afe_val_only = format_afe_value(_sel_proj_afe) if _afe_is_set else "غير محدد"
                    _afe_bg = (
                        "linear-gradient(135deg, rgba(120, 53, 15, 0.42) 0%, rgba(15, 23, 42, 0.86) 100%)"
                        if _afe_is_set
                        else "rgba(15, 23, 42, 0.72)"
                    )
                    _afe_border = "1.5px solid rgba(251, 191, 36, 0.62)" if _afe_is_set else "1.5px solid rgba(148, 163, 184, 0.40)"
                    _afe_color = "#fde68a" if _afe_is_set else "#cbd5e1"

                    _sel_proj_contractor = get_project_contractor(project_site) if project_site else ""
                    st.session_state["agr_wo_contractor_input"] = _sel_proj_contractor
                    _wo_c_dir = _detect_text_dir(_sel_proj_contractor) if _sel_proj_contractor else "ltr"
                    _wo_c_align = "right" if _wo_c_dir == "rtl" else "left"
                    st.markdown(
                        f"""<style>
                        .st-key-agr_wo_contractor_input input:disabled {{
                            direction: {_wo_c_dir} !important;
                            text-align: {_wo_c_align} !important;
                            unicode-bidi: isolate !important;
                            color: #f8fafc !important;
                            -webkit-text-fill-color: #f8fafc !important;
                            font-weight: 700 !important;
                            opacity: 0.92 !important;
                            cursor: not-allowed !important;
                        }}
                        .st-key-agr_wo_contractor_input [data-baseweb="base-input"] {{
                            background: rgba(15, 23, 42, 0.72) !important;
                            border: 1.5px solid rgba(148, 163, 184, 0.45) !important;
                            cursor: not-allowed !important;
                        }}
                        </style>""",
                        unsafe_allow_html=True,
                    )

                    # ── Row 1 (Metadata & Timing Row): Identical 4-track left-edge grid with Row 2 ──
                    with st.container(key="wo_meta_row1_wrap"):
                        m_wo_col, m_dt_col, m_afe_col, m_dur_col = st.columns(
                            [1.25, 1.05, 0.95, 0.75],
                            gap="medium",
                            vertical_alignment="bottom",
                        )
                        with m_wo_col:
                            wo_hdr_inline_ph = st.empty()
                            with st.container(key="wo_seg_input_row_frame"):
                                sc_d, sc_sep1, sc_mm, sc_sep2, sc_yyyy, sc_sep3, sc_s = st.columns(
                                    [0.78, 0.14, 0.78, 0.14, 1.12, 0.14, 0.96],
                                    gap="small",
                                    vertical_alignment="center",
                                )
                                with sc_d:
                                    wo_seg_d_raw = st.text_input(
                                        "D",
                                        key=_seg_k_d,
                                        label_visibility="collapsed",
                                        placeholder="D",
                                        help="سيريال الشهر (D) — رقم صحيح موجب ≥ 1",
                                        on_change=_on_stage1_wo_seg_change,
                                        args=(_seg_k_d, _seg_k_mm, _seg_k_yyyy, _seg_k_s),
                                    )
                                with sc_sep1:
                                    st.markdown('<div class="wo-seg-dash" aria-hidden="true">-</div>', unsafe_allow_html=True)
                                with sc_mm:
                                    wo_seg_mm_raw = st.text_input(
                                        "MM",
                                        key=_seg_k_mm,
                                        max_chars=2,
                                        label_visibility="collapsed",
                                        placeholder="MM",
                                        help="الشهر (MM) — رقم من 01 إلى 12",
                                        on_change=_on_stage1_wo_seg_change,
                                        args=(_seg_k_d, _seg_k_mm, _seg_k_yyyy, _seg_k_s),
                                    )
                                with sc_sep2:
                                    st.markdown('<div class="wo-seg-dash" aria-hidden="true">-</div>', unsafe_allow_html=True)
                                with sc_yyyy:
                                    wo_seg_yyyy_raw = st.text_input(
                                        "YYYY",
                                        key=_seg_k_yyyy,
                                        max_chars=4,
                                        label_visibility="collapsed",
                                        placeholder="YYYY",
                                        help="السنة (YYYY) — 4 أرقام (مثال: 2026)",
                                        on_change=_on_stage1_wo_seg_change,
                                        args=(_seg_k_d, _seg_k_mm, _seg_k_yyyy, _seg_k_s),
                                    )
                                with sc_sep3:
                                    st.markdown('<div class="wo-seg-dash" aria-hidden="true">-</div>', unsafe_allow_html=True)
                                with sc_s:
                                    wo_seg_s_raw = st.text_input(
                                        "S",
                                        key=_seg_k_s,
                                        label_visibility="collapsed",
                                        placeholder="S",
                                        help="السيريال العام (S) — رقم تسلسلي عام غير محدود ولا يتكرر",
                                        on_change=_on_stage1_wo_seg_change,
                                        args=(_seg_k_d, _seg_k_mm, _seg_k_yyyy, _seg_k_s),
                                    )

                            _live_segs, _live_seg_errs = validate_wo_segment_inputs(
                                wo_seg_d_raw,
                                wo_seg_mm_raw,
                                wo_seg_yyyy_raw,
                                wo_seg_s_raw,
                            )
                            _live_dup_f = None
                            _live_dup_s = None
                            if _live_segs is not None:
                                wo_number = format_wo_number_canonical(*_live_segs)
                                st.session_state["agr_wo_number_input"] = wo_number
                                _live_dup_f, _live_dup_s = check_wo_number_uniqueness(
                                    wo_number,
                                    _live_segs[3],
                                    history,
                                    exclude_wo_id=_editing_wo_id,
                                )
                                if _live_dup_f or _live_dup_s:
                                    _inline_val_html = (
                                        f'<span dir="ltr" style="color:#fca5a5; font-weight:900; font-variant-numeric:tabular-nums;">{html.escape(wo_number)}</span>'
                                        f' <span style="color:#fca5a5; font-size:1.014rem; font-weight:800;">• ⚠️ يوجد تكرار في رقم الـ W.O</span>'
                                    )
                                else:
                                    _inline_val_html = (
                                        f'<span dir="ltr" style="color:#ffffff; font-weight:900; font-variant-numeric:tabular-nums;">{html.escape(wo_number)}</span>'
                                        f' <span style="color:#4ade80; font-size:1.014rem; font-weight:800;">• مكتمل</span>'
                                    )
                            else:
                                wo_number = ""
                                _raw_prev = f"{wo_seg_d_raw.strip() or '?'}-{wo_seg_mm_raw.strip() or '??'}-{wo_seg_yyyy_raw.strip() or '????'}-{wo_seg_s_raw.strip() or '?'}"
                                st.session_state["agr_wo_number_input"] = _raw_prev
                                _inline_val_html = (
                                    f'<span dir="ltr" style="color:#fde68a; font-weight:900; font-variant-numeric:tabular-nums;">{html.escape(_raw_prev)}</span>'
                                    f' <span style="color:#fbbf24; font-size:1.014rem; font-weight:800;">• غير مكتمل</span>'
                                )

                            wo_hdr_inline_ph.markdown(
                                f'<div class="wo-seg-field-lbl" dir="auto" '
                                f'style="display:flex; align-items:baseline; flex-wrap:wrap; gap:6px; white-space:nowrap;">'
                                f'<span>🔢 W.O No.:</span>'
                                f'{_inline_val_html}'
                                f'</div>',
                                unsafe_allow_html=True,
                            )

                            _wo_dup_lock_key = _seg_k_s if _live_dup_s else (_seg_k_d if _live_dup_f else "")
                            _focus_req = str(st.session_state.get("_agr_focus_wo_seg") or "")
                            _focus_stage1_key = _seg_k_d if _focus_req == "stage1" else ""
                            if _focus_stage1_key:
                                st.session_state.pop("_agr_focus_wo_seg", None)
                            _bind_wo_seg_numeric_guard(
                                [_seg_k_d, _seg_k_mm, _seg_k_yyyy, _seg_k_s],
                                focus_key=_focus_stage1_key,
                                dup_lock_key=_wo_dup_lock_key,
                                dup_frame_key="wo_seg_input_row_frame",
                            )

                            # ── Non-Blocking Advisory Notice: Compare W.O Month/Year against active OS clock ──
                            if not _is_edit_mode_active and not (_live_dup_f or _live_dup_s):
                                _today_os = datetime.date.today()
                                _sys_mm = _today_os.month
                                _sys_yyyy = _today_os.year
                                _mm_str_chk = str(wo_seg_mm_raw or "").strip()
                                _yyyy_str_chk = str(wo_seg_yyyy_raw or "").strip()
                                _ent_mm = (
                                    int(_mm_str_chk)
                                    if (_mm_str_chk.isascii() and _mm_str_chk.isdigit() and 1 <= int(_mm_str_chk) <= 12)
                                    else None
                                )
                                _ent_yyyy = (
                                    int(_yyyy_str_chk)
                                    if (_yyyy_str_chk.isascii() and _yyyy_str_chk.isdigit() and len(_yyyy_str_chk) == 4)
                                    else None
                                )
                                _adv_msgs: List[str] = []
                                if _ent_mm is not None and _ent_mm != _sys_mm:
                                    _adv_msgs.append(
                                        f"الشهر المدخل في رقم أمر الشغل ({_ent_mm:02d}) يختلف عن الشهر الحالي في توقيت النظام ({_sys_mm:02d})."
                                    )
                                if _ent_yyyy is not None and _ent_yyyy != _sys_yyyy:
                                    _adv_msgs.append(
                                        f"السنة المدخلة في رقم أمر الشغل ({_ent_yyyy:04d}) تختلف عن السنة الحالية في توقيت النظام ({_sys_yyyy:04d})."
                                    )
                                if _adv_msgs:
                                    _adv_sig = f"{_ent_mm if (_ent_mm != _sys_mm) else ''}|{_ent_yyyy if (_ent_yyyy != _sys_yyyy) else ''}|{_sys_mm}|{_sys_yyyy}"
                                    if st.session_state.get("_agr_wo_date_adv_acked") != _adv_sig:
                                        st.session_state["_agr_wo_date_adv_acked"] = _adv_sig
                                        st.session_state["_agr_wo_date_adv_pending"] = _adv_msgs
                                elif _ent_mm == _sys_mm and _ent_yyyy == _sys_yyyy:
                                    st.session_state.pop("_agr_wo_date_adv_acked", None)

                        with m_dt_col:
                            st.session_state.setdefault("agr_wo_issue_date_input", datetime.date.today())
                            issue_date = st.date_input(
                                "📅 Issued Date:",
                                key="agr_wo_issue_date_input",
                            )

                        with m_afe_col:
                            st.markdown(
                                '<div class="wo-seg-field-lbl" dir="auto">💰 AFE:</div>'
                                f'<div class="wo-proj-afe-readonly-note wo-meta-inline-box" dir="auto" '
                                f'title="{html.escape(_afe_val_only)}" '
                                f'style="background:{_afe_bg}; border:{_afe_border}; color:{_afe_color}; width:100%;">'
                                f'{html.escape(_afe_val_only)}'
                                f'</div>',
                                unsafe_allow_html=True,
                            )

                        with m_dur_col:
                            exec_duration = st.text_input(
                                "⏱️ Duration:",
                                placeholder="Days",
                                max_chars=5,
                                key="agr_wo_duration_input",
                                help="Execution Duration (Days) — مدة التنفيذ بالأيام (إلزامي، أرقام صحيحة موجبة حتى 5 خانات)",
                            )
                            _bind_wo_seg_numeric_guard(["agr_wo_duration_input"])

                    # ── Pre-validate Type dropdown state safely before rendering widget ──
                    type_options: List[str] = list(_WO_TYPE_OPTIONS)
                    cur_type_state = str(st.session_state.get("agr_wo_type_input") or "").strip()
                    if not project_site:
                        st.session_state["agr_wo_type_input"] = _WO_TYPE_NONE_OPTION
                    elif not cur_type_state:
                        st.session_state["agr_wo_type_input"] = _WO_TYPE_NONE_OPTION
                    elif cur_type_state != _WO_TYPE_NONE_OPTION and cur_type_state not in type_options:
                        type_options.append(cur_type_state)

                    # ── Row 2 (Entity & Type Row): Identical 4-track left-edge grid with Row 1 ──
                    with st.container(key="wo_meta_row2_wrap"):
                        m_proj_col, m_cont_col, m_loc_col, m_type_col = st.columns(
                            [1.25, 1.05, 0.95, 0.75],
                            gap="medium",
                            vertical_alignment="bottom",
                        )
                        with m_proj_col:
                            project_site_sel = st.selectbox(
                                "🏗️ Project Name:",
                                options=proj_options,
                                key="agr_wo_project_site_input",
                            )
                            project_site = "" if project_site_sel == _PROJECT_NONE_OPTION else project_site_sel
                        with m_cont_col:
                            contractor_name = st.text_input(
                                "🏢 Contractor:",
                                placeholder="Auto-filled...",
                                key="agr_wo_contractor_input",
                                disabled=True,
                            )
                        with m_loc_col:
                            work_location = st.text_input(
                                "📍 Location:",
                                placeholder="Location...",
                                key="agr_wo_location_input",
                                help="Location — عند الكتابة بالإنجليزية تتم المحاذاة يساراً وبالعربية يميناً",
                            )
                        with m_type_col:
                            work_type_sel = st.selectbox(
                                "🏷️ Type:",
                                options=type_options,
                                key="agr_wo_type_input",
                                disabled=(not bool(project_site)),
                                help=(
                                    "يرجى اختيار اسم المشروع (Project Name) أولاً لتفعيل قائمة Type"
                                    if not project_site
                                    else "Type — Civil / Mechanical / Electrical"
                                ),
                            )
                            work_type = (
                                ""
                                if (not project_site or work_type_sel == _WO_TYPE_NONE_OPTION)
                                else str(work_type_sel or "").strip()
                            )

                    _bind_text_input_auto_bidi(work_location, widget_key="agr_wo_location_input")

                    with st.container(key="wo_desc_row_wrap"):
                        wd_text_col, wd_btns_col = st.columns(
                            [4.6, 1.0],
                            gap="small",
                            vertical_alignment="top",
                        )
                        with wd_text_col:
                            work_description = st.text_area(
                                "📋 Work Description / Scope of Work:",
                                height=68,
                                placeholder="Write scope of work in Arabic or English...",
                                key="agr_wo_work_desc",
                            )
                            _bind_work_desc_auto_bidi(work_description, widget_key="agr_wo_work_desc")
                        with wd_btns_col:
                            with st.container(key="wo_ai_btn_row"):
                                _ai_t_col, _ai_c_col = st.columns(
                                    [1, 1],
                                    gap="small",
                                    vertical_alignment="top",
                                )
                                with _ai_t_col:
                                    btn_translate_en = st.button(
                                        "Translate",
                                        key="agr_wo_ai_translate_btn",
                                        help="Translate Arabic description to English (3 proposals) — Arabic → English only.",
                                        **_BTN_STRETCH_KWARGS,
                                    )
                                with _ai_c_col:
                                    btn_correct_refine = st.button(
                                        "Correct",
                                        key="agr_wo_ai_refine_btn",
                                        help="Correct and refine description (3 proposals in the same language: Arabic or English).",
                                        **_BTN_STRETCH_KWARGS,
                                    )

                if btn_translate_en or btn_correct_refine:
                    ai_mode = "translate" if btn_translate_en else "refine"
                    _wd_src_text = str(work_description or "").strip()
                    _wd_has_arabic = bool(re.search(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]", _wd_src_text))
                    if ai_mode == "translate" and not _wd_has_arabic:
                        # Translate (T) only translates Arabic -> English; do nothing for English/non-Arabic text
                        pass
                    else:
                        st.session_state["agr_wo_ai_applied_notice"] = ""
                        st.session_state["agr_wo_ai_error"] = ""
                        st.session_state["agr_wo_ai_proposals"] = []
                        st.session_state["cp_ai_modal_open"] = False
                        spinner_msg = (
                            "🌐 Translating Work Description into 3 English engineering proposals..."
                            if ai_mode == "translate"
                            else "✨ Proofreading & refining Work Description into 3 proposals..."
                        )
                        with st.spinner(spinner_msg):
                            proposals_res, err_res = call_wo_ai_assistant(
                                text=_wd_src_text,
                                mode=ai_mode,
                                model_name=st.session_state.get("agr_wo_gemini_model", GEMINI_WO_MODELS[0]),
                            )
                        st.session_state["agr_wo_ai_proposals"] = proposals_res or []
                        st.session_state["agr_wo_ai_mode"] = ai_mode
                        st.session_state["agr_wo_ai_error"] = str(err_res or "")
                        st.session_state["wo_ai_modal_open"] = True

                if st.session_state.get("agr_wo_ai_applied_notice"):
                    st.success(st.session_state["agr_wo_ai_applied_notice"])

                if st.session_state.get("wo_ai_modal_open", False) and not _dialog_opened_this_run:
                    _show_wo_ai_dialog()
                    _dialog_opened_this_run = True

                # ── 4c. Styled Panel 3: Unified Work Order Items (Stage 1 — Pre-Creation Draft Only) ──
                with st.container(key="wo_items_unified_panel"):
                    _woi_hdr_title_col, _woi_hdr_agr_col, _woi_hdr_cp_col = st.columns(
                        [2.55, 1.22, 1.23],
                        gap="small",
                        vertical_alignment="center",
                    )
                    with _woi_hdr_title_col:
                        st.markdown(
                            """<div dir="ltr" style="font-size:1.05rem; font-weight:900; color:#e0f2fe;
                                letter-spacing:0.01em; padding:4px 6px; line-height:1.3;">
                                📦 Work Order Items (Unified: Agreement + Cost Plus)
                            </div>""",
                            unsafe_allow_html=True,
                        )
                    with _woi_hdr_agr_col:
                        if st.button(
                            "📋 Add Agreement Items",
                            key="wo_pkg_add_agr_items_btn",
                            help="فتح نافذة Pop-up Agreement items لاختيار وإضافة بنود الاتفاقية مباشرة إلى جدول Work Order Items",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            st.session_state["show_cost_plus_modal"] = False
                            st.session_state["agr_popup_target_mode"] = "create"
                            st.session_state["show_agr_excel_preview"] = True
                            st.session_state["agr_popup_select_mode"] = True
                            st.rerun()
                    with _woi_hdr_cp_col:
                        if st.button(
                            "💵 Add Cost Plus Items",
                            key="wo_pkg_add_cp_items_btn",
                            help="فتح نافذة Pop-up Cost Plus Items لإدخال وإضافة بنود Cost Plus مباشرة إلى جدول Work Order Items",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            st.session_state["show_agr_excel_preview"] = False
                            st.session_state["agr_popup_select_mode"] = False
                            st.session_state["cp_popup_target_mode"] = "create"
                            st.session_state["_cp_dlg_open_snapshot"] = copy.deepcopy(
                                list(st.session_state.get("agr_cost_plus_items") or [])
                            )
                            st.session_state["cp_popup_confirm_close"] = False
                            st.session_state["show_cost_plus_modal"] = True
                            st.session_state["_cp_dlg_force_rehydrate"] = True
                            st.rerun()

                    committed_wo_rows = _build_wo_items_records(cart, cp_items_live)
                    _sync_wo_items_state(committed_wo_rows)
                    _is_stage1_create = (
                        str(st.session_state.get("wo_lifecycle_mode", "create")) == "create"
                        and not bool(st.session_state.get("wo_edit_mode", False))
                    )
                    editor_ver = int(st.session_state.get("wo_items_editor_ver", 0))
                    draft_rows_live: List[Dict[str, Any]] = st.session_state.get("wo_items_draft") or []
                    draft_qty_map = (
                        {
                            str(r.get("_row_id", "")): round(clean_float(r.get("Quantity", 0.0), 0.0), 2)
                            for r in draft_rows_live
                            if isinstance(r, dict) and r.get("_row_id")
                        }
                        if _is_stage1_create
                        else {}
                    )
                    woi_html = _build_work_order_items_table_html(
                        cart,
                        cp_items_live,
                        draft_qty_map=draft_qty_map,
                        editor_ver=editor_ver,
                        allow_qty_edit=_is_stage1_create,
                    )
                    woi_est_height = 175 if unified_wo_count == 0 else min(560, 195 + unified_wo_count * 42)
                    render_html_iframe(woi_html, height=woi_est_height, scrolling=False)

                submitted_wo_new = False
                submitted_wo_update = False
                with st.container(horizontal=True, vertical_alignment="center", key="wo_submit_btn_bar"):
                    if _is_edit_mode_active:
                        submitted_wo_update = st.button(
                            "💾 Update Saved Work Order",
                            type="primary",
                            key="agr_wo_update_submit_btn",
                            disabled=bool(_wo_dup_lock_key),
                        )
                        if st.button(
                            "إلغاء",
                            key="agr_wo_cancel_edit_bottom_btn",
                            help="إلغاء التعديلات والعودة مباشرة إلى Work Orders Manager",
                        ):
                            st.session_state["_agr_pending_wo_cancel_edit"] = True
                            st.rerun()
                    else:
                        submitted_wo_new = st.button(
                            "Generate & Review Work Order",
                            type="primary",
                            key="agr_wo_generate_submit_btn",
                            disabled=bool(_wo_dup_lock_key),
                            **_BTN_STRETCH_KWARGS,
                        )
                        if st.button(
                            "Cancel Creation Work Order",
                            key="agr_cancel_create_wo_bottom_btn",
                            disabled=(not is_creating_wo or is_editing_wo),
                            help=(
                                "إلغاء أمر الشغل الجاري العمل عليه ومسح الشاشة والعودة للشاشة الرئيسية"
                                if is_creating_wo
                                else "لا يوجد أمر شغل مفتوح حالياً لإلغائه"
                            ),
                        ):
                            trigger_cancel_wo_creation_action()

    wo_success_msg = st.session_state.pop("agr_wo_success_msg", "")
    if wo_success_msg:
        st.success(wo_success_msg)
    _wo_ok_toast = st.session_state.pop("agr_wo_success_toast", None)
    if isinstance(_wo_ok_toast, dict):
        _render_wo_save_success_toast(
            wo_number=str(_wo_ok_toast.get("wo_number", "")),
            project_site=str(_wo_ok_toast.get("project_site", "")),
            contractor=str(_wo_ok_toast.get("contractor", "")),
            items_count=int(_wo_ok_toast.get("items_count", 0)),
            grand_total=float(_wo_ok_toast.get("grand_total", 0.0)),
            is_update=bool(_wo_ok_toast.get("is_update", False)),
        )

    if submitted_wo_new or submitted_wo_update:
        selected_agr_pairs = [
            (rk_k, v)
            for rk_k, v in st.session_state["agr_cart"].items()
            if isinstance(v, dict) and round(clean_float(v.get("qty", 0.0)), 2) > 0.0
        ]
        selected_cp_list = _get_active_cost_plus_items(st.session_state.get("agr_cost_plus_items"))
        issue_date_clean = str(issue_date).strip() if issue_date is not None else ""
        exec_duration_clean = str(
            st.session_state.get("agr_wo_duration_input", exec_duration) or ""
        ).strip()
        is_duration_valid = bool(
            exec_duration_clean
            and exec_duration_clean.isascii()
            and exec_duration_clean.isdigit()
            and int(exec_duration_clean) > 0
        )
        project_site_clean = str(project_site or "").strip()
        contractor_clean = str(contractor_name or "").strip()
        work_location_clean = str(
            st.session_state.get("agr_wo_location_input", work_location) or ""
        ).strip()
        work_type_clean = str(work_type or "").strip()
        work_desc_clean = str(work_description or "").strip()
        is_updating = bool(submitted_wo_update and _editing_wo_id)
        excl_wo_id = _editing_wo_id if is_updating else ""

        sub_segs, seg_errors = validate_wo_segment_inputs(
            wo_seg_d_raw,
            wo_seg_mm_raw,
            wo_seg_yyyy_raw,
            wo_seg_s_raw,
        )
        wo_no_clean = format_wo_number_canonical(*sub_segs) if sub_segs is not None else ""

        missing_fields: List[str] = []
        if seg_errors:
            missing_fields.extend(seg_errors)
        if not issue_date_clean:
            missing_fields.append("Issue Date (تاريخ الإصدار)")
        if not exec_duration_clean:
            missing_fields.append("Duration (مدة التنفيذ بالأيام)")
        elif not is_duration_valid:
            missing_fields.append("Duration (مدة التنفيذ بالأيام — يجب إدخال رقم صحيح أكبر من الصفر)")
        if not project_site_clean:
            missing_fields.append("Project Name (اسم المشروع)")
        if not contractor_clean:
            missing_fields.append("Contractor (اسم المقاول)")
        if not work_location_clean:
            missing_fields.append("Location (الموقع)")
        if project_site_clean and not work_type_clean:
            missing_fields.append("Type (نوع أمر الشغل)")
        if not work_desc_clean:
            missing_fields.append("Work Description / Scope of Work (وصف الأعمال / نطاق العمل)")
        if not selected_agr_pairs and not selected_cp_list:
            missing_fields.append("Work Order Items (بنود أمر العمل — يجب إضافة بند واحد على الأقل)")

        dup_full_wo: Optional[str] = None
        dup_s_holder: Optional[str] = None
        if sub_segs is not None:
            dup_full_wo, dup_s_holder = check_wo_number_uniqueness(
                wo_no_clean,
                sub_segs[3],
                history,
                exclude_wo_id=excl_wo_id,
            )

        if missing_fields:
            play_warning_sound(force=True)
            _render_wo_validation_error_modal(
                missing_fields=missing_fields,
                duplicate_wo=dup_full_wo or "",
            )
        elif dup_full_wo:
            play_warning_sound(force=True)
            _render_wo_rule03_alert_modal(
                title="⚠️ تنبيه — يوجد تكرار في رقم الـ W.O",
                messages=[
                    f"يوجد تكرار في رقم الـ W.O — الرقم مستخدم بالفعل في أمر الشغل '{dup_full_wo}'، يرجى تعديله بصورة صحيحة."
                ],
                focus_key=f"wo_seg_d_v{int(st.session_state.get('wo_seg_version', 0))}",
            )
        elif dup_s_holder:
            play_warning_sound(force=True)
            _render_wo_rule03_alert_modal(
                title="⚠️ تنبيه — يوجد تكرار في رقم الـ W.O",
                messages=[
                    f"يوجد تكرار في رقم الـ W.O — الرقم مستخدم بالفعل في أمر الشغل '{dup_s_holder}'، يرجى تعديله بصورة صحيحة."
                ],
                focus_key=f"wo_seg_s_v{int(st.session_state.get('wo_seg_version', 0))}",
            )
        else:
            summary_rows = []
            agr_total_sum = 0.0
            cp_total_sum = 0.0
            for rk_k, it in selected_agr_pairs:
                q_v = round(clean_float(it["qty"]), 2)
                p_v = round(clean_float(it["Unit_Price"]), 2)
                t_v = round(q_v * p_v, 2)
                agr_total_sum += t_v
                summary_rows.append({
                    "Source": "Agreement",
                    "Item_Code": it["Item_Code"],
                    "Description": it["Description"],
                    "Unit": it["Unit"],
                    "Rate_Type": clean_cell_str(it.get("selected_price_col", "")) or "—",
                    "W.O Qty": q_v,
                    "Unit_Price": p_v,
                    "Total_Price": t_v,
                    "row_key": str(rk_k),
                })

            for cp in selected_cp_list:
                cp_i = int(cp.get("index") or 0)
                q_v = round(clean_float(cp.get("Quantity", 0.0)), 2)
                p_v = round(clean_float(cp.get("Unit_Cost", 0.0)), 2)
                t_v = round(q_v * p_v, 2)
                cp_total_sum += t_v
                summary_rows.append({
                    "Source": "Cost Plus",
                    "Item_Code": f"CP-{cp_i}" if cp_i > 0 else "Cost Plus",
                    "Description": clean_cell_str(cp.get("Description", "")) or f"Cost Plus Item #{cp_i}",
                    "Unit": clean_cell_str(cp.get("Unit", "")) or "—",
                    "Rate_Type": "Cost Plus",
                    "W.O Qty": q_v,
                    "Unit_Price": p_v,
                    "Total_Price": t_v,
                })

            grand_total = round(agr_total_sum + cp_total_sum, 2)
            now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            prev_created = now_ts
            prev_actual_wo_val = None
            if is_updating:
                for _h in history:
                    if str(_h.get("id", "")) == _editing_wo_id:
                        prev_created = str(_h.get("created_at") or now_ts)
                        prev_actual_wo_val = parse_actual_wo_value(_h.get("actual_work_order_value"))
                        break

            wo_meta_raw = {
                "schema_version": WO_SCHEMA_VERSION,
                "id": _editing_wo_id if is_updating else "",
                "wo_number": wo_no_clean,
                "issue_date": str(issue_date),
                "project_site": str(project_site or "").strip(),
                "contractor": str(contractor_name or "").strip(),
                "location": work_location_clean,
                "type": str(work_type or "").strip(),
                "duration": exec_duration_clean,
                "work_description": str(work_description or "").strip(),
                "notes": str(st.session_state.get("agr_wo_notes_input") or "").strip(),
                "items_count": len(summary_rows),
                "agreement_total": round(agr_total_sum, 2),
                "cost_plus_total": round(cp_total_sum, 2),
                "grand_total": grand_total,
                "actual_work_order_value": prev_actual_wo_val if is_updating else None,
                "created_at": prev_created,
                "updated_at": now_ts,
                "items": summary_rows,
            }
            wo_meta = migrate_wo_record(wo_meta_raw) or wo_meta_raw

            is_bd, latest_ym, latest_wo_no = check_wo_backdated(
                sub_segs[1],
                sub_segs[2],
                history,
                exclude_wo_id=excl_wo_id,
            )
            if is_bd and latest_ym is not None:
                st.session_state["wo_backdated_pending"] = True
                st.session_state["play_wo_backdated_beep"] = True
                st.session_state["wo_backdated_payload"] = {
                    "mode": "stage1",
                    "wo_meta": wo_meta,
                    "is_updating": is_updating,
                    "editing_wo_id": _editing_wo_id,
                    "entered_wo_no": wo_no_clean,
                    "entered_mm": sub_segs[1],
                    "entered_yyyy": sub_segs[2],
                    "latest_mm": latest_ym[0],
                    "latest_yyyy": latest_ym[1],
                    "latest_wo_no": latest_wo_no,
                }
                st.rerun()

            _commit_stage1_wo_record(
                wo_meta,
                is_updating=is_updating,
                editing_wo_id=_editing_wo_id,
            )
            st.rerun()

    # ── 6. Saved/Backup Work Orders Manager (Local Device Storage & JSON Backup/Import) ──
    st.markdown(
        '<div id="agr-wo-mgr-top-anchor" aria-hidden="true" style="height:0;margin:0;padding:0;line-height:0;"></div>',
        unsafe_allow_html=True,
    )
    _hist_ek = _exp_key("agr_hist_exp")
    _enforce_locked_expander_state(_hist_ek, allow_in_edit=True)
    if is_creating_wo:
        st.session_state["wo_manager_expanded"] = False
        _render_locked_section_bar(
            f"📚 Work Orders Manager ({len(history)})",
            "locked_bar_agr_hist_exp",
        )
    else:
        hist_exp_kwargs: Dict[str, Any] = {
            "expanded": bool(is_editing_wo or st.session_state.get("wo_manager_expanded", False))
        }
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            hist_exp_kwargs["key"] = _hist_ek
            hist_exp_kwargs["on_change"] = _on_locked_expander_change
            hist_exp_kwargs["args"] = (_hist_ek,)
            hist_exp_kwargs["kwargs"] = {"allow_in_edit": True}
        with st.expander(
            f"📚 Work Orders Manager ({len(history)})",
            **hist_exp_kwargs,
        ):
            wo_manager_expanded = bool(st.session_state.get(_hist_ek, False)) if _EXPANDER_SUPPORTS_ON_CHANGE else True
            prev_wo_manager_expanded = bool(st.session_state.get("prev_wo_manager_expanded", False))
            st.session_state["wo_manager_expanded"] = wo_manager_expanded
            if wo_manager_expanded and not prev_wo_manager_expanded:
                st.session_state["_agr_scroll_target"] = "wo_mgr"
            st.session_state["prev_wo_manager_expanded"] = wo_manager_expanded

            if _EXPANDER_SUPPORTS_ON_CHANGE and not wo_manager_expanded:
                st.caption("💡 Click to manage your locally saved Work Orders (Edit, Download Excel, Download PDF, إغلاق, Delete).")
            else:
                # Local Storage Status Pill
                ls_ok = bool(st.session_state.get("agr_wo_ls_available", True))
                ls_color = "#111827" if ls_ok else "#92400E"
                ls_label = (
                    f"💾 Saved locally on this device (Browser Storage) • Schema v{WO_SCHEMA_VERSION} • {len(history)} Work Order(s)"
                    if ls_ok
                    else "⚠️ Browser localStorage is restricted — please use Backup JSON below to save your Work Orders."
                )
                st.markdown(
                    f"""<div dir="auto" style="padding:7px 12px; margin-bottom:10px; border-radius:8px;
                        background:#FFFFFF; border:1px solid #D1D5DB;
                        color:{ls_color}; font-size:0.84rem; font-weight:700;">
                        {ls_label}
                    </div>""",
                    unsafe_allow_html=True,
                )

                mgr_notice = st.session_state.pop("agr_wo_mgr_notice", "")
                if mgr_notice:
                    st.success(mgr_notice)
                mgr_error = st.session_state.pop("agr_wo_mgr_error", "")
                if mgr_error:
                    st.error(mgr_error)

                sel_rec: Optional[Dict[str, Any]] = None
                if not history:
                    st.info("ℹ️ No Work Orders saved on this device yet. Generate a Work Order above or restore a `.json` backup below.")
                else:
                    # ── 6a. Interactive Saved Work Order Selection & Actions ──
                    rev_history = list(reversed(history))

                    wo_labels: List[str] = [_WO_NONE_OPTION]
                    wo_by_label: Dict[str, Dict[str, Any]] = {}
                    for _idx_r, _rec_r in enumerate(rev_history):
                        _wno = str(_rec_r.get("wo_number") or f"WO-{_idx_r + 1}").strip()
                        _site = str(_rec_r.get("project_site") or "—").strip() or "—"
                        _dt = str(_rec_r.get("issue_date") or "—").strip() or "—"
                        _loc = str(_rec_r.get("location") or "—").strip() or "—"
                        _wtype_raw = str(_rec_r.get("type") or _rec_r.get("classification") or "").strip()
                        _wtype = "—" if (not _wtype_raw or _wtype_raw == _WO_TYPE_NONE_OPTION) else _wtype_raw
                        _gt = round(clean_float(_rec_r.get("grand_total", 0.0)), 2)
                        _wdesc_raw = re.sub(r"\s+", " ", str(_rec_r.get("work_description") or "").strip())
                        if _wdesc_raw:
                            _lbl = f"Work Order {_wno}  |  {_site}  |  {_dt}  |  {_loc}  |  {_wtype}  |  {_gt:,.2f} EGP  -  {_wdesc_raw}"
                        else:
                            _lbl = f"Work Order {_wno}  |  {_site}  |  {_dt}  |  {_loc}  |  {_wtype}  |  {_gt:,.2f} EGP"
                        if _lbl in wo_by_label:
                            _lbl = f"{_lbl}  [{_rec_r.get('id', _idx_r)[-4:]}]"
                        wo_labels.append(_lbl)
                        wo_by_label[_lbl] = _rec_r

                    _reselect_id = str(st.session_state.pop("_agr_reselect_wo_id", "") or "").strip()
                    if _reselect_id:
                        for _lbl_k, _rec_v in wo_by_label.items():
                            if str(_rec_v.get("id", "")).strip() == _reselect_id:
                                st.session_state["agr_wo_mgr_select"] = _lbl_k
                                break

                    if (
                        "agr_wo_mgr_select" in st.session_state
                        and st.session_state["agr_wo_mgr_select"] not in wo_labels
                    ):
                        st.session_state["agr_wo_mgr_select"] = _WO_NONE_OPTION

                    selected_lbl = st.selectbox(
                        f"📌 Select a Saved Work Order ({len(rev_history)}):",
                        options=wo_labels,
                        index=0,
                        key="agr_wo_mgr_select",
                        disabled=_wo_any_focus_lock,
                    )
                    sel_rec = wo_by_label.get(selected_lbl) if selected_lbl != _WO_NONE_OPTION else None

                    if sel_rec is None:
                        st.session_state["opened_wo_key"] = None
                        if str(st.session_state.get("wo_lifecycle_mode", "create")) == "manage_edit":
                            _exit_manager_qty_edit_mode()
                    else:
                        sel_id = str(sel_rec.get("id") or "")
                        sel_no = str(sel_rec.get("wo_number") or "WorkOrder")
                        if (
                            str(st.session_state.get("wo_lifecycle_mode", "create")) == "manage_edit"
                            and str(st.session_state.get("manager_edit_wo_id") or "") != sel_id
                        ):
                            _exit_manager_qty_edit_mode()

                        _is_mgr_edit_this_wo = (
                            str(st.session_state.get("wo_lifecycle_mode", "create")) == "manage_edit"
                            and str(st.session_state.get("manager_edit_wo_id") or "") == sel_id
                        )
                        sel_df = pd.DataFrame(sel_rec.get("items", []))
                        sel_df = sel_df[[c for c in _WO_DISPLAY_COLS if c in sel_df.columns]] if not sel_df.empty else pd.DataFrame(columns=_WO_DISPLAY_COLS)

                        # Display selected Work Order details directly below the dropdown
                        sel_issue_dt = str(sel_rec.get("issue_date") or "—").strip() or "—"
                        sel_sub_site = str(sel_rec.get("site") or "").strip()
                        sel_site = str(sel_rec.get("project_site") or "—").strip() or "—"
                        sel_proj_afe_num = get_project_afe(sel_site) if (sel_site and sel_site != "—") else None
                        sel_afe = format_afe_value(sel_proj_afe_num) if sel_proj_afe_num is not None else "—"
                        sel_duration = str(sel_rec.get("duration") or "—").strip() or "—"
                        sel_contractor = str(sel_rec.get("contractor") or "—").strip() or "—"
                        sel_location = str(sel_rec.get("location") or "—").strip() or "—"
                        _sel_type_raw = str(sel_rec.get("type") or sel_rec.get("classification") or "").strip()
                        sel_type = (
                            "—"
                            if (not _sel_type_raw or _sel_type_raw == _WO_TYPE_NONE_OPTION)
                            else _sel_type_raw
                        )
                        sel_gt = round(clean_float(sel_rec.get("grand_total", 0.0)), 2)
                        sel_updated = str(sel_rec.get("updated_at") or sel_rec.get("created_at") or "—")
                        sel_items_cnt = int(sel_rec.get("items_count") or len(sel_df))

                        if not _is_mgr_edit_this_wo:
                            st.markdown("**📋 Selected Work Order Details:**")
                            _site_col_th = "<th>Site</th>" if sel_sub_site else ""
                            _site_col_td = f'<td class="sel-compact" dir="auto">{html.escape(sel_sub_site)}</td>' if sel_sub_site else ""
                            _sel_summary_html = (
                                '<div class="wo-sel-items-table-wrap">'
                                '<table class="wo-sel-items-table wo-sel-details-table">'
                                '<thead><tr>'
                                '<th>W.O No.</th>'
                                '<th>Issued Date</th>'
                                '<th>AFE</th>'
                                '<th>Duration</th>'
                                f'{_site_col_th}'
                                '<th>Project</th>'
                                '<th>Contractor</th>'
                                '<th>Location</th>'
                                '<th>Type</th>'
                                '<th>Items Count</th>'
                                '<th>Grand Total (EGP)</th>'
                                '<th>Updated At</th>'
                                '</tr></thead>'
                                '<tbody><tr>'
                                f'<td class="sel-compact" dir="auto"><strong>{html.escape(sel_no)}</strong></td>'
                                f'<td class="sel-compact">{html.escape(sel_issue_dt)}</td>'
                                f'<td class="sel-compact" dir="ltr">{html.escape(sel_afe)}</td>'
                                f'<td class="sel-compact" dir="ltr">{html.escape(sel_duration)}</td>'
                                f'{_site_col_td}'
                                f'<td class="sel-compact" dir="auto">{html.escape(sel_site)}</td>'
                                f'<td class="sel-compact" dir="auto">{html.escape(sel_contractor)}</td>'
                                f'<td class="sel-compact" dir="auto">{html.escape(sel_location)}</td>'
                                f'<td class="sel-compact" dir="auto">{html.escape(sel_type)}</td>'
                                f'<td class="sel-compact">{sel_items_cnt:,d}</td>'
                                f'<td class="sel-num" style="color:#111827; font-weight:900;">{sel_gt:,.2f}</td>'
                                f'<td class="sel-compact">{html.escape(sel_updated)}</td>'
                                '</tr></tbody>'
                                '</table></div>'
                            )
                            st.markdown(_sel_summary_html, unsafe_allow_html=True)

                            _sel_actual_val = parse_actual_wo_value(sel_rec.get("actual_work_order_value"))
                            _sel_actual_disp = (
                                f"{_sel_actual_val:,.2f} EGP"
                                if _sel_actual_val is not None
                                else "غير محدد"
                            )
                            _sel_actual_val_color = "#111827" if _sel_actual_val is not None else "#4B5563"
                            st.markdown(
                                f"""<div dir="auto" style="display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:10px;
                                    padding:9px 14px; margin:6px 0 10px 0; border-radius:10px;
                                    background:#FFFFFF;
                                    border:1px solid #D1D5DB;
                                    box-shadow:0 2px 6px rgba(0, 0, 0, 0.05);">
                                    <div dir="auto" style="font-size:0.92rem; font-weight:900; color:#111827;">
                                        💰 Actual Work Order Value <span style="color:#374151;">(القيمة الفعلية لأمر الشغل)</span>
                                    </div>
                                    <div dir="ltr" style="font-size:1.05rem; font-weight:900; color:{_sel_actual_val_color}; font-variant-numeric:tabular-nums;
                                        padding:2px 10px; border-radius:8px; background:#F9FAFB; border:1px solid #D1D5DB;">
                                        {html.escape(_sel_actual_disp)}
                                    </div>
                                </div>""",
                                unsafe_allow_html=True,
                            )
                        else:
                            mgr_ver = int(st.session_state.get("manager_edit_version", st.session_state.get("manager_qty_editor_ver", 0)))
                            mgr_ed_draft: Dict[str, Any] = st.session_state.get("manager_edit_draft") or {}

                            def _on_mgr_meta_change(f_key: str, w_key: str) -> None:
                                raw_v = st.session_state.get(w_key)
                                if f_key == "issue_date" and isinstance(raw_v, (datetime.date, datetime.datetime)):
                                    val_str = raw_v.strftime("%Y-%m-%d")
                                elif f_key == "project_site" and str(raw_v or "") == _PROJECT_NONE_OPTION:
                                    val_str = ""
                                elif f_key == "type" and str(raw_v or "") == _WO_TYPE_NONE_OPTION:
                                    val_str = ""
                                elif f_key == "duration":
                                    _ar_tr_d = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
                                    val_str = re.sub(r"[^0-9]", "", str(raw_v or "").translate(_ar_tr_d)).strip()
                                    if val_str != str(raw_v or ""):
                                        st.session_state[w_key] = val_str
                                else:
                                    val_str = str(raw_v or "").strip()

                                st.session_state["_agr_pin_wo_mgr_scroll"] = True

                                # RULE_03: Immediately validate duplicate Work Order Number against saved history
                                if f_key == "wo_number" and val_str:
                                    cur_wo_id = str(st.session_state.get("manager_edit_wo_id") or "").strip()
                                    for _rec_chk in get_wo_history():
                                        if not isinstance(_rec_chk, dict):
                                            continue
                                        if str(_rec_chk.get("id", "")).strip() == cur_wo_id:
                                            continue
                                        if str(_rec_chk.get("wo_number", "")).strip().lower() == val_str.lower():
                                            st.session_state["_agr_live_dup_wo_modal"] = val_str
                                            next_v = int(st.session_state.get("manager_edit_version", 0)) + 1
                                            e_snap_cur = st.session_state.get("manager_edit_snapshot") or {}
                                            d_revert = dict(st.session_state.get("manager_edit_draft") or {})
                                            d_revert["wo_number"] = str(e_snap_cur.get("wo_number") or "")
                                            st.session_state["manager_edit_draft"] = d_revert
                                            st.session_state["manager_edit_version"] = next_v
                                            st.session_state["manager_qty_editor_ver"] = next_v
                                            st.session_state["show_mgr_qty_confirm_popup"] = False
                                            st.session_state["play_mgr_qty_confirm_beep"] = False
                                            return

                                d_cur = dict(st.session_state.get("manager_edit_draft") or {})
                                d_cur[f_key] = val_str
                                st.session_state["manager_edit_draft"] = d_cur
                                e_snap = st.session_state.get("manager_edit_snapshot") or {}
                                q_snap = st.session_state.get("manager_qty_snapshot") or []
                                q_draft = st.session_state.get("manager_qty_draft") or []
                                has_any_chg, _, _ = _detect_manager_all_edits(e_snap, d_cur, q_snap, q_draft)
                                if has_any_chg:
                                    st.session_state["show_mgr_qty_confirm_popup"] = True
                                    st.session_state["play_mgr_qty_confirm_beep"] = True

                            with st.container(key="mgr_edit_mode_banner_panel"):
                                st.markdown(
                                    (
                                        '<div style="display:flex; align-items:center; padding:2px 6px;" dir="ltr">'
                                        f'<div style="font-size:1.02rem; font-weight:900; color:#111827; letter-spacing:0.01em;">'
                                        f'✏️ Editing Saved Work Order: <span style="color:#000000;">{html.escape(sel_no)}</span>'
                                        f'</div>'
                                        '</div>'
                                    ),
                                    unsafe_allow_html=True,
                                )

                            _m_wo_d_key = f"mgr_ed_wo_d_{sel_id}_v{mgr_ver}"
                            _m_wo_mm_key = f"mgr_ed_wo_mm_{sel_id}_v{mgr_ver}"
                            _m_wo_yyyy_key = f"mgr_ed_wo_yyyy_{sel_id}_v{mgr_ver}"
                            _m_wo_s_key = f"mgr_ed_wo_s_{sel_id}_v{mgr_ver}"
                            _m_dt_key = f"mgr_ed_issue_date_{sel_id}_v{mgr_ver}"
                            _m_dur_key = f"mgr_ed_duration_{sel_id}_v{mgr_ver}"
                            _m_proj_key = f"mgr_ed_proj_site_{sel_id}_v{mgr_ver}"
                            _m_cont_key = f"mgr_ed_contractor_{sel_id}_v{mgr_ver}"
                            _m_loc_key = f"mgr_ed_location_{sel_id}_v{mgr_ver}"
                            _m_type_key = f"mgr_ed_type_{sel_id}_v{mgr_ver}"
                            _m_desc_key = f"mgr_ed_work_desc_{sel_id}_v{mgr_ver}"

                            try:
                                _parsed_dt = datetime.date.fromisoformat(str(mgr_ed_draft.get("issue_date") or sel_rec.get("issue_date") or "").strip()[:10])
                            except Exception:
                                _parsed_dt = datetime.date.today()

                            _mgr_proj_list = get_projects_list()
                            _mgr_proj_opts: List[str] = [_PROJECT_NONE_OPTION] + _mgr_proj_list
                            _cur_mgr_proj = str(mgr_ed_draft.get("project_site") or "").strip()
                            if _cur_mgr_proj and _cur_mgr_proj not in _mgr_proj_opts:
                                _mgr_proj_opts.append(_cur_mgr_proj)
                            _cur_mgr_proj_sel = _cur_mgr_proj if _cur_mgr_proj else _PROJECT_NONE_OPTION

                            _mgr_type_opts: List[str] = list(_WO_TYPE_OPTIONS)
                            _cur_mgr_type = str(
                                mgr_ed_draft.get("type")
                                or mgr_ed_draft.get("classification")
                                or ""
                            ).strip()
                            if _cur_mgr_type and _cur_mgr_type != _WO_TYPE_NONE_OPTION and _cur_mgr_type not in _mgr_type_opts:
                                _mgr_type_opts.append(_cur_mgr_type)
                            _cur_mgr_type_sel = (
                                _cur_mgr_type
                                if (_cur_mgr_type and _cur_mgr_type != _WO_TYPE_NONE_OPTION)
                                else _WO_TYPE_NONE_OPTION
                            )

                            _mgr_wo_cur_str = str(mgr_ed_draft.get("wo_number") or sel_no).strip()
                            _mgr_wo_parsed = parse_wo_number_segments(_mgr_wo_cur_str)
                            if _mgr_wo_parsed is not None:
                                _m_def_d, _m_def_mm, _m_def_yyyy, _m_def_s = (
                                    str(_mgr_wo_parsed[0]),
                                    f"{_mgr_wo_parsed[1]:02d}",
                                    f"{_mgr_wo_parsed[2]:04d}",
                                    str(_mgr_wo_parsed[3]),
                                )
                            else:
                                _m_def_d, _m_def_mm, _m_def_yyyy, _m_def_s = ("", "", "", "")

                            st.session_state.setdefault(_m_wo_d_key, _m_def_d)
                            st.session_state.setdefault(_m_wo_mm_key, _m_def_mm)
                            st.session_state.setdefault(_m_wo_yyyy_key, _m_def_yyyy)
                            st.session_state.setdefault(_m_wo_s_key, _m_def_s)
                            st.session_state.setdefault(_m_dt_key, _parsed_dt)
                            st.session_state.setdefault(_m_dur_key, str(mgr_ed_draft.get("duration") or ""))
                            st.session_state.setdefault(_m_proj_key, _cur_mgr_proj_sel)
                            st.session_state.setdefault(_m_cont_key, str(mgr_ed_draft.get("contractor") or ""))
                            st.session_state.setdefault(_m_loc_key, str(mgr_ed_draft.get("location") or ""))
                            st.session_state.setdefault(_m_type_key, _cur_mgr_type_sel)
                            st.session_state.setdefault(_m_desc_key, str(mgr_ed_draft.get("work_description") or ""))

                            def _on_mgr_wo_seg_change(kd: str, kmm: str, kyyyy: str, ks: str) -> None:
                                st.session_state["_agr_pin_wo_mgr_scroll"] = True
                                _ar_tr = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
                                for _sk in (kd, kmm, kyyyy, ks):
                                    _raw_sk = str(st.session_state.get(_sk) or "")
                                    _clean_sk = re.sub(r"[^0-9]", "", _raw_sk.translate(_ar_tr))
                                    if _clean_sk != _raw_sk:
                                        st.session_state[_sk] = _clean_sk
                                _dv = str(st.session_state.get(kd) or "").strip()
                                _mmv = str(st.session_state.get(kmm) or "").strip()
                                _yyyyv = str(st.session_state.get(kyyyy) or "").strip()
                                _sv = str(st.session_state.get(ks) or "").strip()
                                if not (_dv and _mmv and _yyyyv and _sv):
                                    return
                                _p_segs, _p_errs = validate_wo_segment_inputs(_dv, _mmv, _yyyyv, _sv)
                                if _p_segs is None:
                                    st.session_state["_agr_live_wo_rule03_modal"] = {
                                        "title": "⚠️ تنبيه — رقم أمر الشغل غير صالح (D-MM-YYYY-S)",
                                        "messages": _p_errs,
                                        "focus_key": kd,
                                    }
                                    return
                                _canon_m = format_wo_number_canonical(*_p_segs)
                                cur_wo_id = str(st.session_state.get("manager_edit_wo_id") or "").strip()
                                _dup_f, _dup_s = check_wo_number_uniqueness(
                                    _canon_m,
                                    _p_segs[3],
                                    get_wo_history(),
                                    exclude_wo_id=cur_wo_id,
                                )
                                if _dup_f or _dup_s:
                                    st.session_state["_agr_live_wo_rule03_modal"] = {
                                        "title": "⚠️ تنبيه — يوجد تكرار في رقم الـ W.O",
                                        "messages": [
                                            f"يوجد تكرار في رقم الـ W.O ('{_canon_m}') — الرقم مستخدم بالفعل في أمر عمل آخر، يرجى تعديله بصورة صحيحة."
                                            if _dup_f
                                            else f"يوجد تكرار في رقم الـ W.O — الرقم مستخدم بالفعل في أمر الشغل '{_dup_s}'، يرجى تعديله بصورة صحيحة."
                                        ],
                                        "focus_key": ks if (_dup_s and not _dup_f) else kd,
                                    }
                                    next_v = int(st.session_state.get("manager_edit_version", 0)) + 1
                                    e_snap_cur = st.session_state.get("manager_edit_snapshot") or {}
                                    d_revert = dict(st.session_state.get("manager_edit_draft") or {})
                                    d_revert["wo_number"] = str(e_snap_cur.get("wo_number") or "")
                                    st.session_state["manager_edit_draft"] = d_revert
                                    st.session_state["manager_edit_version"] = next_v
                                    st.session_state["manager_qty_editor_ver"] = next_v
                                    st.session_state["show_mgr_qty_confirm_popup"] = False
                                    st.session_state["play_mgr_qty_confirm_beep"] = False
                                    return

                                d_cur = dict(st.session_state.get("manager_edit_draft") or {})
                                d_cur["wo_number"] = _canon_m
                                st.session_state["manager_edit_draft"] = d_cur
                                e_snap = st.session_state.get("manager_edit_snapshot") or {}
                                q_snap = st.session_state.get("manager_qty_snapshot") or []
                                q_draft = st.session_state.get("manager_qty_draft") or []
                                has_any_chg, _, _ = _detect_manager_all_edits(e_snap, d_cur, q_snap, q_draft)
                                if has_any_chg:
                                    st.session_state["show_mgr_qty_confirm_popup"] = True
                                    st.session_state["play_mgr_qty_confirm_beep"] = True

                            with st.container(key="mgr_edit_fields_frame"):
                                # Mirror Work Order Generation Form exact 2-row 4-column grid:
                                # Row 1: W.O No. | Issued Date | AFE | Duration
                                # Row 2: Project Name | Contractor | Location | Type
                                _m_proj_cur_for_afe = str(st.session_state.get(_m_proj_key) or "").strip()
                                _m_proj_clean = "" if _m_proj_cur_for_afe == _PROJECT_NONE_OPTION else _m_proj_cur_for_afe
                                _m_proj_afe = get_project_afe(_m_proj_clean) if _m_proj_clean else None
                                _m_afe_is_set = _m_proj_afe is not None
                                _m_afe_val_only = format_afe_value(_m_proj_afe) if _m_afe_is_set else "غير محدد"
                                _m_afe_bg = (
                                    "linear-gradient(135deg, rgba(120, 53, 15, 0.42) 0%, rgba(15, 23, 42, 0.86) 100%)"
                                    if _m_afe_is_set
                                    else "rgba(15, 23, 42, 0.72)"
                                )
                                _m_afe_border = "1.5px solid rgba(251, 191, 36, 0.62)" if _m_afe_is_set else "1.5px solid rgba(148, 163, 184, 0.40)"
                                _m_afe_color = "#fde68a" if _m_afe_is_set else "#cbd5e1"

                                with st.container(key="mgr_edit_row1_wrap"):
                                    m_wo_c, m_dt_c, m_afe_c, m_dur_c = st.columns(
                                        [1.25, 1.05, 0.95, 0.75],
                                        gap="medium",
                                        vertical_alignment="bottom",
                                    )
                                    with m_wo_c:
                                        mgr_wo_hdr_ph = st.empty()
                                        with st.container(key="mgr_wo_seg_input_row_frame"):
                                            msc_d, msc_s1, msc_mm, msc_s2, msc_yyyy, msc_s3, msc_s = st.columns(
                                                [0.78, 0.14, 0.78, 0.14, 1.12, 0.14, 0.96],
                                                gap="small",
                                                vertical_alignment="center",
                                            )
                                            with msc_d:
                                                _m_d_val = st.text_input(
                                                    "D",
                                                    key=_m_wo_d_key,
                                                    label_visibility="collapsed",
                                                    placeholder="D",
                                                    help="سيريال الشهر (D)",
                                                    on_change=_on_mgr_wo_seg_change,
                                                    args=(_m_wo_d_key, _m_wo_mm_key, _m_wo_yyyy_key, _m_wo_s_key),
                                                )
                                            with msc_s1:
                                                st.markdown('<div class="wo-seg-dash" aria-hidden="true">-</div>', unsafe_allow_html=True)
                                            with msc_mm:
                                                _m_mm_val = st.text_input(
                                                    "MM",
                                                    key=_m_wo_mm_key,
                                                    max_chars=2,
                                                    label_visibility="collapsed",
                                                    placeholder="MM",
                                                    help="الشهر (MM: 01–12)",
                                                    on_change=_on_mgr_wo_seg_change,
                                                    args=(_m_wo_d_key, _m_wo_mm_key, _m_wo_yyyy_key, _m_wo_s_key),
                                                )
                                            with msc_s2:
                                                st.markdown('<div class="wo-seg-dash" aria-hidden="true">-</div>', unsafe_allow_html=True)
                                            with msc_yyyy:
                                                _m_yyyy_val = st.text_input(
                                                    "YYYY",
                                                    key=_m_wo_yyyy_key,
                                                    max_chars=4,
                                                    label_visibility="collapsed",
                                                    placeholder="YYYY",
                                                    help="السنة (YYYY)",
                                                    on_change=_on_mgr_wo_seg_change,
                                                    args=(_m_wo_d_key, _m_wo_mm_key, _m_wo_yyyy_key, _m_wo_s_key),
                                                )
                                            with msc_s3:
                                                st.markdown('<div class="wo-seg-dash" aria-hidden="true">-</div>', unsafe_allow_html=True)
                                            with msc_s:
                                                _m_s_val = st.text_input(
                                                    "S",
                                                    key=_m_wo_s_key,
                                                    label_visibility="collapsed",
                                                    placeholder="S",
                                                    help="السيريال العام (S)",
                                                    on_change=_on_mgr_wo_seg_change,
                                                    args=(_m_wo_d_key, _m_wo_mm_key, _m_wo_yyyy_key, _m_wo_s_key),
                                                )

                                        _m_live_segs, _ = validate_wo_segment_inputs(_m_d_val, _m_mm_val, _m_yyyy_val, _m_s_val)
                                        _m_live_dup_f = None
                                        _m_live_dup_s = None
                                        if _m_live_segs is not None:
                                            _m_canon_prev = format_wo_number_canonical(*_m_live_segs)
                                            _m_live_dup_f, _m_live_dup_s = check_wo_number_uniqueness(
                                                _m_canon_prev,
                                                _m_live_segs[3],
                                                history,
                                                exclude_wo_id=sel_id,
                                            )
                                            if _m_live_dup_f or _m_live_dup_s:
                                                _m_inline_html = (
                                                    f'<span dir="ltr" style="color:#fca5a5; font-weight:900; font-variant-numeric:tabular-nums;">{html.escape(_m_canon_prev)}</span>'
                                                    f' <span style="color:#fca5a5; font-size:1.014rem; font-weight:800;">• ⚠️ يوجد تكرار في رقم الـ W.O</span>'
                                                )
                                            else:
                                                _m_inline_html = (
                                                    f'<span dir="ltr" style="color:#ffffff; font-weight:900; font-variant-numeric:tabular-nums;">{html.escape(_m_canon_prev)}</span>'
                                                    f' <span style="color:#4ade80; font-size:1.014rem; font-weight:800;">• مكتمل</span>'
                                                )
                                        elif not (_m_d_val or _m_mm_val or _m_yyyy_val or _m_s_val) and _mgr_wo_cur_str:
                                            _m_inline_html = (
                                                f'<span dir="ltr" style="color:#ffffff; font-weight:900; font-variant-numeric:tabular-nums;">{html.escape(_mgr_wo_cur_str)}</span>'
                                                f' <span style="color:#4ade80; font-size:1.014rem; font-weight:800;">• مكتمل</span>'
                                            )
                                        else:
                                            _m_raw_prev = f"{_m_d_val.strip() or '?'}-{_m_mm_val.strip() or '??'}-{_m_yyyy_val.strip() or '????'}-{_m_s_val.strip() or '?'}"
                                            _m_inline_html = (
                                                f'<span dir="ltr" style="color:#fde68a; font-weight:900; font-variant-numeric:tabular-nums;">{html.escape(_m_raw_prev)}</span>'
                                                f' <span style="color:#fbbf24; font-size:1.014rem; font-weight:800;">• غير مكتمل</span>'
                                            )

                                        mgr_wo_hdr_ph.markdown(
                                            f'<div class="wo-seg-field-lbl" dir="auto" '
                                            f'style="display:flex; align-items:baseline; flex-wrap:wrap; gap:6px; white-space:nowrap;">'
                                            f'<span>🔢 W.O No.:</span>'
                                            f'{_m_inline_html}'
                                            f'</div>',
                                            unsafe_allow_html=True,
                                        )

                                        _m_dup_lock_key = _m_wo_s_key if _m_live_dup_s else (_m_wo_d_key if _m_live_dup_f else "")
                                        _focus_req_m = str(st.session_state.get("_agr_focus_wo_seg") or "")
                                        _focus_mgr_key = _m_wo_d_key if _focus_req_m == "manager" else ""
                                        if _focus_mgr_key:
                                            st.session_state.pop("_agr_focus_wo_seg", None)
                                        _bind_wo_seg_numeric_guard(
                                            [_m_wo_d_key, _m_wo_mm_key, _m_wo_yyyy_key, _m_wo_s_key],
                                            focus_key=_focus_mgr_key,
                                            dup_lock_key=_m_dup_lock_key,
                                            dup_frame_key="mgr_wo_seg_input_row_frame",
                                        )

                                    with m_dt_c:
                                        st.date_input(
                                            "📅 Issued Date:",
                                            key=_m_dt_key,
                                            on_change=_on_mgr_meta_change,
                                            args=("issue_date", _m_dt_key),
                                        )

                                    with m_afe_c:
                                        st.markdown(
                                            '<div class="wo-seg-field-lbl" dir="auto">💰 AFE:</div>'
                                            f'<div class="wo-proj-afe-readonly-note wo-meta-inline-box" dir="auto" '
                                            f'title="{html.escape(_m_afe_val_only)}" '
                                            f'style="background:{_m_afe_bg}; border:{_m_afe_border}; color:{_m_afe_color}; width:100%;">'
                                            f'{html.escape(_m_afe_val_only)}'
                                            f'</div>',
                                            unsafe_allow_html=True,
                                        )

                                    with m_dur_c:
                                        st.text_input(
                                            "⏱️ Duration:",
                                            placeholder="Days",
                                            max_chars=5,
                                            key=_m_dur_key,
                                            help="Execution Duration (Days) — مدة التنفيذ بالأيام (إلزامي، أرقام صحيحة موجبة حتى 5 خانات)",
                                            on_change=_on_mgr_meta_change,
                                            args=("duration", _m_dur_key),
                                        )
                                        _bind_wo_seg_numeric_guard([_m_dur_key])

                                with st.container(key="mgr_edit_row2_wrap"):
                                    m_proj_c, m_cont_c, m_loc_c, m_type_c = st.columns(
                                        [1.25, 1.05, 0.95, 0.75],
                                        gap="medium",
                                        vertical_alignment="bottom",
                                    )
                                    with m_proj_c:
                                        st.selectbox(
                                            "🏗️ Project Name:",
                                            options=_mgr_proj_opts,
                                            key=_m_proj_key,
                                            on_change=_on_mgr_meta_change,
                                            args=("project_site", _m_proj_key),
                                        )
                                    with m_cont_c:
                                        st.text_input(
                                            "🏢 Contractor:",
                                            key=_m_cont_key,
                                            placeholder="Contractor...",
                                            on_change=_on_mgr_meta_change,
                                            args=("contractor", _m_cont_key),
                                        )
                                    with m_loc_c:
                                        _m_loc_val = st.text_input(
                                            "📍 Location:",
                                            key=_m_loc_key,
                                            placeholder="Location...",
                                            help="Location — عند الكتابة بالإنجليزية تتم المحاذاة يساراً وبالعربية يميناً",
                                            on_change=_on_mgr_meta_change,
                                            args=("location", _m_loc_key),
                                        )
                                    with m_type_c:
                                        st.selectbox(
                                            "🏷️ Type:",
                                            options=_mgr_type_opts,
                                            key=_m_type_key,
                                            help="Type — Civil / Mechanical / Electrical",
                                            on_change=_on_mgr_meta_change,
                                            args=("type", _m_type_key),
                                        )

                                _bind_text_input_auto_bidi(_m_loc_val, widget_key=_m_loc_key)

                                _m_desc_val = st.text_area(
                                    "📋 Work Description / Scope of Work:",
                                    height=68,
                                    key=_m_desc_key,
                                    placeholder="Write scope of work in Arabic or English...",
                                    on_change=_on_mgr_meta_change,
                                    args=("work_description", _m_desc_key),
                                )
                                _bind_work_desc_auto_bidi(_m_desc_val, widget_key=_m_desc_key)

                            # ── Visually Distinct Financial Card: Actual Work Order Value (Strictly in Work Orders Manager Edit) ──
                            _m_actual_key = f"mgr_ed_actual_val_{sel_id}_v{mgr_ver}"
                            _cur_draft_actual = parse_actual_wo_value(mgr_ed_draft.get("actual_work_order_value"))
                            st.session_state.setdefault(
                                _m_actual_key,
                                format_actual_wo_value(_cur_draft_actual, unset_text=""),
                            )

                            def _on_mgr_actual_val_change(w_key: str) -> None:
                                raw_txt = str(st.session_state.get(w_key) or "").strip()
                                st.session_state["_agr_pin_wo_mgr_scroll"] = True
                                parsed_v, is_ok = validate_actual_wo_input(raw_txt)
                                if not is_ok:
                                    st.session_state["agr_wo_mgr_error"] = (
                                        "⚠️ قيمة غير صالحة لحقل «Actual Work Order Value (القيمة الفعلية لأمر الشغل)» "
                                        "— يرجى إدخال رقم موجب فقط مع إمكانية استخدام فواصل الآلاف/الملايين والكسور العشرية (مثال: 12,450,000.00)."
                                    )
                                    next_v = int(st.session_state.get("manager_edit_version", 0)) + 1
                                    st.session_state["manager_edit_version"] = next_v
                                    st.session_state["manager_qty_editor_ver"] = next_v
                                    st.session_state["show_mgr_qty_confirm_popup"] = False
                                    st.session_state["play_mgr_qty_confirm_beep"] = False
                                    return

                                st.session_state[w_key] = format_actual_wo_value(parsed_v, unset_text="")
                                d_cur = dict(st.session_state.get("manager_edit_draft") or {})
                                d_cur["actual_work_order_value"] = parsed_v
                                st.session_state["manager_edit_draft"] = d_cur
                                e_snap = st.session_state.get("manager_edit_snapshot") or {}
                                q_snap = st.session_state.get("manager_qty_snapshot") or []
                                q_draft = st.session_state.get("manager_qty_draft") or []
                                has_any_chg, _, _ = _detect_manager_all_edits(e_snap, d_cur, q_snap, q_draft)
                                if has_any_chg:
                                    st.session_state["show_mgr_qty_confirm_popup"] = True
                                    st.session_state["play_mgr_qty_confirm_beep"] = True

                            with st.container(key="mgr_actual_wo_value_card"):
                                av_inp_col, mgr_add_agr_col, mgr_add_cp_col = st.columns(
                                    [1.85, 1.07, 1.08],
                                    gap="small",
                                    vertical_alignment="bottom",
                                )
                                with av_inp_col:
                                    st.markdown(
                                        """<div dir="auto" style="font-size:0.94rem; font-weight:900; color:#111827; margin-bottom:5px; line-height:1.3;">
                                            💰 Actual Work Order Value <span style="color:#374151;">(القيمة الفعلية لأمر الشغل)</span>
                                        </div>""",
                                        unsafe_allow_html=True,
                                    )
                                    st.text_input(
                                        "Actual Work Order Value (القيمة الفعلية لأمر الشغل):",
                                        key=_m_actual_key,
                                        placeholder="0.00",
                                        on_change=_on_mgr_actual_val_change,
                                        args=(_m_actual_key,),
                                        label_visibility="collapsed",
                                    )
                                    _bind_actual_val_numeric_only_input(_m_actual_key)
                                with mgr_add_agr_col:
                                    if st.button(
                                        "📋 Add Agreement Items",
                                        key=f"mgr_edit_add_agr_btn_{sel_id}",
                                        help="فتح نافذة Pop-up Agreement items لاختيار وإضافة بنود الاتفاقية مباشرة إلى أمر الشغل المفتوح",
                                        **_BTN_STRETCH_KWARGS,
                                    ):
                                        if full_df.empty:
                                            st.session_state["agr_wo_mgr_error"] = (
                                                "⚠️ لا يوجد ملف اتفاقية محمّل حالياً — يرجى رفع ملف Excel للاتفاقية أولاً."
                                            )
                                            st.session_state["_agr_pin_wo_mgr_scroll"] = True
                                            st.rerun()
                                        st.session_state["show_cost_plus_modal"] = False
                                        st.session_state["agr_popup_target_mode"] = "manage_edit"
                                        st.session_state["mgr_agr_draft"] = {}
                                        st.session_state["show_agr_excel_preview"] = True
                                        st.session_state["agr_popup_select_mode"] = True
                                        st.session_state["_agr_pin_wo_mgr_scroll"] = True
                                        st.rerun()
                                with mgr_add_cp_col:
                                    if st.button(
                                        "💵 Add Cost Plus Items",
                                        key=f"mgr_edit_add_cp_btn_{sel_id}",
                                        help="فتح نافذة Pop-up Cost Plus Items لإدخال وإضافة بنود Cost Plus مباشرة إلى أمر الشغل المفتوح",
                                        **_BTN_STRETCH_KWARGS,
                                    ):
                                        st.session_state["show_agr_excel_preview"] = False
                                        st.session_state["agr_popup_select_mode"] = False
                                        st.session_state["cp_popup_target_mode"] = "manage_edit"
                                        st.session_state["mgr_cp_popup_items"] = []
                                        st.session_state["_cp_dlg_open_snapshot"] = None
                                        st.session_state["cp_popup_confirm_close"] = False
                                        st.session_state["show_cost_plus_modal"] = True
                                        st.session_state["_cp_dlg_force_rehydrate"] = True
                                        st.session_state["_agr_pin_wo_mgr_scroll"] = True
                                        st.rerun()

                        if not _is_mgr_edit_this_wo:
                            _view_blocks_html: List[str] = []
                            if str(sel_rec.get("work_description") or "").strip():
                                _sel_wd_raw = str(sel_rec.get("work_description", ""))
                                _sel_wd_dir = _detect_text_dir(_sel_wd_raw)
                                _sel_wd_align = "right" if _sel_wd_dir == "rtl" else "left"
                                _view_blocks_html.append(
                                    f'<div style="padding:8px 12px; margin:0 0 6px 0;'
                                    f' border-radius:8px; background:#FFFFFF; border:1px solid #D1D5DB;'
                                    f' color:#111827; font-size:0.9rem;">'
                                    f'<div dir="ltr" style="direction:ltr; text-align:left; margin-bottom:4px; color:#111827;"><strong>📝 Work Description / Scope of Work:</strong></div>'
                                    f'<div dir="{_sel_wd_dir}" style="direction:{_sel_wd_dir}; text-align:{_sel_wd_align}; unicode-bidi:isolate; color:#111827;">{html.escape(_sel_wd_raw).replace(chr(10), "<br/>")}</div>'
                                    f'</div>'
                                )
                            if not sel_df.empty:
                                _sel_rows_html: List[str] = []
                                for _, _r_it in sel_df.iterrows():
                                    _src_val = clean_cell_str(_r_it.get("Source", "")) or "Agreement"
                                    _ic_val = clean_cell_str(_r_it.get("Item_Code", "")) or "—"
                                    _desc_val = clean_cell_str(_r_it.get("Description", "")) or "—"
                                    _unit_val = clean_cell_str(_r_it.get("Unit", "")) or "—"
                                    _rt_val = clean_cell_str(_r_it.get("Rate_Type", "")) or "—"
                                    _qty_val = clean_float(_r_it.get("W.O Qty", 0.0))
                                    _up_val = clean_float(_r_it.get("Unit_Price", 0.0))
                                    _tp_val = clean_float(_r_it.get("Total_Price", 0.0))
                                    _src_badge = (
                                        '<span style="display:inline-block;padding:2px 7px;border-radius:6px;'
                                        'background:#ECFDF5;border:1px solid #6EE7B7;color:#065F46;'
                                        'font-size:0.75rem;font-weight:800;">Cost Plus</span>'
                                        if _src_val.lower() == "cost plus"
                                        else '<span style="display:inline-block;padding:2px 7px;border-radius:6px;'
                                        'background:#EFF6FF;border:1px solid #93C5FD;color:#1E3A8A;'
                                        'font-size:0.75rem;font-weight:800;">Agreement</span>'
                                    )
                                    _sel_rows_html.append(
                                        "<tr>"
                                        f'<td class="sel-compact">{_src_badge}</td>'
                                        f'<td class="sel-compact" dir="auto">{html.escape(_ic_val)}</td>'
                                        f'<td class="sel-desc" dir="auto">{html.escape(_desc_val).replace(chr(10), "<br/>")}</td>'
                                        f'<td class="sel-compact" dir="auto">{html.escape(_unit_val)}</td>'
                                        f'<td class="sel-compact" dir="auto">{html.escape(_rt_val)}</td>'
                                        f'<td class="sel-num">{format_num(_qty_val)}</td>'
                                        f'<td class="sel-num">{format_num(_up_val)}</td>'
                                        f'<td class="sel-num">{format_num(_tp_val)}</td>'
                                        "</tr>"
                                    )
                                _view_blocks_html.append(
                                    '<div class="wo-sel-items-table-wrap" style="margin-top:0;">'
                                    '<table class="wo-sel-items-table">'
                                    '<thead><tr>'
                                    '<th>Source</th>'
                                    '<th>Item Code</th>'
                                    '<th>Description</th>'
                                    '<th>Unit</th>'
                                    '<th>Rate Type</th>'
                                    '<th>Required Quantity</th>'
                                    '<th>Unit Price</th>'
                                    '<th>Total Price</th>'
                                    '</tr></thead>'
                                    f'<tbody>{"".join(_sel_rows_html)}</tbody>'
                                    '</table></div>'
                                )
                            if _view_blocks_html:
                                with st.container(key=f"mgr_view_desc_and_items_{sel_id}"):
                                    st.markdown("".join(_view_blocks_html), unsafe_allow_html=True)
                        elif _is_mgr_edit_this_wo:
                            with st.container(key=f"mgr_edit_items_iframe_box_{sel_id}"):
                                mgr_snap: List[Dict[str, Any]] = st.session_state.get("manager_qty_snapshot") or []
                                mgr_draft: List[Dict[str, Any]] = st.session_state.get("manager_qty_draft") or mgr_snap
                                mgr_ver = int(st.session_state.get("manager_qty_editor_ver", 0))
                                mgr_edit_html = _build_manager_edit_items_table_html(
                                    wo_no=sel_no,
                                    snap_items=mgr_snap,
                                    draft_items=mgr_draft,
                                    editor_ver=mgr_ver,
                                )
                                mgr_est_h = min(640, 230 + max(1, len(mgr_snap)) * 46)
                                render_html_iframe(mgr_edit_html, height=mgr_est_h, scrolling=False)

                        # Action Buttons (placed below Selected Work Order Details)
                        sel_xlsx = export_wo_to_excel(sel_rec, sel_df)
                        sel_pdf = export_wo_to_pdf(sel_rec, sel_df)
                        sel_safe_fn = re.sub(r"[^A-Za-z0-9_\-]+", "_", sel_no)

                        if _is_mgr_edit_this_wo:
                            act_c1, act_c_exit, act_c_copy, act_c2, act_c2b, act_c3, act_c4 = st.columns(
                                [0.72, 0.96, 1.18, 1.15, 1.08, 1.26, 0.78],
                                vertical_alignment="center",
                            )
                        else:
                            act_c1, act_c_copy, act_c2, act_c2b, act_c3, act_c4 = st.columns(
                                [0.78, 1.22, 1.18, 1.12, 1.28, 0.82],
                                vertical_alignment="center",
                            )
                            act_c_exit = None
                        _mgr_actions_locked = is_creating_wo or _is_mgr_edit_this_wo
                        with act_c1:
                            if st.button(
                                "✏️ Edit",
                                key=f"agr_wo_mgr_edit_{sel_id}",
                                type="primary",
                                disabled=_mgr_actions_locked,
                                help=(
                                    _WO_LOCK_RULE03_MSG
                                    if is_creating_wo
                                    else "Enable inline Quantity editing for this saved Work Order inside Work Orders Manager"
                                ),
                                **_BTN_STRETCH_KWARGS,
                            ):
                                if _mgr_actions_locked:
                                    _trigger_wo_workflow_lock_rule03()
                                    st.rerun()
                                _enter_manager_qty_edit_mode(sel_rec)
                                st.session_state["agr_wo_mgr_pending_del_rec"] = None
                                st.session_state["agr_wo_mgr_preview_rec"] = None
                                st.session_state["_agr_scroll_target"] = "wo_mgr"
                                st.rerun()
                        if act_c_exit is not None:
                            with act_c_exit:
                                st.button(
                                    "✖️ End Edit",
                                    key=f"mgr_exit_edit_hdr_btn_{sel_id}",
                                    help="Exit edit mode immediately and restore Work Orders Manager",
                                    on_click=_on_mgr_end_edit_click,
                                    args=(sel_id,),
                                    **_BTN_STRETCH_KWARGS,
                                )
                        with act_c_copy:
                            if st.button(
                                "📋 Copy Work Order",
                                key=f"agr_wo_mgr_copy_{sel_id}",
                                disabled=_mgr_actions_locked,
                                help=(
                                    _WO_LOCK_RULE03_MSG
                                    if _mgr_actions_locked
                                    else "نسخ أمر شغل محفوظ إلى رقم أمر شغل جديد (D-MM-YYYY-S)"
                                ),
                                **_BTN_STRETCH_KWARGS,
                            ):
                                if _mgr_actions_locked:
                                    _trigger_wo_workflow_lock_rule03()
                                    st.rerun()
                                _d0, _m0, _y0, _s0 = _compute_default_copy_wo_segments(sel_no, history)
                                _nv = int(st.session_state.get("agr_wo_copy_seg_ver", 0)) + 1
                                st.session_state["agr_wo_copy_seg_ver"] = _nv
                                st.session_state["agr_wo_copy_src_select"] = selected_lbl
                                st.session_state["_agr_wo_copy_last_src_lbl"] = selected_lbl
                                st.session_state[f"copy_wo_seg_d_v{_nv}"] = str(_d0)
                                st.session_state[f"copy_wo_seg_mm_v{_nv}"] = f"{_m0:02d}"
                                st.session_state[f"copy_wo_seg_yyyy_v{_nv}"] = str(_y0)
                                st.session_state[f"copy_wo_seg_s_v{_nv}"] = str(_s0)
                                st.session_state["agr_wo_copy_panel_open"] = True
                                st.session_state["agr_wo_mgr_pending_del_rec"] = None
                                st.session_state["agr_wo_mgr_preview_rec"] = None
                                st.session_state["_agr_scroll_target"] = "wo_mgr"
                                st.rerun()
                        with act_c2:
                            if st.download_button(
                                label="📥 Download Excel",
                                data=sel_xlsx,
                                file_name=f"{sel_safe_fn}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"agr_wo_mgr_dl_{sel_id}",
                                disabled=_mgr_actions_locked,
                                **_BTN_STRETCH_KWARGS,
                            ):
                                show_success_banner(f"تم تصدير ملف الإكسل ({sel_safe_fn}.xlsx) بنجاح", scope="screen")
                        with act_c2b:
                            if st.download_button(
                                label="📄 Download PDF",
                                data=sel_pdf,
                                file_name=f"{sel_safe_fn}.pdf",
                                mime="application/pdf",
                                key=f"agr_wo_mgr_dl_pdf_{sel_id}",
                                disabled=_mgr_actions_locked,
                                **_BTN_STRETCH_KWARGS,
                            ):
                                show_success_banner(f"تم تصدير ملف الـ PDF ({sel_safe_fn}.pdf) بنجاح", scope="screen")
                        with act_c3:
                            if st.button(
                                "✖️ Close Work Order",
                                key=f"agr_wo_mgr_close_{sel_id}",
                                disabled=_mgr_actions_locked,
                                help=(
                                    _WO_LOCK_RULE03_MSG
                                    if _mgr_actions_locked
                                    else "Close preview and reset selection in Work Orders Manager"
                                ),
                                **_BTN_STRETCH_KWARGS,
                            ):
                                if _mgr_actions_locked:
                                    _trigger_wo_workflow_lock_rule03()
                                    st.rerun()
                                st.session_state["agr_wo_mgr_preview_rec"] = None
                                st.session_state["agr_wo_mgr_pending_del_rec"] = None
                                st.session_state["agr_wo_copy_panel_open"] = False
                                st.session_state["opened_wo_key"] = None
                                _exit_manager_qty_edit_mode()
                                st.session_state["_agr_reset_wo_mgr_select"] = True
                                st.session_state["_agr_scroll_target"] = "wo_mgr"
                                st.rerun()
                        with act_c4:
                            if st.button(
                                "🗑️ Delete",
                                key=f"agr_wo_mgr_del_{sel_id}",
                                disabled=_mgr_actions_locked,
                                **_BTN_STRETCH_KWARGS,
                            ):
                                if _mgr_actions_locked:
                                    _trigger_wo_workflow_lock_rule03()
                                    st.rerun()
                                st.session_state["agr_wo_mgr_pending_del_rec"] = sel_rec
                                st.session_state["play_delete_wo_beep"] = True
                                st.session_state["agr_wo_mgr_preview_rec"] = None
                                st.rerun()

    # ── 6b. Standalone Collapsible Section: Work Orders Filter & Sort (Independent View & Export) ──
    st.markdown(
        '<div id="agr-wo-sf-top-anchor" aria-hidden="true" style="height:0;margin:0;padding:0;line-height:0;"></div>',
        unsafe_allow_html=True,
    )
    _sf_ek = _exp_key("agr_wo_sf_exp")

    def _on_wo_sf_expander_change(exp_key: str) -> None:
        """Expander on_change guard enforcing Create/Edit lock + Rule 3 mutual exclusion with Work Orders Manager."""
        _on_locked_expander_change(exp_key, allow_in_edit=False)
        if bool(st.session_state.get(exp_key, False)) and _has_active_mgr_wo_edit_state():
            st.session_state[exp_key] = False
            st.session_state["wo_sf_expanded"] = False
            _trigger_wo_sf_edit_lock_rule03()

    _sf_mgr_edit_conflict = _has_active_mgr_wo_edit_state()
    _enforce_locked_expander_state(_sf_ek, allow_in_edit=False)
    if _sf_mgr_edit_conflict and _EXPANDER_SUPPORTS_ON_CHANGE and bool(st.session_state.get(_sf_ek, False)):
        st.session_state[_sf_ek] = False
        st.session_state["wo_sf_expanded"] = False

    if _wo_any_focus_lock:
        st.session_state["wo_sf_expanded"] = False
        _render_locked_section_bar(
            f"🔍 Work Orders Filter & Sort ({len(history)})",
            "locked_bar_agr_wo_sf_exp",
        )
    else:
        sf_exp_kwargs: Dict[str, Any] = {
            "expanded": bool(not _sf_mgr_edit_conflict and st.session_state.get("wo_sf_expanded", False))
        }
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            sf_exp_kwargs["key"] = _sf_ek
            sf_exp_kwargs["on_change"] = _on_wo_sf_expander_change
            sf_exp_kwargs["args"] = (_sf_ek,)
        with st.expander(
            f"🔍 Work Orders Filter & Sort ({len(history)})",
            **sf_exp_kwargs,
        ):
            if _EXPANDER_SUPPORTS_ON_CHANGE:
                st.session_state["wo_sf_expanded"] = bool(st.session_state.get(_sf_ek, False))
            if _sf_mgr_edit_conflict:
                pass
            elif _EXPANDER_SUPPORTS_ON_CHANGE and not st.session_state.get(_sf_ek, False):
                st.caption("💡 Click to filter and sort saved Work Orders by Year and Month, and export filtered results to Excel or PDF.")
            else:
                with st.container(key="agr_wo_sf_panel"):
                    if not history:
                        st.info("ℹ️ No saved Work Orders yet. Generate or import a Work Order to filter and export.")
                    else:
                        sf_rev_history = list(reversed(history))
                        _SF_MONTH_LABELS: Dict[int, str] = {
                            1: "01 - Jan", 2: "02 - Feb", 3: "03 - Mar", 4: "04 - Apr",
                            5: "05 - May", 6: "06 - Jun", 7: "07 - Jul", 8: "08 - Aug",
                            9: "09 - Sep", 10: "10 - Oct", 11: "11 - Nov", 12: "12 - Dec",
                        }
                        _SF_MONTH_NUM_BY_LBL: Dict[str, int] = {v: k for k, v in _SF_MONTH_LABELS.items()}
                        _SF_SORT_FIELDS: List[str] = [
                            "Issue Date",
                            "Work Order Number",
                            "Project Name",
                            "Total Value (EGP)",
                        ]
                        _SF_SORT_DIRS: List[str] = ["Descending", "Ascending"]

                        def _sf_parse_wo_ym(rec: Dict[str, Any]) -> Tuple[Optional[int], Optional[int], str]:
                            dt_s = str(rec.get("issue_date") or "").strip()[:10]
                            if len(dt_s) >= 7 and dt_s[0:4].isdigit() and dt_s[5:7].isdigit():
                                y_i, m_i = int(dt_s[0:4]), int(dt_s[5:7])
                                if 1 <= m_i <= 12:
                                    return y_i, m_i, dt_s
                            segs = parse_wo_number_segments(str(rec.get("wo_number") or ""))
                            if segs is not None:
                                return int(segs[2]), int(segs[1]), dt_s
                            cr_s = str(rec.get("created_at") or "").strip()[:10]
                            if len(cr_s) >= 7 and cr_s[0:4].isdigit() and cr_s[5:7].isdigit():
                                y_i, m_i = int(cr_s[0:4]), int(cr_s[5:7])
                                if 1 <= m_i <= 12:
                                    return y_i, m_i, cr_s
                            return None, None, dt_s

                        def _sf_norm_text(raw_v: Any) -> str:
                            return re.sub(r"\s+", " ", str(raw_v or "").strip())

                        def _sf_rec_type(rec: Dict[str, Any]) -> str:
                            raw_t = _sf_norm_text(rec.get("type") or rec.get("classification") or "")
                            return "" if (not raw_t or raw_t == _WO_TYPE_NONE_OPTION) else raw_t

                        _sf_avail_years_set = set()
                        _sf_avail_projs_raw: List[str] = []
                        _sf_avail_locs_map: Dict[str, str] = {}
                        _sf_avail_types_extra: List[str] = []
                        _sf_base_types = ["Civil", "Mechanical", "Electrical"]
                        _sf_base_types_low = {t.lower() for t in _sf_base_types}
                        for _r_y in sf_rev_history:
                            if not isinstance(_r_y, dict):
                                continue
                            _yy, _, _ = _sf_parse_wo_ym(_r_y)
                            if _yy is not None:
                                _sf_avail_years_set.add(_yy)
                            _rp = _sf_norm_text(_r_y.get("project_site"))
                            if _rp:
                                _sf_avail_projs_raw.append(_rp)
                            _rl = _sf_norm_text(_r_y.get("location"))
                            if _rl and _rl.lower() not in _sf_avail_locs_map:
                                _sf_avail_locs_map[_rl.lower()] = _rl
                            _rt = _sf_rec_type(_r_y)
                            if _rt and _rt.lower() not in _sf_base_types_low and _rt not in _sf_avail_types_extra:
                                _sf_avail_types_extra.append(_rt)

                        _sf_year_options: List[str] = ["All Years"] + [str(y) for y in sorted(_sf_avail_years_set, reverse=True)]
                        _sf_proj_options: List[str] = ["All Projects"] + normalize_project_names(
                            get_projects_list() + _sf_avail_projs_raw
                        )
                        _sf_loc_options: List[str] = ["All Locations"] + sorted(
                            _sf_avail_locs_map.values(), key=lambda s: s.lower()
                        )
                        _sf_type_options: List[str] = ["All Types"] + _sf_base_types + sorted(
                            _sf_avail_types_extra, key=lambda s: s.lower()
                        )

                        if "agr_wo_sf_year" not in st.session_state or st.session_state["agr_wo_sf_year"] not in _sf_year_options:
                            st.session_state["agr_wo_sf_year"] = "All Years"
                        if "agr_wo_sf_months" not in st.session_state or not isinstance(st.session_state["agr_wo_sf_months"], list):
                            st.session_state["agr_wo_sf_months"] = []
                        if "agr_wo_sf_project" not in st.session_state or st.session_state["agr_wo_sf_project"] not in _sf_proj_options:
                            st.session_state["agr_wo_sf_project"] = "All Projects"
                        if "agr_wo_sf_location" not in st.session_state or st.session_state["agr_wo_sf_location"] not in _sf_loc_options:
                            st.session_state["agr_wo_sf_location"] = "All Locations"
                        if "agr_wo_sf_type" not in st.session_state or st.session_state["agr_wo_sf_type"] not in _sf_type_options:
                            st.session_state["agr_wo_sf_type"] = "All Types"
                        if "agr_wo_sf_sort_by" not in st.session_state or st.session_state["agr_wo_sf_sort_by"] not in _SF_SORT_FIELDS:
                            st.session_state["agr_wo_sf_sort_by"] = "Issue Date"
                        if "agr_wo_sf_sort_dir" not in st.session_state or st.session_state["agr_wo_sf_sort_dir"] not in _SF_SORT_DIRS:
                            st.session_state["agr_wo_sf_sort_dir"] = "Descending"

                        def _sf_on_reset_click() -> None:
                            st.session_state["agr_wo_sf_year"] = "All Years"
                            st.session_state["agr_wo_sf_months"] = []
                            st.session_state["agr_wo_sf_project"] = "All Projects"
                            st.session_state["agr_wo_sf_location"] = "All Locations"
                            st.session_state["agr_wo_sf_type"] = "All Types"
                            st.session_state.pop("agr_wo_sf_quick_range", None)
                            st.session_state["agr_wo_sf_sort_by"] = "Issue Date"
                            st.session_state["agr_wo_sf_sort_dir"] = "Descending"

                        # Multi-Criteria Filter & Sort Toolbar (Row 1: Year | Months | Project Name | Location | Type; Row 2: Sort By | Order | Reset)
                        with st.container(key="agr_wo_sf_toolbar"):
                            _sf_c1, _sf_c2, _sf_c3, _sf_c4, _sf_c5 = st.columns(
                                [0.85, 1.05, 1.25, 1.15, 0.85],
                                gap="small",
                                vertical_alignment="bottom",
                            )
                            with _sf_c1:
                                st.selectbox("📅 Year:", options=_sf_year_options, key="agr_wo_sf_year")
                            with _sf_c2:
                                st.multiselect(
                                    "🗓️ Months:",
                                    options=list(_SF_MONTH_LABELS.values()),
                                    key="agr_wo_sf_months",
                                    placeholder="All Months",
                                )
                            with _sf_c3:
                                st.selectbox("🏗️ Project Name:", options=_sf_proj_options, key="agr_wo_sf_project")
                            with _sf_c4:
                                st.selectbox("📍 Location:", options=_sf_loc_options, key="agr_wo_sf_location")
                            with _sf_c5:
                                st.selectbox("🏷️ Type:", options=_sf_type_options, key="agr_wo_sf_type")

                            _sf_s1, _sf_s2, _sf_s3 = st.columns(
                                [1.25, 1.05, 1.20],
                                gap="small",
                                vertical_alignment="bottom",
                            )
                            with _sf_s1:
                                st.selectbox("↕️ Sort By:", options=_SF_SORT_FIELDS, key="agr_wo_sf_sort_by")
                            with _sf_s2:
                                st.selectbox("🔽 Order:", options=_SF_SORT_DIRS, key="agr_wo_sf_sort_dir")
                            with _sf_s3:
                                st.button(
                                    "🔄 Reset Filters (Display All)",
                                    key="agr_wo_sf_reset_btn",
                                    on_click=_sf_on_reset_click,
                                    **_BTN_STRETCH_KWARGS,
                                )

                        # Compute compound AND filtered & sorted records
                        _sf_sel_year_str = str(st.session_state.get("agr_wo_sf_year") or "All Years")
                        _sf_sel_year_int: Optional[int] = int(_sf_sel_year_str) if _sf_sel_year_str.isdigit() else None
                        _sf_sel_month_lbls: List[str] = list(st.session_state.get("agr_wo_sf_months") or [])
                        _sf_sel_month_nums = {_SF_MONTH_NUM_BY_LBL[m] for m in _sf_sel_month_lbls if m in _SF_MONTH_NUM_BY_LBL}
                        _sf_sel_proj = str(st.session_state.get("agr_wo_sf_project") or "All Projects")
                        _sf_sel_proj_low = "" if _sf_sel_proj == "All Projects" else _sf_norm_text(_sf_sel_proj).lower()
                        _sf_sel_loc = str(st.session_state.get("agr_wo_sf_location") or "All Locations")
                        _sf_sel_loc_low = "" if _sf_sel_loc == "All Locations" else _sf_norm_text(_sf_sel_loc).lower()
                        _sf_sel_type = str(st.session_state.get("agr_wo_sf_type") or "All Types")
                        _sf_sel_type_low = "" if _sf_sel_type == "All Types" else _sf_norm_text(_sf_sel_type).lower()
                        _sf_sort_by = str(st.session_state.get("agr_wo_sf_sort_by") or "Issue Date")
                        _sf_sort_dir = str(st.session_state.get("agr_wo_sf_sort_dir") or "Descending")
                        _sf_sort_desc = (_sf_sort_dir == "Descending")

                        sf_filtered_records: List[Dict[str, Any]] = []
                        for _r_sf in sf_rev_history:
                            if not isinstance(_r_sf, dict):
                                continue
                            _ry, _rm, _ = _sf_parse_wo_ym(_r_sf)
                            if _sf_sel_year_int is not None and _ry != _sf_sel_year_int:
                                continue
                            if _sf_sel_month_nums and (_rm not in _sf_sel_month_nums):
                                continue
                            if _sf_sel_proj_low and _sf_norm_text(_r_sf.get("project_site")).lower() != _sf_sel_proj_low:
                                continue
                            if _sf_sel_loc_low and _sf_norm_text(_r_sf.get("location")).lower() != _sf_sel_loc_low:
                                continue
                            if _sf_sel_type_low and _sf_rec_type(_r_sf).lower() != _sf_sel_type_low:
                                continue
                            sf_filtered_records.append(_r_sf)

                        def _sf_sort_key(rec: Dict[str, Any]) -> Any:
                            _ry, _rm, _dts = _sf_parse_wo_ym(rec)
                            _segs = parse_wo_number_segments(str(rec.get("wo_number") or ""))
                            _wo_tuple = (
                                (int(_segs[2]), int(_segs[1]), int(_segs[3]), int(_segs[0]))
                                if _segs is not None
                                else (0, 0, 0, 0)
                            )
                            if _sf_sort_by == "Work Order Number":
                                return (_wo_tuple, str(rec.get("wo_number") or "").lower())
                            if _sf_sort_by == "Project Name":
                                return (str(rec.get("project_site") or "").strip().lower(), _dts, _wo_tuple)
                            if _sf_sort_by == "Total Value (EGP)":
                                return (round(clean_float(rec.get("grand_total", 0.0)), 2), _dts, _wo_tuple)
                            return (_dts, _wo_tuple, str(rec.get("created_at") or ""))

                        sf_filtered_records = sorted(sf_filtered_records, key=_sf_sort_key, reverse=_sf_sort_desc)
                        _sf_filter_is_active = (
                            (_sf_sel_year_int is not None)
                            or bool(_sf_sel_month_nums)
                            or bool(_sf_sel_proj_low)
                            or bool(_sf_sel_loc_low)
                            or bool(_sf_sel_type_low)
                        )

                        if not _sf_filter_is_active:
                            sf_period_label = "All Years • All Months"
                        else:
                            _scope_parts: List[str] = [_sf_sel_year_str]
                            if _sf_sel_month_nums:
                                _scope_parts.append(
                                    ", ".join(_SF_MONTH_LABELS[m].split(" - ")[1] for m in sorted(_sf_sel_month_nums))
                                )
                            else:
                                _scope_parts.append("All Months")
                            if _sf_sel_proj_low:
                                _scope_parts.append(f"Project: {_sf_sel_proj}")
                            if _sf_sel_loc_low:
                                _scope_parts.append(f"Location: {_sf_sel_loc}")
                            if _sf_sel_type_low:
                                _scope_parts.append(f"Type: {_sf_sel_type}")
                            sf_period_label = " • ".join(_scope_parts)
                        sf_sort_label = f"{_sf_sort_by} ({_sf_sort_dir})"

                        # Filter Scope & Summary Bar (Pinned directly above results table)
                        _sf_total_val = round(sum(clean_float(_r.get("grand_total", 0.0)) for _r in sf_filtered_records), 2)
                        st.markdown(
                            """<style>
.sf-results-wrap {
    width: 100%;
    overflow-x: auto;
    border-radius: 10px;
    border: 1px solid rgba(148, 163, 184, 0.30);
    background: #0f172a;
    box-shadow: 0 4px 14px rgba(2, 6, 23, 0.28);
    margin: 6px 0 10px 0;
}
table.sf-results-table {
    width: 100%;
    border-collapse: collapse;
    font-family: "Segoe UI", Tahoma, Arial, sans-serif;
    font-size: 0.82rem;
    color: #e2e8f0;
}
table.sf-results-table thead th {
    background: #1e293b;
    color: #7dd3fc;
    font-weight: 800;
    font-size: 0.79rem;
    padding: 8px 8px;
    text-align: center;
    vertical-align: middle;
    white-space: normal;
    line-height: 1.25;
    border-bottom: 1.5px solid rgba(148, 163, 184, 0.35);
    border-right: 1px solid rgba(148, 163, 184, 0.22);
}
table.sf-results-table thead th:last-child {
    border-right: none;
}
table.sf-results-table thead th.sf-sep-col,
table.sf-results-table tbody td.sf-sep-col {
    border-right: 1.5px solid rgba(148, 163, 184, 0.32);
}
table.sf-results-table tbody tr.sf-year-row td {
    background: #1b283b;
    border-left: 3px solid #64748b;
    border-top: 1px solid rgba(148, 163, 184, 0.30);
    border-bottom: 1px solid rgba(148, 163, 184, 0.26);
    padding: 5px 12px;
    font-weight: 800;
    font-size: 0.84rem;
    color: #e2e8f0;
}
table.sf-results-table tbody tr.sf-month-row td {
    background: #162032;
    border-left: 3px solid #64748b;
    border-bottom: 1px solid rgba(148, 163, 184, 0.22);
    padding: 4px 12px 4px 18px;
    font-weight: 700;
    font-size: 0.80rem;
    color: #cbd5e1;
}
table.sf-results-table tbody tr.sf-data-row {
    background: rgba(15, 23, 42, 0.78);
    transition: background 0.14s ease;
}
table.sf-results-table tbody tr.sf-data-row.sf-even {
    background: rgba(30, 41, 59, 0.56);
}
table.sf-results-table tbody tr.sf-data-row:hover {
    background: rgba(56, 189, 248, 0.16);
}
table.sf-results-table tbody tr.sf-data-row td {
    padding: 6px 8px;
    border-bottom: 1px solid rgba(148, 163, 184, 0.22);
    border-right: 1px solid rgba(148, 163, 184, 0.22);
    vertical-align: middle;
    line-height: 1.38;
}
table.sf-results-table tbody tr.sf-data-row td:last-child {
    border-right: none;
}
table.sf-results-table td.sf-center {
    text-align: center;
    white-space: nowrap;
}
table.sf-results-table td.sf-wrap {
    white-space: normal;
    word-break: break-word;
    overflow-wrap: anywhere;
    text-align: start;
}
table.sf-results-table td.sf-desc-cell {
    white-space: normal;
    word-break: break-word;
    overflow-wrap: anywhere;
    text-align: start;
    min-width: 190px;
    max-width: 340px;
    color: #cbd5e1;
    font-size: 0.79rem;
}
table.sf-results-table td.sf-num {
    text-align: right;
    white-space: nowrap;
    font-variant-numeric: tabular-nums;
    font-weight: 800;
    color: #a7f3d0;
}
table.sf-results-table tfoot tr.sf-grand-row td {
    background: #1a2b2d;
    border-top: 1.5px solid rgba(110, 185, 148, 0.38);
    padding: 7px 10px;
    font-weight: 800;
    font-size: 0.85rem;
    color: #e2e8f0;
}
</style>""",
                            unsafe_allow_html=True,
                        )
                        st.markdown(
                            (
                                '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; '
                                'gap:10px; padding:8px 14px; margin:8px 0 6px 0; border-radius:9px; '
                                'background:rgba(15,23,42,0.92); border:1.5px solid rgba(56,189,248,0.48); '
                                'font-size:0.86rem; font-weight:700; color:#F8FAFC;">'
                                f'<span dir="auto">🔎 Scope: <strong style="color:#7DD3FC;">{html.escape(sf_period_label)}</strong></span>'
                                f'<span>📋 Matching Records: <strong style="color:#FDE047;">{len(sf_filtered_records)}</strong> / {len(sf_rev_history)}</span>'
                                f'<span>💰 Total Value: <strong style="color:#34D399;">{_sf_total_val:,.2f} EGP</strong></span>'
                                '</div>'
                            ),
                            unsafe_allow_html=True,
                        )

                        # Unified Styled Results Table with Hierarchical Year -> Month Group Headers
                        if not sf_filtered_records:
                            st.markdown(
                                '<div dir="auto" style="padding:16px 18px; margin:6px 0 10px 0; border-radius:10px; '
                                'background:rgba(30,41,59,0.72); border:1.5px dashed rgba(148,163,184,0.45); '
                                'text-align:center; color:#cbd5e1; font-size:0.88rem; font-weight:700;">'
                                'ℹ️ No Work Orders match the selected filter criteria (Year / Month / Project Name / Location / Type). '
                                'Try adjusting or resetting the filters above.'
                                '</div>',
                                unsafe_allow_html=True,
                            )
                        else:
                            _sf_tree: Dict[str, Dict[str, List[Dict[str, Any]]]] = {}
                            for _rec_g in sf_filtered_records:
                                _gy, _gm, _ = _sf_parse_wo_ym(_rec_g)
                                _yk = str(_gy) if _gy is not None else "Unknown Year"
                                _mk = _SF_MONTH_LABELS.get(_gm, "Unknown Month") if _gm is not None else "Unknown Month"
                                _sf_tree.setdefault(_yk, {}).setdefault(_mk, []).append(_rec_g)

                            _sf_tbody_rows: List[str] = []
                            _sf_seq = 0
                            for _yr_k, _months_dict in _sf_tree.items():
                                _yr_recs = [r for _ml in _months_dict.values() for r in _ml]
                                _yr_sum = round(sum(clean_float(r.get("grand_total", 0.0)) for r in _yr_recs), 2)
                                _sf_tbody_rows.append(
                                    '<tr class="sf-year-row">'
                                    '<td colspan="9">'
                                    '<div style="display:flex; justify-content:space-between; align-items:center;">'
                                    f'<span>📅 Year: {html.escape(_yr_k)} ({len(_yr_recs)} W.O)</span>'
                                    f'<span dir="ltr" style="color:#FDE047; font-variant-numeric:tabular-nums;">{_yr_sum:,.2f} EGP</span>'
                                    '</div></td></tr>'
                                )
                                for _mo_k, _mo_recs in _months_dict.items():
                                    _mo_sum = round(sum(clean_float(r.get("grand_total", 0.0)) for r in _mo_recs), 2)
                                    _sf_tbody_rows.append(
                                        '<tr class="sf-month-row">'
                                        '<td colspan="9">'
                                        '<div style="display:flex; justify-content:space-between; align-items:center;">'
                                        f'<span>🗓️ {html.escape(_mo_k)} ({len(_mo_recs)} W.O)</span>'
                                        f'<span dir="ltr" style="color:#6EE7B7; font-variant-numeric:tabular-nums;">{_mo_sum:,.2f} EGP</span>'
                                        '</div></td></tr>'
                                    )
                                    for _rec_m in _mo_recs:
                                        _sf_seq += 1
                                        _even_cls = " sf-even" if (_sf_seq % 2 == 0) else ""
                                        _m_no = str(_rec_m.get("wo_number") or "—").strip() or "—"
                                        _m_pj = str(_rec_m.get("project_site") or "—").strip() or "—"
                                        _m_dt = str(_rec_m.get("issue_date") or "—").strip() or "—"
                                        _m_lc = str(_rec_m.get("location") or "—").strip() or "—"
                                        _m_du = str(_rec_m.get("duration") or "—").strip() or "—"
                                        _m_tp_raw = str(_rec_m.get("type") or _rec_m.get("classification") or "").strip()
                                        _m_tp = "—" if (not _m_tp_raw or _m_tp_raw == _WO_TYPE_NONE_OPTION) else _m_tp_raw
                                        _m_gt = round(clean_float(_rec_m.get("grand_total", 0.0)), 2)
                                        _m_ds = re.sub(r"\s+", " ", str(_rec_m.get("work_description") or "—").strip()) or "—"

                                        _sf_tbody_rows.append(
                                            f'<tr class="sf-data-row{_even_cls}">'
                                            f'<td class="sf-center" style="color:#94a3b8; font-weight:700;">{_sf_seq}</td>'
                                            f'<td class="sf-center sf-sep-col" dir="ltr" style="color:#93c5fd; font-weight:900;">{html.escape(_m_no)}</td>'
                                            f'<td class="sf-wrap sf-sep-col" dir="auto" style="color:#f8fafc; font-weight:700; min-width:130px;">{html.escape(_m_pj)}</td>'
                                            f'<td class="sf-center" dir="ltr" style="color:#cbd5e1;">{html.escape(_m_dt)}</td>'
                                            f'<td class="sf-wrap" dir="auto" style="color:#e2e8f0; min-width:115px;">{html.escape(_m_lc)}</td>'
                                            f'<td class="sf-center" dir="ltr" style="color:#cbd5e1; font-weight:700;">{html.escape(_m_du)}</td>'
                                            f'<td class="sf-center" dir="auto" style="color:#fde68a; font-weight:800;">{html.escape(_m_tp)}</td>'
                                            f'<td class="sf-num" dir="ltr">{_m_gt:,.2f}</td>'
                                            f'<td class="sf-desc-cell" dir="auto">{html.escape(_m_ds)}</td>'
                                            '</tr>'
                                        )

                            _sf_tbl_html = (
                                '<div class="sf-results-wrap">'
                                '<table class="sf-results-table">'
                                '<thead><tr>'
                                '<th style="width:36px;">#</th>'
                                '<th class="sf-sep-col">Work Order Number</th>'
                                '<th class="sf-sep-col">Project Name</th>'
                                '<th>Issue Date</th>'
                                '<th>Location</th>'
                                '<th>Duration</th>'
                                '<th>Type</th>'
                                '<th>Value (EGP)</th>'
                                '<th>Description</th>'
                                '</tr></thead>'
                                f'<tbody>{"".join(_sf_tbody_rows)}</tbody>'
                                '<tfoot><tr class="sf-grand-row">'
                                f'<td colspan="7" style="text-align:right;">💰 Grand Total ({len(sf_filtered_records)} Work Order{"s" if len(sf_filtered_records) != 1 else ""}):</td>'
                                f'<td class="sf-num" dir="ltr" style="color:#4ade80; font-size:0.88rem;">{_sf_total_val:,.2f} EGP</td>'
                                '<td></td>'
                                '</tr></tfoot>'
                                '</table></div>'
                            )
                            st.markdown(_sf_tbl_html, unsafe_allow_html=True)

                            # Filtered Excel & PDF Exports
                            st.markdown('<div style="height:10px;"></div>', unsafe_allow_html=True)
                            _sf_safe_p = re.sub(r"[^A-Za-z0-9_-]+", "_", sf_period_label).strip("_") or "All_Periods"
                            _sf_xlsx_fn = f"Filtered_Work_Orders_{_sf_safe_p}.xlsx"
                            _sf_pdf_fn = f"Filtered_Work_Orders_{_sf_safe_p}.pdf"
                            _sf_xlsx_bytes = export_filtered_wos_to_excel(
                                sf_filtered_records,
                                period_label=sf_period_label,
                                sort_label=sf_sort_label,
                            )
                            _sf_pdf_bytes = export_filtered_wos_to_pdf(
                                sf_filtered_records,
                                period_label=sf_period_label,
                                sort_label=sf_sort_label,
                            )
                            _sf_ex1, _sf_ex2, _sf_ex_sp = st.columns([1.20, 1.20, 2.60], gap="small", vertical_alignment="center")
                            with _sf_ex1:
                                if st.download_button(
                                    label="📥 Download Filtered Excel",
                                    data=_sf_xlsx_bytes,
                                    file_name=_sf_xlsx_fn,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="agr_wo_sf_dl_excel_btn",
                                    **_BTN_STRETCH_KWARGS,
                                ):
                                    show_success_banner(f"تم تصدير ملف الإكسل المفلتر ({_sf_xlsx_fn}) بنجاح", scope="screen")
                            with _sf_ex2:
                                if st.download_button(
                                    label="📄 Download Filtered PDF",
                                    data=_sf_pdf_bytes,
                                    file_name=_sf_pdf_fn,
                                    mime="application/pdf",
                                    key="agr_wo_sf_dl_pdf_btn",
                                    **_BTN_STRETCH_KWARGS,
                                ):
                                    show_success_banner(f"تم تصدير ملف الـ PDF المفلتر ({_sf_pdf_fn}) بنجاح", scope="screen")

    # ── 7. Standalone Collapsible Section: Detailed Estimated Cost for Projects ──
    _dc_saved_projects_count = len(get_projects_list())
    _dc_ek = _exp_key("agr_detailed_cost_exp")
    _enforce_locked_expander_state(_dc_ek, allow_in_edit=False)
    if _wo_any_focus_lock:
        _render_locked_section_bar(
            f"📊 Detailed Estimated Cost for Projects ({format_int(_dc_saved_projects_count)})",
            "locked_bar_agr_detailed_cost_exp",
        )
    else:
        def _on_dc_select_new_project_click() -> None:
            st.session_state[_exp_key("agr_detailed_cost_exp")] = True
            st.session_state["_agr_dc_post_action"] = "open_new_project"

        def _on_dc_close_section_click() -> None:
            # 1. Clear any pending sub-section scroll targets or auto-open flags
            for _sk in (
                "_agr_scroll_target",
                "_agr_scroll_to_wo_gen_form",
                "_agr_pin_wo_mgr_scroll",
                "_agr_dc_post_action",
            ):
                st.session_state.pop(_sk, None)
            st.session_state["_agr_collapse_all_active"] = True
            # 2. Rotate expander_epoch so Streamlit cleanly remounts ALL expanders in Collapsed state
            st.session_state["agr_expander_epoch"] = int(st.session_state.get("agr_expander_epoch", 0)) + 1
            st.session_state[_exp_key("agr_detailed_cost_exp")] = False
            st.session_state[_exp_key("agr_wo_sf_exp")] = False
            st.session_state[_exp_key("agr_hist_exp")] = False
            st.session_state[_exp_key("agr_backup_restore_exp")] = False
            st.session_state[_exp_key("agr_changes_exp")] = False
            # 3. State Synchronization — close all open panels/modals/previews
            st.session_state["wo_manager_expanded"] = False
            st.session_state["prev_wo_manager_expanded"] = False
            st.session_state["wo_package_panel_open"] = False
            st.session_state["agr_projects_mgr_open"] = False
            st.session_state["agr_wo_copy_panel_open"] = False
            st.session_state["agr_wo_mgr_preview_rec"] = None
            st.session_state["show_agr_excel_preview"] = False
            st.session_state["show_cost_plus_modal"] = False
            st.session_state["agr_popup_select_mode"] = False
            st.session_state["_agr_global_prev_exp_states"] = {
                "agr_changes_exp": False,
                "agr_hist_exp": False,
                "agr_wo_sf_exp": False,
                "agr_detailed_cost_exp": False,
                "agr_backup_restore_exp": False,
            }
            # 4. Trigger one-shot force-scroll-to-top after rerender completes
            st.session_state["_agr_scroll_top_nonce"] = int(st.session_state.get("_agr_scroll_top_nonce", 0)) + 1

        dc_exp_kwargs: Dict[str, Any] = {"expanded": False}
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            dc_exp_kwargs["key"] = _dc_ek
            dc_exp_kwargs["on_change"] = _on_locked_expander_change
            dc_exp_kwargs["args"] = (_dc_ek,)
            dc_exp_kwargs["kwargs"] = {"allow_in_edit": False}
        with st.expander(
            f"📊 Detailed Estimated Cost for Projects ({format_int(_dc_saved_projects_count)})",
            **dc_exp_kwargs,
        ):
            if _EXPANDER_SUPPORTS_ON_CHANGE and not st.session_state.get(_dc_ek, False):
                st.caption("💡 Click to view detailed estimated costs grouped by Work Order with subtotals and grand total per project.")
            else:
                with st.container(key="agr_detailed_cost_section"):
                    if not history:
                        st.info("ℹ️ No saved Work Orders yet. Generate or import a Work Order to view detailed estimated costs for projects.")
                    else:
                        dc_rev_history = list(reversed(history))
                        dc_projects = normalize_project_names(
                            get_projects_list() + extract_projects_from_history(history)
                        )
                        dc_proj_options: List[str] = [_PROJECT_FILTER_ALL] + dc_projects
                        if (
                            "agr_detailed_cost_proj_filter" in st.session_state
                            and st.session_state["agr_detailed_cost_proj_filter"] not in dc_proj_options
                        ):
                            st.session_state["agr_detailed_cost_proj_filter"] = _PROJECT_FILTER_ALL

                        _dc_sort_options = [
                            "Newest → Oldest",
                            "Oldest → Newest",
                        ]
                        if (
                            "agr_detailed_cost_sort_order" in st.session_state
                            and st.session_state["agr_detailed_cost_sort_order"] not in _dc_sort_options
                        ):
                            st.session_state["agr_detailed_cost_sort_order"] = _dc_sort_options[0]

                        with st.container(key="agr_dc_top_bar"):
                            dc_flt_col, dc_sort_col, dc_sum_col = st.columns(
                                [0.82, 0.68, 3.20],
                                gap="small",
                                vertical_alignment="bottom",
                            )
                            with dc_flt_col:
                                dc_selected_proj = st.selectbox(
                                    "🔍 Filter by Project:",
                                    options=dc_proj_options,
                                    index=0,
                                    key="agr_detailed_cost_proj_filter",
                                    disabled=_wo_any_focus_lock,
                                )
                            with dc_sort_col:
                                dc_sort_order = st.selectbox(
                                    "📅 Sort by Date:",
                                    options=_dc_sort_options,
                                    index=0,
                                    key="agr_detailed_cost_sort_order",
                                    disabled=_wo_any_focus_lock,
                                )

                        if dc_selected_proj == _PROJECT_FILTER_ALL:
                            dc_filtered_history = list(dc_rev_history)
                        else:
                            _dc_pf_low = dc_selected_proj.strip().lower()
                            dc_filtered_history = [
                                _r for _r in dc_rev_history
                                if str(_r.get("project_site") or "").strip().lower() == _dc_pf_low
                            ]

                        def _dc_wo_sort_key(rec: Dict[str, Any]) -> tuple:
                            if not isinstance(rec, dict):
                                return ("", 0, "")
                            _dt_k = str(rec.get("issue_date") or "").strip()[:10]
                            _segs_k = parse_wo_number_segments(str(rec.get("wo_number") or ""))
                            _ser_k = int(_segs_k[3]) if _segs_k is not None else 0
                            _ts_k = str(rec.get("created_at") or "").strip()
                            return (_dt_k, _ser_k, _ts_k)

                        dc_filtered_history = sorted(
                            dc_filtered_history,
                            key=_dc_wo_sort_key,
                            reverse=(dc_sort_order == _dc_sort_options[0]),
                        )

                        wo_groups: List[Dict[str, Any]] = []
                        _dc_total_items = 0
                        _dc_grand_total = 0.0
                        for _g_idx, h_rec in enumerate(dc_filtered_history, start=1):
                            if not isinstance(h_rec, dict):
                                continue
                            _wo_no = str(h_rec.get("wo_number") or f"WO-{_g_idx}").strip()
                            _wo_proj = str(h_rec.get("project_site") or "—").strip() or "—"
                            _wo_dt = str(h_rec.get("issue_date") or "—").strip() or "—"
                            _wo_loc = str(h_rec.get("location") or "").strip()
                            _wo_type_raw = str(h_rec.get("type") or h_rec.get("classification") or "").strip()
                            _wo_type = "" if _wo_type_raw == _WO_TYPE_NONE_OPTION else _wo_type_raw
                            _wo_dur = str(h_rec.get("duration") or "").strip()
                            _wo_items_clean: List[Dict[str, Any]] = []
                            _wo_subtotal = 0.0
                            for it in (h_rec.get("items") or []):
                                if not isinstance(it, dict):
                                    continue
                                _q = round(clean_float(it.get("W.O Qty", 0.0)), 2)
                                _up = round(clean_float(it.get("Unit_Price", 0.0)), 2)
                                _tp = round(clean_float(it.get("Total_Price", round(_q * _up, 2))), 2)
                                _wo_subtotal = round(_wo_subtotal + _tp, 2)
                                _wo_items_clean.append(
                                    {
                                        "Item": clean_cell_str(it.get("Item_Code", "")) or "—",
                                        "Description": clean_cell_str(it.get("Description", "")) or "—",
                                        "Unit": clean_cell_str(it.get("Unit", "")) or "—",
                                        "Rate Type": clean_cell_str(it.get("Rate_Type", "")) or "—",
                                        "Qty": _q,
                                        "Unit Price": _up,
                                        "Estimated Cost": _tp,
                                    }
                                )
                            if _wo_items_clean:
                                _dc_total_items += len(_wo_items_clean)
                                _dc_grand_total = round(_dc_grand_total + _wo_subtotal, 2)
                                wo_groups.append(
                                    {
                                        "wo_number": _wo_no,
                                        "project_site": _wo_proj,
                                        "issue_date": _wo_dt,
                                        "location": _wo_loc,
                                        "type": _wo_type,
                                        "duration": _wo_dur,
                                        "items": _wo_items_clean,
                                        "subtotal": _wo_subtotal,
                                    }
                                )

                        _dc_scope_lbl = (
                            html.escape(dc_selected_proj)
                            if dc_selected_proj != _PROJECT_FILTER_ALL
                            else "All Projects"
                        )
                        if dc_selected_proj != _PROJECT_FILTER_ALL:
                            _dc_contractor_raw = get_project_contractor(dc_selected_proj)
                            if not _dc_contractor_raw:
                                for _r_c in dc_filtered_history:
                                    _c_fb = str(_r_c.get("contractor") or "").strip() if isinstance(_r_c, dict) else ""
                                    if _c_fb:
                                        _dc_contractor_raw = _c_fb
                                        break
                            _dc_contractor_lbl = html.escape(_dc_contractor_raw) if _dc_contractor_raw else "—"
                            _dc_eff_afe = get_project_afe(dc_selected_proj)
                            _dc_afe_title = f"Project AFE — {dc_selected_proj}"
                        else:
                            _dc_all_contractors: List[str] = []
                            _dc_seen_c: set[str] = set()
                            for _p_c in dc_projects:
                                _pc_val = get_project_contractor(_p_c)
                                if _pc_val and _pc_val.lower() not in _dc_seen_c:
                                    _dc_seen_c.add(_pc_val.lower())
                                    _dc_all_contractors.append(_pc_val)
                            for _r_c in dc_filtered_history:
                                _rc_val = str(_r_c.get("contractor") or "").strip() if isinstance(_r_c, dict) else ""
                                if _rc_val and _rc_val.lower() not in _dc_seen_c:
                                    _dc_seen_c.add(_rc_val.lower())
                                    _dc_all_contractors.append(_rc_val)
                            if len(_dc_all_contractors) == 1:
                                _dc_contractor_lbl = html.escape(_dc_all_contractors[0])
                            elif len(_dc_all_contractors) > 1:
                                _dc_contractor_lbl = f"All Contractors ({len(_dc_all_contractors)})"
                            else:
                                _dc_contractor_lbl = "—"
                            _dc_all_afe_vals = [
                                _v for _v in (get_project_afe(_p_a) for _p_a in dc_projects)
                                if _v is not None
                            ]
                            _dc_eff_afe = sum(_dc_all_afe_vals) if _dc_all_afe_vals else None
                            _dc_afe_title = "Total Projects AFE (All Projects)"

                        with dc_sum_col:
                            st.markdown(
                                f'<div class="dc-summary-pill" dir="auto">'
                                f'<span>🏗️ Project: <strong>{_dc_scope_lbl}</strong></span>'
                                f'<span>🏢 Contractor: <strong>{_dc_contractor_lbl}</strong></span>'
                                f'<span>📄 Work Orders: <strong>{format_int(len(wo_groups))}</strong></span>'
                                f'<span>📦 Items: <strong>{format_int(_dc_total_items)}</strong></span>'
                                f'<span>💰 Total Cost: <strong>{format_num(_dc_grand_total)} EGP</strong></span>'
                                f'</div>',
                                unsafe_allow_html=True,
                            )

                        # Distinct Project AFE Panel
                        _dc_afe_disp = (
                            f"{format_afe_value(_dc_eff_afe)} EGP"
                            if _dc_eff_afe is not None
                            else "غير محدد"
                        )
                        _dc_afe_val_clr = "#fde68a" if _dc_eff_afe is not None else "#cbd5e1"
                        st.markdown(
                            f'<div dir="auto" style="display:flex; align-items:center; justify-content:space-between; '
                            f'flex-wrap:wrap; gap:10px; padding:9px 14px; margin:8px 0 8px 0; border-radius:10px; '
                            f'background:linear-gradient(135deg, rgba(120, 53, 15, 0.42) 0%, rgba(15, 23, 42, 0.88) 70%, rgba(30, 58, 138, 0.32) 100%); '
                            f'border:1.5px solid rgba(251, 191, 36, 0.65); '
                            f'box-shadow:0 4px 14px rgba(180, 83, 9, 0.22);">'
                            f'<div style="font-size:0.93rem; font-weight:900; color:#fef3c7;">'
                            f'💰 {html.escape(_dc_afe_title)} <span style="color:#fde68a; font-weight:700;">(ميزانية المشروع)</span>'
                            f'</div>'
                            f'<div dir="ltr" style="font-size:1.06rem; font-weight:900; color:{_dc_afe_val_clr}; '
                            f'font-variant-numeric:tabular-nums; padding:3px 12px; border-radius:8px; '
                            f'background:rgba(15, 23, 42, 0.72); border:1px solid rgba(251, 191, 36, 0.55);">'
                            f'{html.escape(_dc_afe_disp)}'
                            f'</div>'
                            f'</div>',
                            unsafe_allow_html=True,
                        )

                        if wo_groups:
                            tbody_parts: List[str] = []
                            for _grp_i, grp in enumerate(wo_groups):
                                _g_wo_esc = html.escape(grp["wo_number"])
                                _g_proj_esc = html.escape(grp["project_site"])
                                _g_dt_raw = str(grp.get("issue_date") or "").strip()
                                _g_dt_esc = html.escape(_g_dt_raw[:10] if len(_g_dt_raw) >= 10 and _g_dt_raw[4:5] == "-" else (_g_dt_raw or "—"))
                                _g_loc_esc = html.escape(str(grp.get("location") or "").strip() or "—")
                                _g_type_raw = str(grp.get("type") or grp.get("classification") or "").strip()
                                _g_type_esc = html.escape("—" if (not _g_type_raw or _g_type_raw == _WO_TYPE_NONE_OPTION) else _g_type_raw)
                                _g_dur_esc = html.escape(str(grp.get("duration") or "").strip() or "—")
                                for it_row in grp["items"]:
                                    tbody_parts.append(
                                        '<tr class="dc-item-row">'
                                        f'<td class="dc-center" dir="ltr"><strong>{_g_wo_esc}</strong></td>'
                                        f'<td class="dc-center" dir="ltr">{_g_dt_esc}</td>'
                                        f'<td class="dc-loc" dir="auto">{_g_loc_esc}</td>'
                                        f'<td class="dc-center" dir="auto">{_g_type_esc}</td>'
                                        f'<td class="dc-center" dir="ltr">{_g_dur_esc}</td>'
                                        f'<td class="dc-center" dir="auto">{html.escape(it_row["Item"])}</td>'
                                        f'<td class="dc-desc" dir="auto">{html.escape(it_row["Description"])}</td>'
                                        f'<td class="dc-center" dir="auto">{html.escape(it_row["Unit"])}</td>'
                                        f'<td class="dc-center" dir="auto">{html.escape(it_row["Rate Type"])}</td>'
                                        f'<td class="dc-num">{format_num(it_row["Qty"])}</td>'
                                        f'<td class="dc-num">{format_num(it_row["Unit Price"])}</td>'
                                        f'<td class="dc-num">{format_num(it_row["Estimated Cost"])}</td>'
                                        '</tr>'
                                    )
                                # Per-Work-Order Subtotal Row
                                _sub_label = (
                                    f"Subtotal — {_g_wo_esc} ({_g_proj_esc})"
                                    if dc_selected_proj == _PROJECT_FILTER_ALL
                                    else f"Subtotal — {_g_wo_esc}"
                                )
                                tbody_parts.append(
                                    '<tr class="dc-subtotal-row">'
                                    f'<td colspan="11" dir="auto" style="text-align:right;">📌 {_sub_label} — Estimated Cost:</td>'
                                    f'<td class="dc-num">{format_num(grp["subtotal"])} EGP</td>'
                                    '</tr>'
                                )
                                # Visual Separator Row between Work Order groups
                                if _grp_i < len(wo_groups) - 1:
                                    tbody_parts.append(
                                        '<tr class="dc-sep-row"><td colspan="12"></td></tr>'
                                    )

                            _grand_lbl = (
                                f"Total Cost ({_dc_scope_lbl} — {format_int(len(wo_groups))} Work Order{'s' if len(wo_groups) != 1 else ''})"
                            )
                            table_html = (
                                '<div class="dc-cost-table-wrap">'
                                '<table class="dc-cost-table">'
                                '<thead><tr>'
                                '<th>Work Order Number</th>'
                                '<th>Issued Date</th>'
                                '<th>Location</th>'
                                '<th>Type</th>'
                                '<th>Duration</th>'
                                '<th>Item</th>'
                                '<th>Description</th>'
                                '<th>Unit</th>'
                                '<th>Rate Type</th>'
                                '<th>Qty</th>'
                                '<th>Unit Price (EGP)</th>'
                                '<th>Estimated Cost (EGP)</th>'
                                '</tr></thead>'
                                f'<tbody>{"".join(tbody_parts)}</tbody>'
                                '<tfoot><tr class="dc-grand-total-row">'
                                f'<td colspan="11" dir="auto" style="text-align:right;">💰 {_grand_lbl}:</td>'
                                f'<td class="dc-num">{format_num(_dc_grand_total)} EGP</td>'
                                '</tr></tfoot>'
                                '</table></div>'
                            )
                            st.markdown(table_html, unsafe_allow_html=True)

                            # Clear Bottom Bar: Difference between Project AFE and Total Cost
                            if _dc_eff_afe is not None:
                                _dc_afe_diff = round(float(_dc_eff_afe) - float(_dc_grand_total), 2)
                                _dc_is_surplus = _dc_afe_diff >= 0.0
                                _diff_bg = (
                                    "linear-gradient(135deg, #162626 0%, #141e2e 100%)"
                                    if _dc_is_surplus
                                    else "linear-gradient(135deg, #221d26 0%, #171c28 100%)"
                                )
                                _diff_bdr = (
                                    "1.5px solid rgba(110, 185, 148, 0.42)"
                                    if _dc_is_surplus
                                    else "1.5px solid rgba(196, 126, 134, 0.45)"
                                )
                                _diff_clr = "#a7f3d0" if _dc_is_surplus else "#dfb8bc"
                                _diff_icon = "✅" if _dc_is_surplus else "⚠️"
                                _diff_status = "Remaining Balance (المتبقي من الـ AFE)" if _dc_is_surplus else "Over Budget (تجاوز الـ AFE)"
                                _diff_sign = "+" if _dc_afe_diff > 0 else ("-" if _dc_afe_diff < 0 else "")
                                _diff_val_str = f"{_diff_sign}{format_num(abs(_dc_afe_diff))} EGP"
                                st.markdown(
                                    f'<div dir="auto" style="display:flex; align-items:center; justify-content:space-between; '
                                    f'flex-wrap:wrap; gap:12px; padding:10px 16px; margin-top:8px; border-radius:10px; '
                                    f'background:{_diff_bg}; border:{_diff_bdr}; '
                                    f'box-shadow:0 4px 14px rgba(2, 6, 23, 0.28);">'
                                    f'<div style="font-size:0.95rem; font-weight:800; color:#e2e8f0;">'
                                    f'{_diff_icon} <span style="color:{_diff_clr};">{_diff_status}</span>'
                                    f'</div>'
                                    f'<div dir="ltr" style="flex:1 1 auto; text-align:center; font-size:1.02rem; font-weight:800; '
                                    f'color:#cbd5e1; font-variant-numeric:tabular-nums;">'
                                    f'AFE: <strong style="color:#e7d3b8;">{format_afe_value(_dc_eff_afe)}</strong>'
                                    f' &nbsp;−&nbsp; Total Cost: <strong style="color:#bae6fd;">{format_num(_dc_grand_total)}</strong>'
                                    f'</div>'
                                    f'<div dir="ltr" style="font-size:1.04rem; font-weight:800; color:{_diff_clr}; '
                                    f'font-variant-numeric:tabular-nums; padding:3px 12px; border-radius:8px; '
                                    f'background:rgba(15, 23, 42, 0.65); border:1px solid {"rgba(110, 185, 148, 0.40)" if _dc_is_surplus else "rgba(196, 126, 134, 0.40)"};">'
                                    f'{_diff_val_str}</div>'
                                    f'</div>',
                                    unsafe_allow_html=True,
                                )
                                if not _dc_is_surplus:
                                    st.markdown(
                                        f'<div dir="ltr" style="margin-top:6px; padding:8px 14px; border-radius:8px; '
                                        f'background:rgba(34, 29, 38, 0.86); border:1px solid rgba(196, 126, 134, 0.38); '
                                        f'color:#e2d4d6; font-size:0.90rem; font-weight:700; text-align:left; '
                                        f'font-variant-numeric:tabular-nums;">'
                                        f'⚠️ Over Budget: Total Cost exceeds Project AFE by '
                                        f'<strong style="color:#e7d3b8;">{format_num(abs(_dc_afe_diff))} EGP</strong>.'
                                        f'</div>',
                                        unsafe_allow_html=True,
                                    )
                            else:
                                st.markdown(
                                    f'<div dir="auto" style="display:flex; align-items:center; justify-content:space-between; '
                                    f'flex-wrap:wrap; gap:10px; padding:10px 16px; margin-top:8px; border-radius:10px; '
                                    f'background:rgba(30, 41, 59, 0.78); border:1.5px solid rgba(148, 163, 184, 0.45);">'
                                    f'<div style="font-size:0.92rem; font-weight:800; color:#e2e8f0;">'
                                    f'ℹ️ AFE − Total Cost (الفرق بين الميزانية والتكلفة الإجمالية)</div>'
                                    f'<div style="font-size:0.92rem; font-weight:800; color:#cbd5e1;">'
                                    f'AFE غير محدد — يرجى تحديد قيمة AFE للمشروع من «إدارة أسماء المشاريع»</div>'
                                    f'</div>',
                                    unsafe_allow_html=True,
                                )

                            # Bottom Export Action Buttons (Download Excel & Download PDF)
                            _dc_scope_raw = (
                                dc_selected_proj
                                if dc_selected_proj != _PROJECT_FILTER_ALL
                                else "All Projects"
                            )
                            _dc_contractor_plain = (
                                _dc_contractor_raw
                                if (dc_selected_proj != _PROJECT_FILTER_ALL and _dc_contractor_raw)
                                else (
                                    _dc_all_contractors[0]
                                    if (dc_selected_proj == _PROJECT_FILTER_ALL and len(_dc_all_contractors) == 1)
                                    else (
                                        f"All Contractors ({len(_dc_all_contractors)})"
                                        if (dc_selected_proj == _PROJECT_FILTER_ALL and len(_dc_all_contractors) > 1)
                                        else "—"
                                    )
                                )
                            )
                            _dc_unique_locs: List[str] = []
                            _dc_seen_locs: set[str] = set()
                            for _g_loc in wo_groups:
                                _loc_v = str(_g_loc.get("location") or "").strip()
                                if _loc_v and _loc_v.lower() not in _dc_seen_locs:
                                    _dc_seen_locs.add(_loc_v.lower())
                                    _dc_unique_locs.append(_loc_v)
                            _dc_location_label = " | ".join(_dc_unique_locs) if _dc_unique_locs else "—"

                            _dc_safe_scope = re.sub(r"[^A-Za-z0-9_\-]+", "_", _dc_scope_raw).strip("_") or "All_Projects"
                            _dc_xlsx_fn = f"Detailed_Estimated_Cost_{_dc_safe_scope}.xlsx"
                            _dc_pdf_fn = f"Detailed_Estimated_Cost_{_dc_safe_scope}.pdf"
                            _dc_xlsx_bytes = export_detailed_cost_to_excel(
                                scope_label=_dc_scope_raw,
                                contractor_label=_dc_contractor_plain,
                                wo_groups=wo_groups,
                                grand_total=_dc_grand_total,
                                afe_value=_dc_eff_afe,
                                afe_title=_dc_afe_title,
                                is_all_projects=(dc_selected_proj == _PROJECT_FILTER_ALL),
                                location_label=_dc_location_label,
                            )
                            _dc_pdf_bytes = export_detailed_cost_to_pdf(
                                scope_label=_dc_scope_raw,
                                contractor_label=_dc_contractor_plain,
                                wo_groups=wo_groups,
                                grand_total=_dc_grand_total,
                                afe_value=_dc_eff_afe,
                                afe_title=_dc_afe_title,
                                is_all_projects=(dc_selected_proj == _PROJECT_FILTER_ALL),
                                location_label=_dc_location_label,
                            )
                            st.markdown('<div style="height:10px;"></div>', unsafe_allow_html=True)
                            _dc_dl_c1, _dc_dl_c2, _dc_dl_c3, _dc_dl_c4, _dc_dl_sp = st.columns(
                                [1.05, 1.05, 1.25, 0.85, 0.80],
                                gap="small",
                                vertical_alignment="center",
                            )
                            with _dc_dl_c1:
                                if st.download_button(
                                    label="📥 Download Excel",
                                    data=_dc_xlsx_bytes,
                                    file_name=_dc_xlsx_fn,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="agr_dc_dl_excel_btn",
                                    **_BTN_STRETCH_KWARGS,
                                ):
                                    show_success_banner(f"تم تصدير ملف الإكسل ({_dc_xlsx_fn}) بنجاح", scope="screen")
                            with _dc_dl_c2:
                                if st.download_button(
                                    label="📄 Download PDF",
                                    data=_dc_pdf_bytes,
                                    file_name=_dc_pdf_fn,
                                    mime="application/pdf",
                                    key="agr_dc_dl_pdf_btn",
                                    **_BTN_STRETCH_KWARGS,
                                ):
                                    show_success_banner(f"تم تصدير ملف الـ PDF ({_dc_pdf_fn}) بنجاح", scope="screen")
                            with _dc_dl_c3:
                                st.button(
                                    "📂 Select New Project",
                                    key="agr_dc_open_new_proj_btn",
                                    on_click=_on_dc_select_new_project_click,
                                    **_BTN_STRETCH_KWARGS,
                                )
                            with _dc_dl_c4:
                                st.button(
                                    "✖ Close",
                                    key="agr_dc_close_btn",
                                    on_click=_on_dc_close_section_click,
                                    **_BTN_STRETCH_KWARGS,
                                )
                        else:
                            st.info("ℹ️ No line items found for the selected Project.")
                            st.markdown('<div style="height:6px;"></div>', unsafe_allow_html=True)
                            _dc_em_c1, _dc_em_c2, _dc_em_sp = st.columns(
                                [1.25, 0.85, 2.90],
                                gap="small",
                                vertical_alignment="center",
                            )
                            with _dc_em_c1:
                                st.button(
                                    "📂 Select New Project",
                                    key="agr_dc_open_new_proj_btn",
                                    on_click=_on_dc_select_new_project_click,
                                    **_BTN_STRETCH_KWARGS,
                                )
                            with _dc_em_c2:
                                st.button(
                                    "✖ Close",
                                    key="agr_dc_close_btn",
                                    on_click=_on_dc_close_section_click,
                                    **_BTN_STRETCH_KWARGS,
                                )

        _dc_post_action = st.session_state.pop("_agr_dc_post_action", None)
        if _dc_post_action in ("open_new_project", "close"):
            _dc_scroll_nonce = time.time_ns()
            _dc_should_open_dd = "true" if _dc_post_action == "open_new_project" else "false"
            _dc_should_collapse = "true" if _dc_post_action == "close" else "false"
            render_html_iframe(
                f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- dc-action:{_dc_post_action}:{_dc_scroll_nonce} --><script>
                (function() {{
                  try {{
                    var pWin = window.parent || window;
                    var pDoc = (pWin && pWin.document) ? pWin.document : document;
                    if (pWin && typeof pWin.__agrCancelExpAutoScroll === 'function') {{
                      pWin.__agrCancelExpAutoScroll();
                    }}
                    var shouldOpenDropdown = {_dc_should_open_dd};
                    var shouldCollapse = {_dc_should_collapse};
                    var dropdownOpened = false;

                    function findDcExpander() {{
                      var el = pDoc.querySelector('[class*="st-key-agr_detailed_cost_exp"]');
                      var el = pDoc.querySelector('[class*="st-key-agr_wo_sf_exp"]');
                      if (el) return el;
                      var allExp = pDoc.querySelectorAll('[data-testid="stExpander"]');
                      for (var i = 0; i < allExp.length; i++) {{
                        if ((allExp[i].textContent || '').indexOf('Detailed Estimated Cost for Projects') !== -1) {{
                          return allExp[i];
                        }}
                      }}
                      return null;
                    }}

                    function findActiveScroller() {{
                      var candidates = [
                        pDoc.querySelector('section[data-testid="stMain"]'),
                        pDoc.querySelector('[data-testid="stAppViewContainer"]'),
                        pDoc.scrollingElement,
                        pDoc.documentElement
                      ];
                      for (var i = 0; i < candidates.length; i++) {{
                        if (candidates[i] && candidates[i].scrollTop > 0) return candidates[i];
                      }}
                      for (var j = 0; j < candidates.length; j++) {{
                        if (candidates[j] && candidates[j].scrollHeight > candidates[j].clientHeight + 5) return candidates[j];
                      }}
                      return pDoc.scrollingElement || pDoc.documentElement;
                    }}

                    function scrollElToTop(targetEl, smooth) {{
                      var headerEl = pDoc.querySelector('header[data-testid="stHeader"]');
                      var headerH = (headerEl && headerEl.getBoundingClientRect) ? headerEl.getBoundingClientRect().height : 0;
                      var scroller = findActiveScroller();
                      if (!targetEl) {{
                        if (scroller) {{
                          scroller.scrollTo({{ top: 0, behavior: smooth ? 'smooth' : 'auto' }});
                        }} else {{
                          pWin.scrollTo({{ top: 0, behavior: smooth ? 'smooth' : 'auto' }});
                        }}
                        return;
                      }}
                      if (scroller && scroller.scrollHeight > scroller.clientHeight + 5) {{
                        var sRect = scroller.getBoundingClientRect();
                        var eRect = targetEl.getBoundingClientRect();
                        var topOffset = (headerH > 0 && sRect.top < headerH) ? (headerH + 6) : 6;
                        var targetTop = scroller.scrollTop + (eRect.top - sRect.top) - topOffset;
                        scroller.scrollTo({{ top: Math.max(0, targetTop), behavior: smooth ? 'smooth' : 'auto' }});
                      }} else {{
                        targetEl.scrollIntoView({{ behavior: smooth ? 'smooth' : 'auto', block: 'start' }});
                      }}
                    }}

                    function scrollDcHeaderToTop(smooth) {{
                      var expWrap = findDcExpander();
                      if (!expWrap) return;
                      var headerTarget = expWrap.querySelector('summary') || expWrap;
                      scrollElToTop(headerTarget, smooth);
                    }}

                    function scrollRootHeaderToTop() {{
                      // Clear any stale URL hash pointing to a sub-section
                      try {{
                        if (pWin.location && pWin.location.hash && pWin.history && pWin.history.replaceState) {{
                          pWin.history.replaceState(null, '', pWin.location.pathname + pWin.location.search);
                        }}
                      }} catch (e) {{}}

                      // Blur focused button/summary so browser scroll-anchoring cannot pull back down
                      try {{
                        if (pDoc.activeElement && pDoc.activeElement !== pDoc.body && pDoc.activeElement.blur) {{
                          pDoc.activeElement.blur();
                        }}
                      }} catch (e) {{}}

                      // Instant scroll to top across all candidate scroll containers (no smooth-scroll bounce)
                      var containers = [
                        pDoc.querySelector('section[data-testid="stMain"]'),
                        pDoc.querySelector('[data-testid="stAppViewContainer"]'),
                        pDoc.scrollingElement,
                        pDoc.documentElement,
                        pDoc.body
                      ];
                      for (var c = 0; c < containers.length; c++) {{
                        var sc = containers[c];
                        if (!sc) continue;
                        try {{
                          if (sc.scrollTo) sc.scrollTo({{ top: 0, behavior: 'instant' }});
                          sc.scrollTop = 0;
                        }} catch (e) {{}}
                      }}
                      try {{ pWin.scrollTo({{ top: 0, behavior: 'instant' }}); }} catch (e) {{
                        try {{ pWin.scrollTo(0, 0); }} catch (e2) {{}}
                      }}

                      // Verify root header anchor alignment if offset below top
                      var rootHdr = pDoc.getElementById('agr-root-header')
                        || pDoc.querySelector('.agr-app-header');
                      if (rootHdr) {{
                        var rRect = rootHdr.getBoundingClientRect();
                        if (rRect.top < 0 || rRect.top > 140) {{
                          scrollElToTop(rootHdr, false);
                        }}
                      }}
                    }}

                    function ensureAllCollapsed() {{
                      if (!shouldCollapse) return;
                      var allExp = pDoc.querySelectorAll('[data-testid="stExpander"]');
                      for (var i = 0; i < allExp.length; i++) {{
                        var details = allExp[i].querySelector('details');
                        var summary = allExp[i].querySelector('summary');
                        if (details && details.hasAttribute('open') && summary) {{
                          summary.click();
                        }}
                      }}
                    }}

                    function openProjectFilterDropdown() {{
                      if (!shouldOpenDropdown || dropdownOpened) return;
                      var projWrap = pDoc.querySelector('.st-key-agr_detailed_cost_proj_filter');
                      if (!projWrap) return;
                      var selectRoot = projWrap.querySelector('[data-baseweb="select"]');
                      var combobox = projWrap.querySelector('input[role="combobox"]')
                        || projWrap.querySelector('[role="combobox"]');
                      var clickable = (selectRoot && selectRoot.firstElementChild) || combobox || selectRoot;
                      if (!clickable) return;

                      var alreadyOpen = (combobox && combobox.getAttribute('aria-expanded') === 'true')
                        || !!pDoc.querySelector('[data-baseweb="popover"] [role="listbox"]');
                      if (alreadyOpen) {{
                        dropdownOpened = true;
                        return;
                      }}

                      try {{
                        if (combobox && combobox.focus) {{
                          combobox.focus({{ preventScroll: true }});
                        }}
                      }} catch (e) {{}}

                      try {{
                        clickable.dispatchEvent(new MouseEvent('mousedown', {{ bubbles: true, cancelable: true, view: pWin }}));
                        clickable.click();
                      }} catch (e) {{}}

                      setTimeout(function() {{
                        var isOpenNow = (combobox && combobox.getAttribute('aria-expanded') === 'true')
                          || !!pDoc.querySelector('[data-baseweb="popover"] [role="listbox"]');
                        if (isOpenNow) {{
                          dropdownOpened = true;
                        }} else if (combobox) {{
                          try {{
                            combobox.focus({{ preventScroll: true }});
                            combobox.dispatchEvent(new KeyboardEvent('keydown', {{ key: 'ArrowDown', code: 'ArrowDown', keyCode: 40, which: 40, bubbles: true }}));
                            dropdownOpened = true;
                          }} catch (e) {{}}
                        }}
                      }}, 80);
                    }}

                    if (shouldCollapse) {{
                      // Activate global collapse guard so onExpand auto-scroll cannot override or bounce
                      pWin.__agrCollapseAllGuardUntil = Date.now() + 1800;
                      if (typeof pWin.__agrCancelExpAutoScroll === 'function') {{
                        pWin.__agrCancelExpAutoScroll();
                      }}
                      var runCollapseThenScroll = function() {{
                        ensureAllCollapsed();
                        if (pWin && pWin.requestAnimationFrame) {{
                          pWin.requestAnimationFrame(function() {{
                            pWin.requestAnimationFrame(function() {{
                              scrollRootHeaderToTop();
                            }});
                          }});
                        }} else {{
                          scrollRootHeaderToTop();
                        }}
                      }};
                      runCollapseThenScroll();
                      setTimeout(runCollapseThenScroll, 180);
                      setTimeout(runCollapseThenScroll, 420);
                    }} else if (shouldOpenDropdown) {{
                      setTimeout(function() {{ scrollDcHeaderToTop(true); }}, 60);
                      setTimeout(function() {{ scrollDcHeaderToTop(false); openProjectFilterDropdown(); }}, 380);
                      setTimeout(function() {{ openProjectFilterDropdown(); }}, 650);
                    }}
                  }} catch (e) {{}}
                }})();
                </script></body></html>""",
                height=1,
                hidden=True,
            )

    # ── 8. Standalone Collapsible Section (Last Section): Backup and Restore Work Orders (JSON) ──
    _bk_ek = _exp_key("agr_backup_restore_exp")
    _enforce_locked_expander_state(_bk_ek, allow_in_edit=False)
    if _wo_any_focus_lock:
        _render_locked_section_bar(
            "💼 Backup and Restore Work Order Packages \\delete options",
            "locked_bar_agr_backup_restore_exp",
        )
    else:
        bk_exp_kwargs: Dict[str, Any] = {"expanded": False}
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            bk_exp_kwargs["key"] = _bk_ek
            bk_exp_kwargs["on_change"] = _on_locked_expander_change
            bk_exp_kwargs["args"] = (_bk_ek,)
            bk_exp_kwargs["kwargs"] = {"allow_in_edit": False}
        with st.expander(
            "💼 Backup and Restore Work Order Packages \\delete options",
            **bk_exp_kwargs,
        ):
            if _EXPANDER_SUPPORTS_ON_CHANGE and not st.session_state.get(_bk_ek, False):
                st.caption("💡 Click to export a JSON backup of your Work Orders & Projects or import/restore an existing backup file.")
            else:
                cur_projs_bk = get_projects_list()
                bk_bytes = build_wo_backup_json(history, cur_projs_bk)
                bk_date = datetime.date.today().strftime("%Y-%m-%d")

                restore_uploader_ver = int(st.session_state.get("agr_wo_mgr_restore_uploader_ver", 0))
                restore_uploader_key = (
                    "agr_wo_mgr_restore_uploader"
                    if restore_uploader_ver == 0
                    else f"agr_wo_mgr_restore_uploader_{restore_uploader_ver}"
                )

                # ── Panel 1 Heading (Centered Yellow) + Backup and Restore Work Orders Panel ──
                st.markdown(
                    '<div dir="ltr" style="text-align:center; font-size:1.02rem; font-weight:900; '
                    'color:#FACC15; margin:2px 0 6px 0; line-height:1.35; letter-spacing:0.01em;">'
                    'Backup and Restore Work Orders'
                    '</div>',
                    unsafe_allow_html=True,
                )
                with st.container(key="agr_wo_backup_restore_card"):
                    bk_c1, bk_c2 = st.columns([1.25, 1.95], gap="small", vertical_alignment="bottom")
                    with bk_c1:
                        st.markdown(
                            '<div class="bk-col-lbl" dir="auto">📤 Export Work Orders</div>',
                            unsafe_allow_html=True,
                        )
                        if st.download_button(
                            label=f"💾 Export Work Orders ({len(history)} W.O • {len(cur_projs_bk)} Proj)",
                            data=bk_bytes,
                            file_name=f"Petromaint_WO_Backup_{bk_date}.json",
                            mime="application/json",
                            key="agr_wo_mgr_backup_dl_btn",
                            disabled=(_wo_any_focus_lock or (len(history) == 0 and len(cur_projs_bk) == 0)),
                            **_BTN_STRETCH_KWARGS,
                        ):
                            show_success_banner("تم تصدير ملف النسخة الاحتياطية (JSON) بنجاح", scope="screen")
                    with bk_c2:
                        st.markdown(
                            '<div class="bk-col-lbl" dir="auto">📥 Import Work Orders</div>',
                            unsafe_allow_html=True,
                        )
                        restored_file = st.file_uploader(
                            "Import Work Orders",
                            type=["json"],
                            key=restore_uploader_key,
                            disabled=_wo_any_focus_lock,
                            label_visibility="collapsed",
                        )

                    if restored_file is None:
                        st.session_state["_agr_last_uploaded_json_token"] = ""
                    else:
                        _cur_json_upload_token = f"{restore_uploader_key}:{restored_file.name}:{restored_file.size}"
                        if st.session_state.get("_agr_last_uploaded_json_token") != _cur_json_upload_token:
                            st.session_state["_agr_last_uploaded_json_token"] = _cur_json_upload_token
                            play_warning_sound(force=True)
                        parsed_recs, parsed_projs, parsed_afes, parse_err = parse_wo_backup_json_with_projects_and_afes(
                            restored_file.getvalue()
                        )
                        if parse_err:
                            st.error(f"⚠️ {parse_err}")
                        else:
                            _safe_fname = html.escape(str(restored_file.name or "backup.json"))
                            st.markdown(
                                f'<div class="bk-upload-summary" dir="auto">'
                                f'<span>📄 Ready to import: <strong>{_safe_fname}</strong></span>'
                                f'<span>📦 {len(parsed_recs)} Work Order(s) • 🏗️ {len(parsed_projs)} Project(s)</span>'
                                f'</div>',
                                unsafe_allow_html=True,
                            )
                            rc1, rc2 = st.columns(2, gap="small", vertical_alignment="center")
                            with rc1:
                                btn_merge_backup = st.button(
                                    "🔀 Merge Backup",
                                    key="agr_wo_mgr_restore_merge_btn",
                                    type="primary",
                                    disabled=_wo_any_focus_lock,
                                    help="Keep existing Work Orders & Projects. If a Work Order has the same number, the existing one is archived as '- Old 1' and the imported one takes the active number.",
                                    **_BTN_STRETCH_KWARGS,
                                )
                            with rc2:
                                btn_replace_backup = st.button(
                                    "♻️ Replace All",
                                    key="agr_wo_mgr_restore_replace_btn",
                                    disabled=_wo_any_focus_lock,
                                    help="Overwrite all currently saved Work Orders & Projects on this device with the uploaded JSON backup.",
                                    **_BTN_STRETCH_KWARGS,
                                )

                            if btn_merge_backup or btn_replace_backup:
                                if _wo_any_focus_lock:
                                    _trigger_wo_workflow_lock_rule03()
                                    st.rerun()
                                st.session_state["agr_wo_mgr_pending_import"] = {
                                    "mode": "replace" if btn_replace_backup else "merge",
                                    "parsed_recs": parsed_recs,
                                    "parsed_projs": parsed_projs,
                                    "parsed_afes": parsed_afes,
                                    "file_name": str(restored_file.name or "backup.json"),
                                    "uploader_ver": restore_uploader_ver,
                                }
                                st.session_state["play_import_confirm_beep"] = True
                                st.rerun()

                # ── Vertical Separation (1–2 lines) + Centered Yellow Deletion Section Heading ──
                st.markdown(
                    '<div style="height:26px;" aria-hidden="true"></div>'
                    '<div dir="ltr" style="text-align:center; font-size:1.02rem; font-weight:900; '
                    'color:#FACC15; margin:0 0 6px 0; line-height:1.35; letter-spacing:0.01em;">'
                    'Delete Work Orders, Projects Name, and AFE'
                    '</div>',
                    unsafe_allow_html=True,
                )

                # ── Panel 2: Independent Delete Options Panel (LTR) ──
                _cur_afes_bk = get_projects_afe_map()
                _has_any_wo_to_del = len(history) > 0
                _has_any_all_to_del = (
                    (len(history) > 0)
                    or (len(cur_projs_bk) > 0)
                    or (len(_cur_afes_bk) > 0)
                )
                with st.container(key="agr_wo_data_purge_card"):
                    st.markdown(
                        '<div class="purge-card-title" dir="ltr">'
                        'Delete Options'
                        '</div>',
                        unsafe_allow_html=True,
                    )
                    dz_c1, dz_c2 = st.columns(2, gap="small", vertical_alignment="center")
                    with dz_c1:
                        if st.button(
                            "🗑️ Delete Work Orders",
                            key="agr_wo_reset_wos_only_btn",
                            disabled=(_wo_any_focus_lock or (not _has_any_wo_to_del)),
                            help=(
                                "No saved Work Orders to delete"
                                if not _has_any_wo_to_del
                                else "Delete all saved Work Orders on this device while preserving Projects Name, AFE, and Contractors"
                            ),
                            **_BTN_STRETCH_KWARGS,
                        ):
                            if _wo_any_focus_lock:
                                _trigger_wo_workflow_lock_rule03()
                                st.rerun()
                            st.session_state["agr_wo_mgr_pending_reset_mode"] = "wos_only"
                            st.session_state["play_reset_confirm_beep"] = True
                            st.session_state.pop("wo_reset_confirm_phrase_input", None)
                            st.rerun()
                    with dz_c2:
                        if st.button(
                            "💣 Delete All (Work Orders, Project Name, and AFE)",
                            key="agr_wo_reset_full_btn",
                            disabled=(_wo_any_focus_lock or (not _has_any_all_to_del)),
                            help=(
                                "No saved Work Orders, Project Names, or AFE data to delete"
                                if not _has_any_all_to_del
                                else "Delete all saved Work Orders, Projects Name, AFE, and Contractors on this device to start fresh"
                            ),
                            **_BTN_STRETCH_KWARGS,
                        ):
                            if _wo_any_focus_lock:
                                _trigger_wo_workflow_lock_rule03()
                                st.rerun()
                            st.session_state["agr_wo_mgr_pending_reset_mode"] = "full_reset"
                            st.session_state["play_reset_confirm_beep"] = True
                            st.session_state.pop("wo_reset_confirm_phrase_input", None)
                            st.rerun()

    # Prompt #46 Rule_03 programmatic guards: block unrelated modal triggers while Create/Edit mode is active
    if _wo_any_focus_lock:
        if st.session_state.get("agr_wo_copy_panel_open", False):
            st.session_state["agr_wo_copy_panel_open"] = False
            _trigger_wo_workflow_lock_rule03()
        if st.session_state.get("agr_projects_mgr_open", False):
            st.session_state["agr_projects_mgr_open"] = False
            _trigger_wo_workflow_lock_rule03()
        if isinstance(st.session_state.get("agr_wo_mgr_pending_del_rec"), dict):
            st.session_state["agr_wo_mgr_pending_del_rec"] = None
            st.session_state["play_delete_wo_beep"] = False
            _trigger_wo_workflow_lock_rule03()
        if isinstance(st.session_state.get("agr_wo_mgr_pending_import"), dict):
            st.session_state["agr_wo_mgr_pending_import"] = None
            st.session_state["play_import_confirm_beep"] = False
            _trigger_wo_workflow_lock_rule03()
        if str(st.session_state.get("agr_wo_mgr_pending_reset_mode") or "").strip():
            st.session_state["agr_wo_mgr_pending_reset_mode"] = ""
            st.session_state["play_reset_confirm_beep"] = False
            _trigger_wo_workflow_lock_rule03()
        if (
            st.session_state.get("show_agr_excel_preview", False)
            and bool(st.session_state.get("agr_popup_select_mode", False))
        ):
            _agr_tgt_chk = str(st.session_state.get("agr_popup_target_mode") or "create")
            if (is_editing_wo and _agr_tgt_chk != "manage_edit") or (is_creating_wo and _agr_tgt_chk == "manage_edit"):
                st.session_state["show_agr_excel_preview"] = False
                st.session_state["agr_popup_select_mode"] = False
                _trigger_wo_workflow_lock_rule03()
        if st.session_state.get("show_cost_plus_modal", False):
            _cp_tgt_chk = str(st.session_state.get("cp_popup_target_mode") or "create")
            if (is_editing_wo and _cp_tgt_chk != "manage_edit") or (is_creating_wo and _cp_tgt_chk == "manage_edit"):
                st.session_state["show_cost_plus_modal"] = False
                _trigger_wo_workflow_lock_rule03()

    # Open Projects Manager modal, Delete Work Order warning modal (with whistle sound), or Work Order Preview modal
    if not _dialog_opened_this_run:
        if st.session_state.get("agr_projects_mgr_open", False):
            _show_projects_manager_dialog()
            _dialog_opened_this_run = True
        elif isinstance(st.session_state.get("agr_wo_mgr_pending_del_rec"), dict):
            if st.session_state.get("play_delete_wo_beep", False):
                st.session_state["play_delete_wo_beep"] = False
                play_warning_sound(force=True)
            _show_delete_wo_dialog()
            _dialog_opened_this_run = True
        elif st.session_state.get("agr_wo_copy_panel_open", False) and not _wo_any_focus_lock:
            _show_copy_wo_dialog()
            _dialog_opened_this_run = True
        elif isinstance(st.session_state.get("agr_wo_mgr_preview_rec"), dict):
            _show_wo_preview_dialog()
            _dialog_opened_this_run = True
        elif isinstance(st.session_state.get("agr_wo_mgr_pending_import"), dict):
            if st.session_state.get("play_import_confirm_beep", False):
                st.session_state["play_import_confirm_beep"] = False
                play_warning_sound(force=True)
            _show_import_json_confirm_dialog()
            _dialog_opened_this_run = True
        elif str(st.session_state.get("agr_wo_mgr_pending_reset_mode") or "").strip() in ("wos_only", "full_reset"):
            if st.session_state.get("play_reset_confirm_beep", False):
                st.session_state["play_reset_confirm_beep"] = False
                play_warning_sound(force=True)
            _show_reset_device_data_dialog()
            _dialog_opened_this_run = True
        elif st.session_state.pop("show_wo_names_preview", False):
            _show_wo_names_preview_dialog()
        elif st.session_state.get("show_agr_excel_preview", False):
            _agr_popup_is_mgr = (
                str(st.session_state.get("agr_popup_target_mode") or "create") == "manage_edit"
                and str(st.session_state.get("wo_lifecycle_mode") or "create") == "manage_edit"
                and bool(str(st.session_state.get("manager_edit_wo_id") or "").strip())
            )
            _popup_cart = (
                _build_mgr_agreement_cart_map(
                    st.session_state.get("manager_qty_snapshot") or [],
                    st.session_state.get("agr_row_lookup", {}),
                )
                if _agr_popup_is_mgr
                else cart
            )
            _popup_draft = (
                dict(st.session_state.get("mgr_agr_draft") or {})
                if _agr_popup_is_mgr
                else draft
            )
            _show_agr_excel_preview_dialog(
                full_df=full_df,
                section_titles=section_titles,
                excel_cols=excel_cols,
                code_col=code_col,
                desc_col=desc_col,
                unit_col=unit_col,
                price_cols=price_cols,
                numeric_cols=numeric_cols,
                cart=_popup_cart,
                draft=_popup_draft,
                select_mode=bool(st.session_state.get("agr_popup_select_mode", False)),
            )
            _dialog_opened_this_run = True
        elif st.session_state.get("show_cost_plus_modal", False):
            _show_cost_plus_items_dialog()
            _dialog_opened_this_run = True

    st.session_state["_agr_dialog_opened_this_run"] = bool(_dialog_opened_this_run)

    _any_exp_open_for_scroll = bool(
        st.session_state.get("wo_manager_expanded", False)
        or st.session_state.get(_exp_key("agr_hist_exp"), False)
        or st.session_state.get(_exp_key("agr_wo_sf_exp"), False)
        or st.session_state.get(_exp_key("agr_detailed_cost_exp"), False)
        or st.session_state.get(_exp_key("agr_backup_restore_exp"), False)
        or st.session_state.get(_exp_key("agr_changes_exp"), False)
    )
    if _any_exp_open_for_scroll:
        st.markdown(
            '<div aria-hidden="true" style="height:82vh; pointer-events:none;"></div>',
            unsafe_allow_html=True,
        )

    _render_toast_banner("screen")

    if st.session_state.pop("_agr_clear_wo_dup_lock_js", False):
        _clr_nonce = time.time_ns()
        render_html_iframe(
            f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- clr-dup-lock-{_clr_nonce} --><script>
            (function() {{
              try {{
                var pWin = window.parent || window;
                var pDoc = (pWin && pWin.document) ? pWin.document : document;
                pWin.__woDupLockState = {{ active: false, targetKey: '', frameKey: '' }};
                pDoc.querySelectorAll('.wo-seg-dup-blink-frame').forEach(function(el) {{
                  el.classList.remove('wo-seg-dup-blink-frame');
                }});
                pDoc.querySelectorAll('.wo-seg-dup-blink-input').forEach(function(el) {{
                  el.classList.remove('wo-seg-dup-blink-input');
                }});
              }} catch (e) {{}}
            }})();
            </script></body></html>""",
            height=1,
            hidden=True,
        )

    _live_dup_wo = str(st.session_state.pop("_agr_live_dup_wo_modal", "") or "").strip()
    if _live_dup_wo:
        play_warning_sound(force=True)
        _render_wo_duplicate_error_modal(duplicate_wo=_live_dup_wo)

    _live_r03 = st.session_state.pop("_agr_live_wo_rule03_modal", None)
    if isinstance(_live_r03, dict):
        play_warning_sound(force=True)
        _render_wo_rule03_alert_modal(
            title=str(_live_r03.get("title") or "⚠️ تنبيه — خطأ في رقم أمر الشغل (W.O No.)"),
            messages=list(_live_r03.get("messages") or []),
            focus_key=str(_live_r03.get("focus_key") or ""),
        )

    _wo_date_adv_msgs = st.session_state.pop("_agr_wo_date_adv_pending", None)
    if isinstance(_wo_date_adv_msgs, list) and _wo_date_adv_msgs and not _live_dup_wo and not isinstance(_live_r03, dict):
        _render_wo_date_advisory_modal(_wo_date_adv_msgs)

    _pin_mgr_scroll = bool(st.session_state.pop("_agr_pin_wo_mgr_scroll", False))
    _scroll_target = str(st.session_state.pop("_agr_scroll_target", "") or "").strip()
    if _pin_mgr_scroll and not _scroll_target:
        _scroll_target = "wo_mgr_pin"
    if _scroll_target in ("wo_gen_form", "wo_mgr", "wo_mgr_top", "wo_mgr_pin", "wo_sf"):
        if _scroll_target == "wo_gen_form":
            _scroll_selector = ".st-key-wo_gen_form_hdr_row, .st-key-wo_combined_outer_frame"
        elif _scroll_target == "wo_sf":
            _scroll_selector = '[class*="st-key-agr_wo_sf_exp"], #agr-wo-sf-top-anchor'
        else:
            _scroll_selector = '[class*="st-key-agr_hist_exp"], #agr-wo-mgr-top-anchor'
        _scroll_behavior = "instant" if _scroll_target == "wo_mgr_pin" else "smooth"
        _clear_mgr_pin = (_scroll_target == "wo_mgr_top")
        _scroll_nonce = time.time_ns()
        render_html_iframe(
            f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- scroll-{_scroll_target}-{_scroll_nonce} --><script>
            (function() {{
              try {{
                var pWin = window.parent || window;
                var pDoc = (pWin && pWin.document) ? pWin.document : document;
                if ({json.dumps(_clear_mgr_pin)}) {{
                  pWin.__agrMgrEditScrollTop = null;
                }}
                function scrollToTarget() {{
                  try {{
                    var scroller = pDoc.querySelector('section[data-testid="stMain"]')
                      || pDoc.querySelector('[data-testid="stAppViewContainer"]')
                      || pDoc.scrollingElement
                      || pDoc.documentElement;
                    var useExactPin = {json.dumps(_scroll_target == "wo_mgr_pin")} && typeof pWin.__agrMgrEditScrollTop === 'number' && Number.isFinite(pWin.__agrMgrEditScrollTop);
                    if (useExactPin) {{
                      var exactTop = Math.max(0, pWin.__agrMgrEditScrollTop);
                      if (scroller && scroller !== pDoc.documentElement && scroller !== pDoc.body && scroller.scrollHeight > scroller.clientHeight + 20) {{
                        scroller.scrollTo({{ top: exactTop, behavior: 'instant' }});
                      }} else {{
                        pWin.scrollTo({{ top: exactTop, behavior: 'instant' }});
                      }}
                      return;
                    }}
                    var el = pDoc.querySelector({json.dumps(_scroll_selector)});
                    if (!el) return;
                    var hdr = pDoc.querySelector('header[data-testid="stHeader"]');
                    var hdrH = hdr ? Math.ceil(hdr.getBoundingClientRect().height || 56) : 56;
                    var offset = hdrH + 6;
                    if (scroller && scroller !== pDoc.documentElement && scroller !== pDoc.body && scroller.scrollHeight > scroller.clientHeight + 20) {{
                      var elRect = el.getBoundingClientRect();
                      var scRect = scroller.getBoundingClientRect();
                      var targetTop = Math.max(0, scroller.scrollTop + (elRect.top - scRect.top) - offset);
                      scroller.scrollTo({{ top: targetTop, behavior: {json.dumps(_scroll_behavior)} }});
                    }} else {{
                      var rect = el.getBoundingClientRect();
                      var winTop = Math.max(0, (pWin.scrollY || pDoc.documentElement.scrollTop || 0) + rect.top - offset);
                      pWin.scrollTo({{ top: winTop, behavior: {json.dumps(_scroll_behavior)} }});
                    }}
                  }} catch (e) {{}}
                }}
                if (typeof pWin.requestAnimationFrame === 'function') {{
                  pWin.requestAnimationFrame(function() {{ scrollToTarget(); }});
                }}
                setTimeout(scrollToTarget, 60);
                setTimeout(scrollToTarget, 220);
                setTimeout(scrollToTarget, 450);
              }} catch (e) {{}}
            }})();
            </script></body></html>""",
            height=1,
            hidden=True,
        )

    # ── Global Auto-Scroll on Expand Policy (All Collapsible Sections) ──
    _collapse_all_active = bool(st.session_state.pop("_agr_collapse_all_active", False))
    _scroll_top_nonce = st.session_state.pop("_agr_scroll_top_nonce", None)
    _GLOBAL_EXPANDER_KEYS = (
        "agr_changes_exp",
        "agr_hist_exp",
        "agr_wo_sf_exp",
        "agr_detailed_cost_exp",
        "agr_backup_restore_exp",
    )
    _prev_exp_map = st.session_state.get("_agr_global_prev_exp_states")
    if not isinstance(_prev_exp_map, dict):
        _prev_exp_map = {}
    _newly_expanded_key = ""
    _cur_exp_map: Dict[str, bool] = {}
    for _ek in _GLOBAL_EXPANDER_KEYS:
        _actual_ek = _exp_key(_ek)
        _is_open = bool(st.session_state.get(_actual_ek, False))
        _cur_exp_map[_ek] = _is_open
        if _is_open and not bool(_prev_exp_map.get(_ek, False)):
            _newly_expanded_key = _actual_ek
    st.session_state["_agr_global_prev_exp_states"] = _cur_exp_map
    if _collapse_all_active or _scroll_top_nonce is not None or _scroll_target in ("wo_gen_form", "wo_mgr", "wo_mgr_top", "wo_mgr_pin", "wo_sf") or _wo_any_focus_lock:
        _newly_expanded_key = ""

    _global_exp_nonce = time.time_ns() if (_newly_expanded_key or _collapse_all_active or _scroll_top_nonce is not None) else 0
    render_html_iframe(
        f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- global-exp-autoscroll:{_newly_expanded_key}:{_collapse_all_active}:{_global_exp_nonce} --><script>
        (function() {{
          try {{
            var pWin = window.parent || window;
            var pDoc = (pWin && pWin.document) ? pWin.document : document;
            if (!pWin || !pDoc) return;

            var collapseAllActive = {json.dumps(_collapse_all_active)};
            if (typeof pWin.__agrExpScrollSeq !== 'number') {{
              pWin.__agrExpScrollSeq = 0;
            }}
            if (!Array.isArray(pWin.__agrExpScrollTimers)) {{
              pWin.__agrExpScrollTimers = [];
            }}

            function clearPendingExpScrolls() {{
              for (var i = 0; i < pWin.__agrExpScrollTimers.length; i++) {{
                clearTimeout(pWin.__agrExpScrollTimers[i]);
              }}
              pWin.__agrExpScrollTimers = [];
            }}

            function isCollapseGuardActive() {{
              return !!(pWin.__agrCollapseAllGuardUntil && Date.now() < pWin.__agrCollapseAllGuardUntil);
            }}

            if (collapseAllActive) {{
              pWin.__agrCollapseAllGuardUntil = Date.now() + 1800;
              pWin.__agrExpScrollSeq += 1;
              clearPendingExpScrolls();
            }}

            function resolveExpanderEl(target) {{
              if (!target) return null;
              if (typeof target === 'string') {{
                return pDoc.querySelector('.st-key-' + target)
                  || pDoc.querySelector('[class*="st-key-' + target + '"]')
                  || pDoc.getElementById('agr-exp-anchor-' + target);
              }}
              return target;
            }}

            function findExpScroller() {{
              var candidates = [
                pDoc.querySelector('section[data-testid="stMain"]'),
                pDoc.querySelector('[data-testid="stAppViewContainer"]'),
                pDoc.querySelector('.main'),
                pDoc.querySelector('section.main'),
                pDoc.scrollingElement,
                pDoc.documentElement
              ];
              for (var i = 0; i < candidates.length; i++) {{
                if (candidates[i] && candidates[i].scrollHeight > candidates[i].clientHeight + 5) {{
                  return candidates[i];
                }}
              }}
              return pDoc.scrollingElement || pDoc.documentElement;
            }}

            function scrollExpanderHeaderToTop(target, smooth) {{
              var expWrap = resolveExpanderEl(target);
              if (!expWrap) return;
              var headerTarget = expWrap.matches && expWrap.matches('summary')
                ? expWrap
                : (expWrap.querySelector('summary') || expWrap);
              var headerEl = pDoc.querySelector('header[data-testid="stHeader"]');
              var headerH = (headerEl && headerEl.getBoundingClientRect) ? headerEl.getBoundingClientRect().height : 0;
              var scroller = findExpScroller();
              if (scroller && scroller.scrollHeight > scroller.clientHeight + 5) {{
                var sRect = scroller.getBoundingClientRect();
                var eRect = headerTarget.getBoundingClientRect();
                var topOffset = (headerH > 0 && sRect.top < headerH) ? (headerH + 8) : 8;
                var targetTop = scroller.scrollTop + (eRect.top - sRect.top) - topOffset;
                scroller.scrollTo({{ top: Math.max(0, targetTop), behavior: smooth ? 'smooth' : 'auto' }});
              }} else {{
                headerTarget.scrollIntoView({{ behavior: smooth ? 'smooth' : 'auto', block: 'start' }});
              }}
            }}

            pWin.__agrCancelExpAutoScroll = function() {{
              pWin.__agrExpScrollSeq += 1;
              clearPendingExpScrolls();
            }};

            pWin.__agrScrollExpanderToTop = function(target, smooth) {{
              if (isCollapseGuardActive()) return;
              clearPendingExpScrolls();
              var mySeq = ++pWin.__agrExpScrollSeq;
              var delays = [50, 220, 440];
              for (var i = 0; i < delays.length; i++) {{
                (function(idx, delayMs) {{
                  var tid = setTimeout(function() {{
                    if (mySeq !== pWin.__agrExpScrollSeq || isCollapseGuardActive()) return;
                    scrollExpanderHeaderToTop(target, idx < 2 ? !!smooth : false);
                  }}, delayMs);
                  pWin.__agrExpScrollTimers.push(tid);
                }})(i, delays[i]);
              }}
            }};

            function bindAllExpanders() {{
              var allExp = pDoc.querySelectorAll('[data-testid="stExpander"]');
              for (var i = 0; i < allExp.length; i++) {{
                var expEl = allExp[i];
                var summary = expEl.querySelector('summary');
                var details = expEl.querySelector('details');

                // 1. Anchor Target Binding (unique Anchor ID on every section header)
                var keyHost = expEl.closest('[class*="st-key-"]') || expEl;
                var keyMatch = (keyHost.className || '').match(/st-key-([A-Za-z0-9_-]+)/);
                var anchorId = keyMatch ? ('agr-exp-anchor-' + keyMatch[1]) : ('agr-exp-anchor-idx-' + i);
                if (summary) {{
                  if (!summary.id) summary.id = anchorId;
                  summary.setAttribute('data-agr-exp-anchor', anchorId);
                }}
                expEl.setAttribute('data-agr-exp-anchor', anchorId);

                // 2. Bind onExpand listener (Collapsed -> Expanded transition only)
                if (details && !details.dataset.agrAutoScrollBound) {{
                  details.dataset.agrAutoScrollBound = '1';
                  details.__agrWasOpen = details.hasAttribute('open');
                  (function(boundExp, boundDetails) {{
                    boundDetails.addEventListener('toggle', function() {{
                      var isOpenNow = boundDetails.hasAttribute('open');
                      var wasOpen = !!boundDetails.__agrWasOpen;
                      boundDetails.__agrWasOpen = isOpenNow;
                      if (isOpenNow && !wasOpen && !isCollapseGuardActive()) {{
                        pWin.__agrScrollExpanderToTop(boundExp, true);
                      }}
                    }});
                  }})(expEl, details);
                }}
              }}
            }}

            bindAllExpanders();

            if (!pWin.__agrGlobalExpObserver && pDoc.body) {{
              var obs = new MutationObserver(function() {{
                bindAllExpanders();
              }});
              obs.observe(pDoc.body, {{ childList: true, subtree: true }});
              pWin.__agrGlobalExpObserver = obs;
            }}

            var newlyExpandedKey = {json.dumps(_newly_expanded_key)};
            if (newlyExpandedKey && !collapseAllActive && !isCollapseGuardActive()) {{
              pWin.__agrScrollExpanderToTop(newlyExpandedKey, true);
            }}
          }} catch (e) {{}}
        }})();
        </script></body></html>""",
        height=1,
        hidden=True,
    )

    if _scroll_top_nonce is not None:
        render_html_iframe(
            f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- scroll-top-nonce:{_scroll_top_nonce} --><script>
            (function() {{
              try {{
                const n = {int(_scroll_top_nonce)};
                const pWin = window.parent || window;
                const pDoc = (pWin && pWin.document) ? pWin.document : document;

                // Block any competing auto-scroll-on-expand during close/reset
                pWin.__agrCollapseAllGuardUntil = Date.now() + 2000;
                if (typeof pWin.__agrCancelExpAutoScroll === 'function') {{
                  pWin.__agrCancelExpAutoScroll();
                }}

                // Clear any stale URL hash and blur focused button to prevent browser scroll-anchoring
                try {{
                  if (pWin.location && pWin.location.hash && pWin.history && pWin.history.replaceState) {{
                    pWin.history.replaceState(null, '', pWin.location.pathname + pWin.location.search);
                  }}
                }} catch (e) {{}}
                try {{
                  if (pDoc.activeElement && pDoc.activeElement !== pDoc.body && pDoc.activeElement.blur) {{
                    pDoc.activeElement.blur();
                  }}
                }} catch (e) {{}}

                function forceTop() {{
                  const topTargets = [
                    window,
                    pWin,
                    pDoc.documentElement,
                    pDoc.body,
                    pDoc.querySelector('section[data-testid="stMain"]'),
                    pDoc.querySelector('[data-testid="stAppViewContainer"]'),
                    pDoc.querySelector('.main'),
                    pDoc.querySelector('section.main')
                  ].filter(Boolean);

                  try {{ pWin.scrollTo({{ top: 0, left: 0, behavior: 'instant' }}); }} catch (e) {{
                    try {{ pWin.scrollTo(0, 0); }} catch (e2) {{}}
                  }}
                  for (const el of topTargets) {{
                    try {{
                      if (typeof el.scrollTo === 'function') el.scrollTo({{ top: 0, left: 0, behavior: 'instant' }});
                      if ('scrollTop' in el) el.scrollTop = 0;
                    }} catch (e) {{}}
                  }}
                }}

                forceTop();
                if (pWin.requestAnimationFrame) pWin.requestAnimationFrame(forceTop);
                setTimeout(forceTop, 60);
                setTimeout(forceTop, 220);
              }} catch (e) {{}}
            }})();
            </script></body></html>""",
            height=0,
            hidden=True,
        )

    _render_toast_banner("screen")


# Backward-compatible alias
render_m15_agreement_wo_section = render_agreement_wo_section
