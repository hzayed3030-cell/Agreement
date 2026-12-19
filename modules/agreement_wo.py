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

import datetime
import hashlib
import html
import inspect
import json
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
    clean_cell_str,
    clean_exact_dataframe,
    clean_float,
    compute_file_md5,
    ensure_data_dir,
    export_wo_to_excel,
    is_uploaded_file_synced,
    load_upload_meta,
    resolve_column_roles,
    save_upload_meta,
    suggest_next_wo_number,
    sync_agreement_excel,
    validate_uploaded_excel_headers,
)
from utils.iframe_helper import render_html_iframe
from utils.sound_alert import play_warning_sound
from utils.wo_storage import (
    WO_SCHEMA_VERSION,
    add_project_name,
    build_wo_backup_json,
    delete_project_name,
    extract_projects_from_history,
    get_projects_list,
    get_wo_history,
    merge_wo_histories,
    migrate_wo_record,
    mount_wo_local_storage_bridge,
    normalize_project_names,
    parse_wo_backup_json_with_projects,
    persist_projects_list,
    persist_wo_history,
    rename_project_name,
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


def _bind_work_desc_auto_bidi(current_value: str) -> None:
    """
    Strictly enforce whole-paragraph LTR (left-aligned, left cursor) for English
    and RTL (right-aligned, right cursor) for Arabic in real time on every keystroke
    and immediately after programmatic updates (e.g., applying an AI proposal).
    """
    init_dir = _detect_text_dir(current_value)
    init_align = "right" if init_dir == "rtl" else "left"
    just_applied = bool(st.session_state.pop("_agr_wo_desc_just_applied", False))
    sync_token = f"{init_dir}_{len(str(current_value or ''))}_{'1' if just_applied else '0'}"

    st.markdown(
        f"""
        <style>
        .st-key-agr_wo_work_desc textarea,
        div[class*="st-key-agr_wo_work_desc"] textarea {{
            direction: {init_dir} !important;
            text-align: {init_align} !important;
            unicode-bidi: isolate !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <!-- sync:{sync_token} -->
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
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

        function applyDir(ta, forcedDir) {{
          if (!ta) return;
          var d = forcedDir || detectDir(ta.value);
          var align = (d === 'rtl') ? 'right' : 'left';
          ta.setAttribute('dir', d);
          ta.style.setProperty('direction', d, 'important');
          ta.style.setProperty('text-align', align, 'important');
          ta.style.setProperty('unicode-bidi', 'isolate', 'important');
        }}

        function findTextarea() {{
          var ta = pDoc.querySelector('.st-key-agr_wo_work_desc textarea');
          if (ta) return ta;
          var all = pDoc.querySelectorAll('textarea');
          for (var i = 0; i < all.length; i++) {{
            var lbl = (all[i].getAttribute('aria-label') || '');
            if (lbl.indexOf('Work Description / Scope of Work') !== -1) return all[i];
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
          if (ta.dataset.agrAutoBidiBound !== '1') {{
            ta.dataset.agrAutoBidiBound = '1';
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
    """Return Cost Plus rows that have both Quantity > 0 and Unit Cost / Rate > 0 (Total > 0)."""
    active: List[Dict[str, Any]] = []
    for cp in (cp_items or []):
        if not isinstance(cp, dict):
            continue
        qty = round(clean_float(cp.get("Quantity", 0.0), 0.0), 2)
        rate = round(clean_float(cp.get("Unit_Cost", 0.0), 0.0), 2)
        tot = round(qty * rate, 2)
        if qty > 0.0 and rate > 0.0 and tot > 0.0:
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
    )
    for j in range(1, max(cur_count, 50) + 1):
        for prefix in field_prefixes:
            st.session_state.pop(f"{prefix}{j}", None)
    st.session_state["agr_cost_plus_count"] = 0
    st.session_state["agr_cost_plus_items"] = []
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
            st.session_state["agr_cart"] = {}
            st.session_state["agr_draft"] = {}
            _execute_clear_all_cost_plus()
            st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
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
            return

        if action == "remove_item":
            rk = str(payload.get("rk") or "").strip()
            if rk:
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
    col_specs.append({"kind": "add_action", "name": "إضافة", "label": "إضافة"})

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
        th_cls = "agr-th agr-th-blue" if spec["kind"] == "desc" else "agr-th agr-th-orange"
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
                    chk_attr = " checked" if (cur_sel_pcol == p_col_name) else ""
                    div_cls = " price-group-divider-r" if ((col_i + 1 < n_cols) and col_specs[col_i + 1]["kind"] in ("price", "est_cost")) else ""
                    tds.append(
                        f'<td class="agr-td cell-sel-ml{div_cls}">'
                        f'<div class="cell-center-wrap">'
                        f'<input type="checkbox" class="agr-price-chk" data-rk="{rk_esc}" data-pcol="{p_col_esc}" data-price="{p_val_num:.2f}"{chk_attr} />'
                        f'</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "qty":
                    div_cls = " price-group-divider-r" if ((col_i + 1 < n_cols) and col_specs[col_i + 1]["kind"] in ("price", "est_cost")) else ""
                    tds.append(
                        f'<td class="agr-td cell-qty{div_cls}">'
                        f'<div class="cell-center-wrap">'
                        f'<input type="number" class="agr-qty-input" min="0" step="1" value="{qty_str}" data-rk="{rk_esc}" />'
                        f'</div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "est_cost":
                    tds.append(
                        f'<td class="agr-td cell-est-cost">'
                        f'<div class="cell-center-wrap"><span class="agr-est-val" data-rk="{rk_esc}">{est_cost_str}</span></div>'
                        f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                        f'</td>'
                    )
                elif k == "add_action":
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
    background: linear-gradient(135deg, rgba(15, 23, 42, 0.96) 0%, rgba(30, 41, 59, 0.94) 100%);
    border: 1.5px solid rgba(234, 88, 12, 0.65);
    border-radius: 10px;
    padding: 8px 12px;
    margin-bottom: 8px;
    box-shadow: 0 4px 14px rgba(0, 0, 0, 0.35);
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
    color: #fb923c;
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
    background: rgba(16, 185, 129, 0.20);
    border: 1px solid #10b981;
    color: #6ee7b7;
    font-size: 0.74rem;
    font-weight: 800;
  }}
  .agr-reset-btn {{
    padding: 4px 11px;
    border-radius: 7px;
    border: 1.5px solid rgba(251, 146, 60, 0.65);
    background: rgba(234, 88, 12, 0.18);
    color: #fed7aa;
    font-size: 0.74rem;
    font-weight: 800;
    cursor: pointer;
    transition: all 0.15s ease;
    font-family: inherit;
  }}
  .agr-reset-btn:hover {{
    background: rgba(234, 88, 12, 0.38);
    border-color: #fb923c;
    color: #ffffff;
  }}
  .agr-empty-btn {{
    padding: 4px 11px;
    border-radius: 7px;
    border: 1.5px solid rgba(239, 68, 68, 0.72);
    background: rgba(220, 38, 38, 0.22);
    color: #fecaca;
    font-size: 0.74rem;
    font-weight: 800;
    cursor: pointer;
    transition: all 0.15s ease;
    font-family: inherit;
  }}
  .agr-empty-btn:hover:not(:disabled) {{
    background: rgba(220, 38, 38, 0.45);
    border-color: #ef4444;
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
    border: 2px solid #ea580c;
    border-radius: 10px;
    background: #0f172a;
    box-shadow: 0 8px 26px rgba(0, 0, 0, 0.45);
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

  /* ── Sticky Orange & Blue Column Header Panels ── */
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
    border-bottom: 2px solid #ea580c;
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
    background: linear-gradient(180deg, rgba(234, 88, 12, 0.42) 0%, rgba(194, 65, 12, 0.26) 100%);
    border-right: 1.5px solid rgba(251, 146, 60, 0.50);
  }}
  th.agr-th-orange:last-child {{
    border-right: none;
  }}
  th.agr-th-orange .th-main-title {{
    display: block;
    font-size: 0.72rem;
    font-weight: 900;
    color: #fb923c;
    text-shadow: 0 0 8px rgba(251, 146, 60, 0.75), 0 1px 2px #000000;
    line-height: 1.25;
  }}
  th.agr-th-blue {{
    background: linear-gradient(180deg, rgba(2, 132, 199, 0.48) 0%, rgba(14, 165, 233, 0.26) 100%);
    border-right: 1.5px solid rgba(56, 189, 248, 0.45);
    border-bottom: 2px solid #38bdf8;
  }}
  th.agr-th-blue .th-main-title {{
    display: block;
    font-size: 0.72rem;
    font-weight: 900;
    color: #00f5ff;
    text-shadow: 0 0 8px rgba(0, 245, 255, 0.80), 0 1px 2px #000000;
    line-height: 1.25;
  }}

  /* ── Section Banner Rows ── */
  tr.agr-section-row td.agr-section-td {{
    background: linear-gradient(90deg, rgba(49, 46, 129, 0.94) 0%, rgba(109, 40, 217, 0.82) 50%, rgba(49, 46, 129, 0.94) 100%);
    border-bottom: 2px solid #a78bfa;
    padding: 6px 12px;
  }}
  .agr-section-inner {{
    font-size: 0.78rem;
    font-weight: 900;
    color: #fde047;
    text-shadow: 0 1px 4px rgba(0, 0, 0, 0.85);
    text-align: left;
  }}

  /* ── Data Rows & Cells ── */
  tr.agr-row {{
    transition: background-color 0.12s ease;
    min-height: 32px;
  }}
  tr.agr-even-row {{
    background-color: rgba(15, 23, 42, 0.92);
  }}
  tr.agr-odd-row {{
    background-color: rgba(30, 41, 59, 0.78);
  }}
  tr.agr-row:hover:not(.agr-section-row) {{
    background-color: rgba(51, 65, 85, 0.65);
  }}
  tr.agr-row-selected {{
    background-color: rgba(6, 78, 59, 0.45) !important;
  }}
  td.agr-td {{
    position: relative;
    vertical-align: middle;
    border-bottom: 1px solid rgba(148, 163, 184, 0.20);
    border-right: 1px solid rgba(148, 163, 184, 0.18);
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
    font-weight: 900;
    color: #fbbf24;
  }}
  td.cell-desc {{
    background: rgba(2, 132, 199, 0.04);
  }}
  .cell-desc-wrap {{
    padding: 5px 8px;
    font-size: 0.75rem;
    font-weight: 600;
    color: #f8fafc;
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
    color: #e2e8f0;
  }}
  td.cell-price-ml {{
    background: rgba(56, 189, 248, 0.06);
  }}
  td.cell-price-ml .cell-center-wrap {{
    font-size: 0.75rem;
    font-weight: 900;
    color: #38bdf8;
  }}
  td.cell-sel-ml {{
    background: rgba(56, 189, 248, 0.06);
  }}
  th.agr-th.price-group-divider-r {{
    border-right: 3px solid #f59e0b !important;
    box-shadow: inset -2px 0 0 rgba(251, 191, 36, 0.40);
  }}
  td.agr-td.price-group-divider-r {{
    border-right: 3px solid #f59e0b !important;
    box-shadow: inset -1px 0 0 rgba(251, 191, 36, 0.30);
  }}
  .agr-price-chk {{
    width: 17px;
    height: 17px;
    accent-color: #38bdf8;
    cursor: pointer;
  }}

  /* ── Req. Quantity & Estimated Cost Cells ── */
  .agr-qty-input {{
    width: 92%;
    max-width: 105px;
    padding: 3px 6px;
    border-radius: 5px;
    border: 1.5px solid rgba(148, 163, 184, 0.40);
    background: rgba(15, 23, 42, 0.90);
    color: #ffffff;
    font-size: 0.76rem;
    font-weight: 800;
    text-align: center;
    outline: none;
    transition: border-color 0.15s ease;
  }}
  .agr-qty-input:focus {{
    border-color: #38bdf8;
    box-shadow: 0 0 0 2px rgba(56, 189, 248, 0.25);
  }}
  td.cell-est-cost {{
    background: rgba(16, 185, 129, 0.08);
  }}
  td.cell-est-cost .agr-est-val {{
    font-size: 0.78rem;
    font-weight: 900;
    color: #34d399;
    text-shadow: 0 0 6px rgba(16, 185, 129, 0.35);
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
    background: #dc3545;
    border: 1.5px solid #f87171;
    box-shadow: 0 2px 8px rgba(220, 53, 69, 0.45);
  }}
  .agr-add-btn-pending:hover {{
    background: #c82333;
    border-color: #fca5a5;
    transform: translateY(-1px);
    box-shadow: 0 4px 12px rgba(220, 53, 69, 0.65);
  }}
  .agr-add-btn-added {{
    background: #28a745;
    border: 1.5px solid #4ade80;
    box-shadow: 0 2px 8px rgba(40, 167, 69, 0.48);
  }}
  .agr-add-btn-added:hover {{
    background: #218838;
    border-color: #86efac;
    transform: translateY(-1px);
    box-shadow: 0 4px 12px rgba(40, 167, 69, 0.68);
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

    const backdrop = targetDoc.createElement('div');
    backdrop.id = MODAL_ID;
    backdrop.setAttribute('dir', 'rtl');
    backdrop.style.cssText = 'position:fixed;inset:0;background:rgba(2,6,23,0.72);backdrop-filter:blur(4px);z-index:9999999;display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Cairo,Tahoma,sans-serif;';

    const card = targetDoc.createElement('div');
    card.style.cssText = 'width:100%;max-width:480px;background:linear-gradient(145deg,#0f172a 0%,#1e293b 100%);border:2px solid #ef4444;border-radius:14px;padding:22px 24px;box-shadow:0 20px 50px rgba(0,0,0,0.65),0 0 24px rgba(239,68,68,0.28);color:#f8fafc;text-align:right;';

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
    btnConfirm.style.cssText = 'flex:1;padding:10px 16px;border-radius:9px;border:1.5px solid #ef4444;background:linear-gradient(135deg,#dc2626 0%,#b91c1c 100%);color:#ffffff;font-size:1rem;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(220,38,38,0.4);';

    const btnCancel = targetDoc.createElement('button');
    btnCancel.type = 'button';
    btnCancel.textContent = '❌ إلغاء';
    btnCancel.style.cssText = 'flex:1;padding:10px 16px;border-radius:9px;border:1.5px solid #475569;background:#1e293b;color:#e2e8f0;font-size:1rem;font-weight:800;cursor:pointer;';

    function onKeyDown(ev) {{
      if (ev.key === 'Escape') closeModal();
    }}

    function closeModal() {{
      try {{ targetDoc.removeEventListener('keydown', onKeyDown); }} catch (e) {{}}
      try {{ backdrop.remove(); }} catch (e) {{}}
    }}

    targetDoc.addEventListener('keydown', onKeyDown);
    btnCancel.addEventListener('click', closeModal);
    backdrop.addEventListener('click', function(ev) {{
      if (ev.target === backdrop) closeModal();
    }});
    btnConfirm.addEventListener('click', function() {{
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
    targetDoc.body.appendChild(backdrop);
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

      const backdrop = targetDoc.createElement('div');
      backdrop.id = MODAL_ID;
      backdrop.style.cssText =
        'position:fixed;inset:0;background:rgba(2,6,23,0.74);backdrop-filter:blur(4px);' +
        'z-index:9999999;display:flex;align-items:center;justify-content:center;padding:18px;' +
        'font-family:Segoe UI,Cairo,Tahoma,sans-serif;';

      const card = targetDoc.createElement('div');
      card.style.cssText =
        'width:100%;max-width:500px;background:linear-gradient(145deg,#dc3545 0%,#991b1b 100%);' +
        'border:2.5px solid #fca5a5;border-radius:16px;padding:24px 26px;' +
        'box-shadow:0 24px 64px rgba(220,53,69,0.58),0 0 0 1px rgba(254,202,202,0.28);' +
        'color:#ffffff;text-align:center;';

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
        'cursor:pointer;box-shadow:0 6px 18px rgba(0,0,0,0.35);transition:transform 0.12s ease,background-color 0.15s ease;';

      function onKeyDown(ev) {{
        if (ev.key === 'Escape' || ev.key === 'Enter') closeModal();
      }}
      function closeModal() {{
        try {{ targetDoc.removeEventListener('keydown', onKeyDown); }} catch (e) {{}}
        try {{ backdrop.remove(); }} catch (e) {{}}
      }}

      targetDoc.addEventListener('keydown', onKeyDown);
      okBtn.addEventListener('click', closeModal);
      backdrop.addEventListener('click', function(ev) {{
        if (ev.target === backdrop) closeModal();
      }});

      card.appendChild(iconEl);
      card.appendChild(titleEl);
      card.appendChild(msgBox);
      card.appendChild(okBtn);
      backdrop.appendChild(card);
      targetDoc.body.appendChild(backdrop);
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
  function applyLiveSearch(rawQuery) {{
    const q = String(rawQuery || '').trim().toLowerCase();
    const tokens = q ? q.split(/\\s+/).filter(Boolean) : [];
    const rows = Array.from(document.querySelectorAll('#agr-tbody tr.agr-row'));
    let visibleCount = 0;
    rows.forEach(tr => {{
      if (!tokens.length) {{
        tr.style.display = '';
        visibleCount++;
        return;
      }}
      const hay = ((tr.getAttribute('data-search') || '') + ' ' + (tr.textContent || '')).toLowerCase();
      const matched = tokens.every(tok => hay.indexOf(tok) !== -1);
      tr.style.display = matched ? '' : 'none';
      if (matched) visibleCount++;
    }});
    const cntEl = document.getElementById('agr-showing-count');
    if (cntEl) cntEl.textContent = String(visibleCount);
    const noMatchRow = document.getElementById('agr-no-match-row');
    if (noMatchRow) {{
      noMatchRow.style.display = (rows.length > 0 && visibleCount === 0) ? '' : 'none';
    }}
    updateIframeHeight();
  }}

  function bindParentLiveSearch() {{
    try {{
      if (!window.parent || !window.parent.document) return;
      const pDoc = window.parent.document;
      const sInp = (
        pDoc.querySelector('input[aria-label="🔎 Search (Item, Description, Unit...) and create W.O"]')
        || pDoc.querySelector('input[aria-label*="Search (Item"]')
        || pDoc.querySelector('input[placeholder*="C.009"]')
      );
      if (!sInp) return;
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
) -> str:
    """
    Build the unified 'Work Order Items' table rendered below both 'Agreement Items Table'
    and 'Cost Plus Items'. Combines validated Agreement items and active Cost Plus items
    with clear Source badges, subtotals, combined Grand Total, and synchronized Remove/Clear actions.
    """
    rows_html: List[str] = []
    agr_subtotal = 0.0
    cp_subtotal = 0.0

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
                rk_esc = html.escape(str(rk), quote=True)
                code_val = html.escape(clean_cell_str(it.get("Item_Code", "")) or "—")
                desc_val = html.escape(clean_cell_str(it.get("Description", "")))
                unit_val = html.escape(clean_cell_str(it.get("Unit", "")) or "—")
                rate_type_raw = clean_cell_str(it.get("selected_price_col", "")) or "—"
                rate_type_esc = html.escape(rate_type_raw)
                is_manpower = "manpower" in rate_type_raw.lower()
                badge_cls = "woi-rate-badge woi-rate-manpower" if is_manpower else "woi-rate-badge woi-rate-supply"

                u_price = round(clean_float(it.get("Unit_Price", 0.0), 0.0), 2)
                qty = round(clean_float(it.get("qty", 0.0), 0.0), 2)
                tot = round(qty * u_price, 2)
                agr_subtotal += tot

                zebra_cls = "woi-even-row" if (seq_idx % 2 == 1) else "woi-odd-row"
                rows_html.append(
                    f'<tr class="woi-row {zebra_cls}" data-source="agreement" data-rk="{rk_esc}">'
                    f'<td class="woi-td woi-td-idx">{seq_idx}</td>'
                    f'<td class="woi-td woi-td-code">{code_val}</td>'
                    f'<td class="woi-td woi-td-desc"><div class="woi-desc-wrap" dir="auto">{desc_val}</div></td>'
                    f'<td class="woi-td woi-td-unit">{unit_val}</td>'
                    f'<td class="woi-td woi-td-rate-type"><span class="{badge_cls}">{rate_type_esc}</span></td>'
                    f'<td class="woi-td woi-td-price">{u_price:,.2f}</td>'
                    f'<td class="woi-td woi-td-qty">{qty:,.2f}</td>'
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
                code_val = html.escape(f"CP-{cp_idx}" if cp_idx > 0 else "Cost Plus")
                desc_raw = clean_cell_str(cp.get("Description", "")) or f"Cost Plus Item #{cp_idx}"
                desc_val = html.escape(desc_raw)
                unit_val = html.escape(clean_cell_str(cp.get("Unit", "")) or "—")

                u_price = round(clean_float(cp.get("Unit_Cost", 0.0), 0.0), 2)
                qty = round(clean_float(cp.get("Quantity", 0.0), 0.0), 2)
                tot = round(qty * u_price, 2)
                cp_subtotal += tot

                zebra_cls = "woi-even-row" if (seq_idx % 2 == 1) else "woi-odd-row"
                rows_html.append(
                    f'<tr class="woi-row woi-row-costplus {zebra_cls}" data-source="cost_plus" data-cp-idx="{cp_idx}">'
                    f'<td class="woi-td woi-td-idx">{seq_idx}</td>'
                    f'<td class="woi-td woi-td-code woi-td-code-cp">{code_val}</td>'
                    f'<td class="woi-td woi-td-desc"><div class="woi-desc-wrap" dir="auto">{desc_val}</div></td>'
                    f'<td class="woi-td woi-td-unit">{unit_val}</td>'
                    f'<td class="woi-td woi-td-rate-type"><span class="woi-rate-badge woi-rate-costplus">Cost Plus</span></td>'
                    f'<td class="woi-td woi-td-price">{u_price:,.2f}</td>'
                    f'<td class="woi-td woi-td-qty">{qty:,.2f}</td>'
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
                f'<td class="woi-subtotal-val woi-subtotal-agr">{agr_subtotal:,.2f}</td>'
                '<td class="woi-total-spacer"></td>'
                '</tr>'
                '<tr class="woi-subtotal-row">'
                f'<td colspan="7" class="woi-subtotal-lbl">Cost Plus Items Subtotal ({cp_count} item{"s" if cp_count != 1 else ""})</td>'
                f'<td class="woi-subtotal-val woi-subtotal-cp">{cp_subtotal:,.2f}</td>'
                '<td class="woi-total-spacer"></td>'
                '</tr>'
            )
        tfoot_html = (
            '<tfoot>'
            f'{sub_rows}'
            '<tr class="woi-total-row">'
            '<td colspan="7" class="woi-total-lbl">Combined Grand Total (EGP)</td>'
            f'<td class="woi-total-val">{grand_total:,.2f}</td>'
            '<td class="woi-total-spacer"></td>'
            '</tr></tfoot>'
        )

    tbody_joined = "".join(rows_html)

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
    padding: 2px 0 2px 0;
  }}
  .woi-top-banner {{
    background: linear-gradient(135deg, rgba(15, 23, 42, 0.96) 0%, rgba(6, 78, 59, 0.45) 100%);
    border: 1.5px solid rgba(40, 167, 69, 0.72);
    border-radius: 10px;
    padding: 8px 12px;
    margin-bottom: 8px;
    box-shadow: 0 4px 14px rgba(0, 0, 0, 0.35);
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
    font-weight: 900;
    color: #4ade80;
    letter-spacing: 0.01em;
  }}
  .woi-sub-badge {{
    font-size: 0.73rem;
    font-weight: 700;
    color: #cbd5e1;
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
    background: rgba(16, 185, 129, 0.18);
    border: 1px solid rgba(52, 211, 153, 0.55);
    color: #a7f3d0;
    font-size: 0.74rem;
    font-weight: 800;
    white-space: nowrap;
  }}
  .woi-pill-agr {{
    background: rgba(14, 165, 233, 0.16);
    border: 1px solid rgba(56, 189, 248, 0.55);
    color: #bae6fd;
  }}
  .woi-pill-cp {{
    background: rgba(234, 88, 12, 0.18);
    border: 1px solid rgba(251, 146, 60, 0.60);
    color: #fed7aa;
  }}
  .woi-pill-grand {{
    background: rgba(22, 163, 74, 0.28);
    border: 1.5px solid rgba(74, 222, 128, 0.75);
    color: #4ade80;
  }}
  .woi-clear-btn {{
    padding: 4px 11px;
    border-radius: 7px;
    border: 1.5px solid rgba(239, 68, 68, 0.72);
    background: rgba(220, 38, 38, 0.22);
    color: #fecaca;
    font-size: 0.74rem;
    font-weight: 800;
    cursor: pointer;
    transition: all 0.15s ease;
    font-family: inherit;
  }}
  .woi-clear-btn:hover:not(:disabled) {{
    background: rgba(220, 38, 38, 0.48);
    border-color: #ef4444;
    color: #ffffff;
  }}
  .woi-clear-btn:disabled {{
    opacity: 0.40;
    cursor: not-allowed;
  }}
  .woi-table-wrapper {{
    width: 100%;
    max-height: 400px;
    border: 2px solid #28a745;
    border-radius: 10px;
    background: #0f172a;
    box-shadow: 0 8px 24px rgba(0, 0, 0, 0.42);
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
    font-weight: 900;
    text-align: center;
    vertical-align: middle;
    border-bottom: 2px solid #28a745;
    border-right: 1px solid rgba(148, 163, 184, 0.28);
  }}
  th.woi-th:last-child {{ border-right: none; }}
  th.woi-th-orange {{
    background: linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%);
    color: #fb923c;
  }}
  th.woi-th-blue {{
    background: linear-gradient(180deg, rgba(2, 132, 199, 0.46) 0%, rgba(14, 165, 233, 0.24) 100%);
    color: #00f5ff;
  }}
  th.woi-th-green {{
    background: linear-gradient(180deg, rgba(21, 128, 61, 0.50) 0%, rgba(22, 163, 74, 0.26) 100%);
    color: #86efac;
  }}
  tr.woi-even-row {{ background: rgba(15, 23, 42, 0.92); }}
  tr.woi-odd-row {{ background: rgba(30, 41, 59, 0.78); }}
  tr.woi-row-costplus {{ background-image: linear-gradient(90deg, rgba(234, 88, 12, 0.08) 0%, transparent 18%); }}
  tr.woi-row:hover {{ background: rgba(51, 65, 85, 0.65); }}
  td.woi-td {{
    padding: 6px 5px;
    vertical-align: middle;
    text-align: center;
    font-size: 0.75rem;
    border-bottom: 1px solid rgba(148, 163, 184, 0.20);
    border-right: 1px solid rgba(148, 163, 184, 0.18);
    word-wrap: break-word;
  }}
  td.woi-td:last-child {{ border-right: none; }}
  td.woi-td-idx {{ font-weight: 800; color: #94a3b8; }}
  tr.woi-group-row td.woi-group-td {{
    padding: 8px 14px;
    font-size: 0.86rem;
    font-weight: 900;
    letter-spacing: 0.02em;
    text-align: center;
    border-top: 1.5px solid rgba(148, 163, 184, 0.30);
    border-bottom: 1.5px solid rgba(148, 163, 184, 0.30);
  }}
  td.woi-group-td-agr {{
    background: linear-gradient(90deg, rgba(16, 185, 129, 0.24) 0%, rgba(14, 165, 233, 0.24) 50%, rgba(16, 185, 129, 0.24) 100%);
    color: #bbf7d0;
    border-bottom: 1.5px solid rgba(52, 211, 153, 0.55) !important;
  }}
  td.woi-group-td-cp {{
    background: linear-gradient(90deg, rgba(234, 88, 12, 0.26) 0%, rgba(180, 83, 9, 0.28) 50%, rgba(234, 88, 12, 0.26) 100%);
    color: #fed7aa;
    border-bottom: 1.5px solid rgba(251, 146, 60, 0.60) !important;
  }}
  tr.woi-orange-divider-row td.woi-orange-divider-td {{
    padding: 0 !important;
    height: 7px !important;
    background: linear-gradient(90deg, #ea580c 0%, #fb923c 50%, #ea580c 100%) !important;
    border: none !important;
    box-shadow: inset 0 1px 0 rgba(255, 237, 213, 0.45), 0 0 10px rgba(249, 115, 22, 0.55);
  }}
  td.woi-td-code {{ font-weight: 900; color: #fbbf24; }}
  td.woi-td-code-cp {{ color: #fb923c; }}
  td.woi-td-desc {{ text-align: left; background: rgba(2, 132, 199, 0.04); }}
  .woi-desc-wrap {{
    font-size: 0.74rem;
    font-weight: 600;
    color: #f8fafc;
    line-height: 1.4;
    white-space: normal;
    word-wrap: break-word;
    overflow-wrap: break-word;
  }}
  td.woi-td-unit {{ font-weight: 700; color: #e2e8f0; }}
  .woi-rate-badge {{
    display: inline-block;
    padding: 2px 7px;
    border-radius: 6px;
    font-size: 0.70rem;
    font-weight: 800;
    white-space: nowrap;
  }}
  .woi-rate-supply {{
    background: rgba(14, 165, 233, 0.20);
    border: 1px solid rgba(56, 189, 248, 0.55);
    color: #7dd3fc;
  }}
  .woi-rate-manpower {{
    background: rgba(168, 85, 247, 0.22);
    border: 1px solid rgba(192, 132, 252, 0.55);
    color: #e9d5ff;
  }}
  .woi-rate-costplus {{
    background: rgba(234, 88, 12, 0.22);
    border: 1px solid rgba(251, 146, 60, 0.65);
    color: #fed7aa;
  }}
  td.woi-td-price {{ font-weight: 900; color: #38bdf8; }}
  td.woi-td-qty {{ font-weight: 900; color: #ffffff; }}
  td.woi-td-total {{
    font-weight: 900;
    color: #34d399;
    background: rgba(16, 185, 129, 0.08);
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
    background: rgba(15, 23, 42, 0.94);
    border-top: 1px solid rgba(148, 163, 184, 0.25);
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
    font-weight: 900;
  }}
  td.woi-subtotal-agr {{ color: #7dd3fc; }}
  td.woi-subtotal-cp {{ color: #fdba74; }}
  tr.woi-total-row td {{
    padding: 8px 10px;
    background: rgba(6, 78, 59, 0.65);
    border-top: 2px solid #28a745;
  }}
  td.woi-total-lbl {{
    text-align: right;
    font-size: 0.82rem;
    font-weight: 900;
    color: #a7f3d0;
    padding-right: 14px;
  }}
  td.woi-total-val {{
    text-align: center;
    font-size: 0.86rem;
    font-weight: 900;
    color: #4ade80;
  }}
</style>
</head>
<body>
<div id="woi-root-container" dir="ltr">
  <div class="woi-top-banner">
    <div class="woi-title-group">
      <span class="woi-main-title">📦 Work Order Items (Unified: Agreement + Cost Plus)</span>
      <span class="woi-sub-badge">Combined summary of Agreement Items &amp; Cost Plus Items • Removing an Agreement item reverts its إضافة (✓) button to red</span>
    </div>
    <div class="woi-actions-group">
      <span class="woi-pill">Items: {total_count} (Agr: {agr_count} + CP: {cp_count})</span>
      <span class="woi-pill woi-pill-agr">Agreement: {agr_subtotal:,.2f} EGP</span>
      <span class="woi-pill woi-pill-cp">Cost Plus: {cp_subtotal:,.2f} EGP</span>
      <span class="woi-pill woi-pill-grand">Grand Total: {grand_total:,.2f} EGP</span>
      <button type="button" id="woi-clear-all-btn" class="woi-clear-btn" title="Remove all Agreement &amp; Cost Plus items from Work Order Items"{' disabled' if total_count == 0 else ''}>
        🗑️ Clear All
      </button>
    </div>
  </div>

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
          <th class="woi-th woi-th-blue">Description</th>
          <th class="woi-th woi-th-orange">Unit</th>
          <th class="woi-th woi-th-orange">Rate Type</th>
          <th class="woi-th woi-th-orange">Unit Rate</th>
          <th class="woi-th woi-th-orange">Quantity</th>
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

  window.addEventListener('load', updateIframeHeight);
  window.addEventListener('resize', updateIframeHeight);
  setTimeout(updateIframeHeight, 60);
  setTimeout(updateIframeHeight, 250);
}})();
</script>
</body>
</html>"""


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
    st.session_state["play_delete_cost_plus_beep"] = False


def _execute_delete_cost_plus_row(del_idx: int) -> None:
    """
    Remove Cost Plus row `del_idx` (1-based), shift subsequent rows down without
    losing any entered values, and decrement `agr_cost_plus_count` by 1.
    Must run before Cost Plus widgets are instantiated in the current rerun.
    """
    cur_count = int(st.session_state.get("agr_cost_plus_count", 0))
    if cur_count <= 0 or del_idx < 1 or del_idx > cur_count:
        return

    field_prefixes = (
        "agr_cp_desc_",
        "cost_plus_unit_",
        "agr_cp_qty_",
        "agr_cp_rate_",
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

    st.session_state["agr_cost_plus_count"] = max(0, cur_count - 1)


@st.dialog(
    "⚠️ تأكيد حذف البند",
    width="small",
    dismissible=True,
    on_dismiss=_dismiss_delete_cost_plus_modal,
)
def _show_delete_cost_plus_dialog() -> None:
    """Centered red confirmation dialog asking the user to confirm deleting a Cost Plus or Agreement item."""
    del_idx = st.session_state.get("pending_delete_cost_plus_idx")
    del_rk = st.session_state.get("pending_delete_agr_rk")
    if del_idx is None and not del_rk:
        return

    st.markdown(
        """
        <div class="cp-del-dialog-marker" style="display:none;"></div>
        <div dir="auto" style="text-align:center; font-size:1.22rem; font-weight:900;
            color:#ffffff; line-height:1.8; padding:12px 6px 20px 6px;
            text-shadow:0 1px 3px rgba(0,0,0,0.35);">
            هل تريد حذف البند؟
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_ok, c_cancel = st.columns(2, gap="medium")
    with c_ok:
        if st.button("موافق", key="cp_del_confirm_btn", **_BTN_STRETCH_KWARGS):
            if del_idx is not None:
                st.session_state["_agr_commit_delete_cost_plus_idx"] = int(del_idx)
            elif del_rk:
                cart_cur = dict(st.session_state.get("agr_cart", {}))
                draft_cur = dict(st.session_state.get("agr_draft", {}))
                cart_cur.pop(str(del_rk), None)
                draft_cur.pop(str(del_rk), None)
                st.session_state["agr_cart"] = cart_cur
                st.session_state["agr_draft"] = draft_cur
                st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["pending_delete_agr_rk"] = None
            st.session_state["play_delete_cost_plus_beep"] = False
            st.rerun()
    with c_cancel:
        if st.button("إلغاء", key="cp_del_cancel_btn", **_BTN_STRETCH_KWARGS):
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["pending_delete_agr_rk"] = None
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

    c_confirm, c_cancel = st.columns(2, gap="medium")
    with c_confirm:
        if st.button("🗑️ تأكيد حذف الـ Work Order", key="wo_del_confirm_btn", **_BTN_STRETCH_KWARGS):
            cur_hist = get_wo_history()
            new_hist = [h for h in cur_hist if str(h.get("id", "")) != sel_id]
            persist_wo_history(new_hist)
            if str(st.session_state.get("agr_wo_editing_id") or "") == sel_id:
                st.session_state["agr_wo_editing_id"] = ""
                st.session_state["agr_wo_editing_number"] = ""
            if isinstance(st.session_state.get("agr_last_wo"), dict) and str(st.session_state["agr_last_wo"].get("id", "")) == sel_id:
                st.session_state["agr_last_wo"] = None
            st.session_state["agr_wo_mgr_pending_del_rec"] = None
            st.session_state["play_delete_wo_beep"] = False
            st.session_state["_agr_reset_wo_mgr_select"] = True
            st.session_state["agr_wo_mgr_notice"] = f"🗑️ تم حذف أمر العمل '{sel_no}' من الذاكرة المحلية بنجاح."
            st.rerun()
    with c_cancel:
        if st.button("إلغاء", key="wo_del_cancel_btn", **_BTN_STRETCH_KWARGS):
            st.session_state["agr_wo_mgr_pending_del_rec"] = None
            st.session_state["play_delete_wo_beep"] = False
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
    grand_total = round(clean_float(prev_rec.get("grand_total", 0.0)), 2)

    out_df = pd.DataFrame(prev_rec.get("items", []))
    out_df = out_df[[c for c in _WO_DISPLAY_COLS if c in out_df.columns]] if not out_df.empty else pd.DataFrame(columns=_WO_DISPLAY_COLS)

    m_c1, m_c2, m_c3, m_c4 = st.columns(4)
    with m_c1:
        st.metric("🔢 Work Order No.", wo_no)
    with m_c2:
        st.metric("📅 Issue Date", issue_dt)
    with m_c3:
        st.metric("📦 Selected Items", f"{len(out_df)} item(s)")
    with m_c4:
        st.metric("💰 Grand Total (EGP)", f"{grand_total:,.2f}")

    st.markdown(
        f"""<div dir="auto" style="padding:8px 12px; margin:4px 0 8px 0; border-radius:8px;
            background:rgba(15,23,42,0.75); border:1px solid rgba(148,163,184,0.32);
            color:#e2e8f0; font-size:0.88rem; display:flex; flex-wrap:wrap; gap:18px;">
            <span><strong>🏗️ Project / Site:</strong> {html.escape(site_val)}</span>
            <span><strong>👷 Contractor:</strong> {html.escape(contractor_val)}</span>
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
            "W.O Qty": st.column_config.NumberColumn("Req. Quantity", format="%.2f"),
            "Unit_Price": st.column_config.NumberColumn("Unit Price", format="%.2f"),
            "Total_Price": st.column_config.NumberColumn("Total Price", format="%.2f"),
        },
        **_DF_STRETCH_KWARGS,
    )

    xlsx_bytes = export_wo_to_excel(prev_rec, out_df)
    safe_fname = re.sub(r"[^A-Za-z0-9_\-]+", "_", wo_no)
    st.download_button(
        label="📥 Download Work Order (.xlsx)",
        data=xlsx_bytes,
        file_name=f"{safe_fname}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        key=f"agr_wo_prev_dl_{prev_rec.get('id', safe_fname)}",
        **_BTN_STRETCH_KWARGS,
    )


# ═════════════════════════════════════════════════════════════════════════════
# Projects / Sites Master List Manager Modal (Add / Rename / Delete)
# ═════════════════════════════════════════════════════════════════════════════

_PROJECT_NONE_OPTION = "لم يتم اختيار مشروع"
_PROJECT_FILTER_ALL = "الكل (All Projects)"


def _dismiss_projects_manager_modal() -> None:
    """Close the Projects / Sites Manager modal and clear pending delete confirmation."""
    st.session_state["agr_projects_mgr_open"] = False
    st.session_state["agr_proj_pending_del_name"] = ""
    st.session_state["play_delete_proj_beep"] = False
    st.session_state["agr_proj_dup_alert_name"] = ""
    st.session_state["agr_proj_dup_alert_key"] = ""


@st.dialog(
    "🏗️ إدارة أسماء المشاريع (Projects / Sites Manager)",
    width="medium",
    dismissible=True,
    on_dismiss=_dismiss_projects_manager_modal,
)
def _show_projects_manager_dialog() -> None:
    """
    Redesigned Projects / Sites Manager modal with 3 cleanly separated modes:
    1) Add Project Name
    2) Rename Project Name (completely separate from delete)
    3) Remove Project Name from Project/Site dropdown (with whistle + red warning confirmation)
    """
    st.markdown(
        """<style>
        /* Balanced Compact RTL Layout for Projects / Sites Manager Dialog (Zero Overlap, Dynamic Height) */
        [data-testid="stDialog"]:has(.proj-mgr-dialog-marker) {
            overflow-y: auto !important;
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
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) > div {
            height: auto !important;
            max-height: none !important;
            overflow: visible !important;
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
            direction: rtl !important;
            text-align: right !important;
        }
        [role="dialog"]:has(.proj-mgr-dialog-marker) [data-testid="stButton"] button {
            min-height: 38px !important;
            padding: 0.30rem 0.75rem !important;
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
            color: #a7f3d0;
        }
        .proj-mgr-hdr-edit {
            background: linear-gradient(135deg, rgba(30, 58, 138, 0.42) 0%, rgba(59, 130, 246, 0.18) 100%);
            border: 1.5px solid rgba(96, 165, 250, 0.55);
            color: #bfdbfe;
        }
        .proj-mgr-hdr-del {
            background: linear-gradient(135deg, rgba(153, 27, 27, 0.42) 0%, rgba(220, 38, 38, 0.18) 100%);
            border: 1.5px solid rgba(248, 113, 113, 0.55);
            color: #fecaca;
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
        .st-key-agr_proj_req_del_btn button {
            background: linear-gradient(135deg, #b91c1c 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fca5a5 !important;
            font-weight: 800 !important;
            border-radius: 8px !important;
            min-height: 38px !important;
        }
        .st-key-agr_proj_req_del_btn button:hover {
            background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
            filter: brightness(1.06) !important;
        }
        .st-key-proj_del_confirm_btn button {
            background: linear-gradient(135deg, #dc2626 0%, #991b1b 100%) !important;
            color: #ffffff !important;
            border: 2px solid #ffffff !important;
            font-weight: 900 !important;
            border-radius: 8px !important;
            min-height: 40px !important;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.35) !important;
        }
        .st-key-proj_del_confirm_btn button:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #7f1d1d 100%) !important;
        }
        .st-key-proj_del_cancel_btn button {
            background: #000000 !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255, 255, 255, 0.78) !important;
            font-weight: 800 !important;
            border-radius: 8px !important;
            min-height: 40px !important;
        }
        .st-key-proj_del_cancel_btn button:hover {
            background: #18181b !important;
        }
        </style><div class="proj-mgr-dialog-marker" style="display:none;"></div>""",
        unsafe_allow_html=True,
    )

    if st.session_state.pop("_agr_clear_proj_add_input", False):
        st.session_state["agr_proj_add_input"] = ""

    if "agr_proj_mgr_tab" not in st.session_state:
        st.session_state["agr_proj_mgr_tab"] = "add"

    active_tab = str(st.session_state.get("agr_proj_mgr_tab") or "add")

    # ── Top Navigation Bar (3 Separate Modes: Add | Rename | Remove from List) ──
    nav_c1, nav_c2, nav_c3 = st.columns([1.0, 1.0, 1.38], gap="small")
    with nav_c1:
        if st.button(
            "➕ إضافة اسم مشروع",
            key="agr_proj_tab_add",
            type=("primary" if active_tab == "add" else "secondary"),
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["agr_proj_mgr_tab"] = "add"
            st.session_state["agr_proj_pending_del_name"] = ""
            st.rerun()
    with nav_c2:
        if st.button(
            "✏️ تعديل اسم مشروع",
            key="agr_proj_tab_edit",
            type=("primary" if active_tab == "edit" else "secondary"),
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["agr_proj_mgr_tab"] = "edit"
            st.session_state["agr_proj_pending_del_name"] = ""
            st.rerun()
    with nav_c3:
        if st.button(
            "🗑️ حذف اسم مشروع من القائمة",
            key="agr_proj_tab_delete",
            type=("primary" if active_tab == "delete" else "secondary"),
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["agr_proj_mgr_tab"] = "delete"
            st.session_state["agr_proj_pending_del_name"] = ""
            st.rerun()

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

    # ═════════════════════════════════════════════════════════════════════════
    # MODE 1: Add New Project Name
    # ═════════════════════════════════════════════════════════════════════════
    if active_tab == "add":
        with st.container(border=True):
            st.markdown(
                '<div class="proj-mgr-card-hdr proj-mgr-hdr-add" dir="auto">'
                '<span>➕ إضافة اسم مشروع جديد</span>'
                '<span style="font-size:0.78rem; opacity:0.9;">يظهر في قائمة Project / Site</span>'
                '</div>',
                unsafe_allow_html=True,
            )
            new_proj_val = st.text_input(
                "اسم المشروع / الموقع الجديد:",
                placeholder="اكتب اسم المشروع أو الموقع...",
                key="agr_proj_add_input",
            )
            if st.button("➕ إضافة إلى قائمة المشاريع", key="agr_proj_add_btn", type="primary", **_BTN_STRETCH_KWARGS):
                cleaned_new = " ".join(str(new_proj_val or "").split()).strip()
                is_dup = bool(cleaned_new) and any(p.lower() == cleaned_new.lower() for p in projects_list)
                if is_dup:
                    st.session_state["agr_proj_dup_alert_name"] = cleaned_new
                    st.session_state["agr_proj_dup_alert_key"] = "agr_proj_add_input"
                    st.rerun()
                ok, msg, _saved = add_project_name(new_proj_val)
                if ok:
                    st.session_state["agr_proj_mgr_notice"] = f"✅ {msg}"
                    st.session_state["_agr_clear_proj_add_input"] = True
                    cur_form_proj = str(st.session_state.get("agr_wo_project_site_input") or "").strip()
                    if not cur_form_proj or cur_form_proj == _PROJECT_NONE_OPTION:
                        st.session_state["_agr_pending_project_site_val"] = cleaned_new
                else:
                    st.session_state["agr_proj_mgr_error"] = f"⚠️ {msg}"
                st.rerun()

    # ═════════════════════════════════════════════════════════════════════════
    # MODE 2: Rename Existing Project Name (Completely Separate from Delete)
    # ═════════════════════════════════════════════════════════════════════════
    elif active_tab == "edit":
        with st.container(border=True):
            st.markdown(
                '<div class="proj-mgr-card-hdr proj-mgr-hdr-edit" dir="auto">'
                '<span>✏️ تعديل اسم مشروع</span>'
                '<span style="font-size:0.78rem; opacity:0.9;">Rename Project / Site</span>'
                '</div>',
                unsafe_allow_html=True,
            )
            if not projects_list:
                st.info("ℹ️ لا توجد مشاريع مسجلة حالياً. انتقل إلى تبويب «➕ إضافة اسم مشروع» لإضافة أول مشروع.")
            else:
                _pending_edit_sel = st.session_state.pop("_agr_pending_proj_edit_select", None)
                if _pending_edit_sel and _pending_edit_sel in projects_list:
                    st.session_state["agr_proj_edit_select"] = _pending_edit_sel
                elif (
                    "agr_proj_edit_select" in st.session_state
                    and st.session_state["agr_proj_edit_select"] not in projects_list
                ):
                    st.session_state["agr_proj_edit_select"] = projects_list[0]

                sel_proj = st.selectbox(
                    "اختر المشروع المراد تعديل اسمه:",
                    options=projects_list,
                    key="agr_proj_edit_select",
                )
                linked_cnt = proj_wo_counts.get(sel_proj.strip().lower(), 0)
                st.markdown(
                    f'<div class="proj-mgr-rtl-caption" dir="rtl">📌 مرتبط حالياً بـ <strong>{linked_cnt}</strong> أمر عمل محفوظ.</div>',
                    unsafe_allow_html=True,
                )

                rename_key = f"agr_proj_rename_input_{hash(sel_proj) & 0xFFFFFFFF}"
                if rename_key not in st.session_state:
                    st.session_state[rename_key] = sel_proj

                renamed_val = st.text_input(
                    "الاسم الجديد للمشروع:",
                    key=rename_key,
                )
                cascade_chk = st.checkbox(
                    "تحديث الاسم تلقائياً في جميع أوامر العمل السابقة المرتبطة به",
                    value=True,
                    key="agr_proj_cascade_chk",
                )

                if st.button("✏️ حفظ تعديل الاسم", key="agr_proj_save_edit_btn", type="primary", **_BTN_STRETCH_KWARGS):
                    cleaned_ren = " ".join(str(renamed_val or "").split()).strip()
                    is_ren_dup = (
                        bool(cleaned_ren)
                        and cleaned_ren.lower() != sel_proj.strip().lower()
                        and any(p.lower() == cleaned_ren.lower() for p in projects_list)
                    )
                    if is_ren_dup:
                        st.session_state["agr_proj_dup_alert_name"] = cleaned_ren
                        st.session_state["agr_proj_dup_alert_key"] = rename_key
                        st.rerun()
                    ok, msg, _upd_cnt = rename_project_name(
                        sel_proj, renamed_val, update_existing_wos=cascade_chk
                    )
                    if ok:
                        new_clean = cleaned_ren
                        st.session_state["agr_proj_mgr_notice"] = f"✅ {msg}"
                        if str(st.session_state.get("agr_wo_project_site_input") or "").strip().lower() == sel_proj.strip().lower():
                            st.session_state["_agr_pending_project_site_val"] = new_clean
                        st.session_state["_agr_pending_proj_edit_select"] = new_clean
                    else:
                        st.session_state["agr_proj_mgr_error"] = f"⚠️ {msg}"
                    st.rerun()

    # ═════════════════════════════════════════════════════════════════════════
    # MODE 3: Remove Project Name from Dropdown (Independent from Project/WOs)
    # ═════════════════════════════════════════════════════════════════════════
    elif active_tab == "delete":
        with st.container(border=True):
            st.markdown(
                '<div class="proj-mgr-card-hdr proj-mgr-hdr-del" dir="auto">'
                '<span>🗑️ إزالة اسم مشروع من القائمة المنسدلة</span>'
                '<span style="font-size:0.78rem; opacity:0.9;">Hide from Project / Site</span>'
                '</div>',
                unsafe_allow_html=True,
            )
            st.markdown(
                """<div dir="rtl" style="padding:5px 9px; margin-bottom:2px; border-radius:7px;
                    background:rgba(30, 58, 138, 0.22); border:1px solid rgba(96, 165, 250, 0.45);
                    color:#dbeafe; font-size:0.79rem; line-height:1.45; text-align:right;">
                    ℹ️ <strong>ملاحظة هامة:</strong> حذف اسم المشروع من هنا يزيله فقط من <strong>القائمة المنسدلة (Project / Site)</strong> عند إنشاء أوامر عمل جديدة، ولا يحذف المشروع نفسه أو أوامر العمل المحفوظة سابقاً.
                </div>""",
                unsafe_allow_html=True,
            )
            if not projects_list:
                st.markdown(
                    '<div class="proj-mgr-rtl-caption" dir="rtl">ℹ️ لا توجد أسماء مشاريع في القائمة المنسدلة حالياً.</div>',
                    unsafe_allow_html=True,
                )
            else:
                if (
                    "agr_proj_del_select" in st.session_state
                    and st.session_state["agr_proj_del_select"] not in projects_list
                ):
                    st.session_state["agr_proj_del_select"] = projects_list[0]

                sel_del_proj = st.selectbox(
                    "اختر اسم المشروع المراد إزالته من القائمة المنسدلة:",
                    options=projects_list,
                    key="agr_proj_del_select",
                )
                del_linked_cnt = proj_wo_counts.get(sel_del_proj.strip().lower(), 0)
                st.markdown(
                    f'<div class="proj-mgr-rtl-caption" dir="rtl">📄 عدد أوامر العمل المحفوظة باسم هذا المشروع: <strong>{del_linked_cnt}</strong> (ستبقى محفوظة بالكامل).</div>',
                    unsafe_allow_html=True,
                )

                pending_del_proj = str(st.session_state.get("agr_proj_pending_del_name") or "").strip()
                if pending_del_proj != sel_del_proj:
                    if st.button(
                        "🗑️ حذف اسم المشروع من القائمة",
                        key="agr_proj_req_del_btn",
                        **_BTN_STRETCH_KWARGS,
                    ):
                        st.session_state["agr_proj_pending_del_name"] = sel_del_proj
                        st.session_state["play_delete_proj_beep"] = True
                        st.rerun()
                else:
                    # Play whistle warning sound once & display compact RTL red confirmation box
                    if st.session_state.get("play_delete_proj_beep", False):
                        st.session_state["play_delete_proj_beep"] = False
                        play_warning_sound(force=True)
                    st.markdown(
                        f"""<div dir="rtl" style="padding:8px 12px; margin:2px 0 4px 0; border-radius:10px;
                            background:linear-gradient(145deg, #dc3545 0%, #b91c1c 100%);
                            border:2px solid #fca5a5; color:#ffffff; text-align:center;
                            box-shadow:0 6px 18px rgba(220, 53, 69, 0.42);">
                            <div style="font-size:0.96rem; font-weight:900; margin-bottom:2px;">
                                ⚠️ تأكيد حذف اسم المشروع من القائمة المنسدلة
                            </div>
                            <div style="font-size:0.88rem; font-weight:800;">
                                هل أنت متأكد من إزالة <strong>'{html.escape(sel_del_proj)}'</strong> من قائمة Project / Site؟
                            </div>
                            <div style="font-size:0.78rem; font-weight:600; color:#fee2e2; margin-top:2px;">
                                لن يتم حذف المشروع أو أوامر العمل السابقة — سيختفي الاسم فقط من اختيارات القائمة المنسدلة.
                            </div>
                        </div>""",
                        unsafe_allow_html=True,
                    )
                    dc1, dc2 = st.columns(2, gap="small")
                    with dc1:
                        if st.button("🗑️ تأكيد الحذف من القائمة", key="proj_del_confirm_btn", **_BTN_STRETCH_KWARGS):
                            ok, msg = delete_project_name(sel_del_proj)
                            if ok:
                                st.session_state["agr_proj_mgr_notice"] = f"🗑️ {msg}"
                                if str(st.session_state.get("agr_wo_project_site_input") or "").strip().lower() == sel_del_proj.strip().lower():
                                    st.session_state["_agr_pending_project_site_val"] = _PROJECT_NONE_OPTION
                            else:
                                st.session_state["agr_proj_mgr_error"] = f"⚠️ {msg}"
                            st.session_state["agr_proj_pending_del_name"] = ""
                            st.rerun()
                    with dc2:
                        if st.button("إلغاء", key="proj_del_cancel_btn", **_BTN_STRETCH_KWARGS):
                            st.session_state["agr_proj_pending_del_name"] = ""
                            st.rerun()

    # ── Bottom Summary of Current Names in Project / Site Dropdown ──
    if projects_list:
        pills_html = "".join(
            f'<span style="display:inline-flex; align-items:center; gap:4px; padding:2px 8px; border-radius:999px; '
            f'background:rgba(30,58,138,0.28); border:1px solid rgba(96,165,250,0.45); color:#e2e8f0; '
            f'font-size:0.78rem; font-weight:700;">🏗️ {html.escape(p)} '
            f'<span style="color:#93c5fd;">({proj_wo_counts.get(p.strip().lower(), 0)} W.O)</span></span>'
            for p in projects_list
        )
        st.markdown(
            f"""<div dir="rtl" style="margin-top:2px; padding-top:6px; text-align:right;
                border-top:1px solid rgba(148,163,184,0.28); height:auto;">
                <div style="font-weight:800; font-size:0.84rem; margin-bottom:5px;">
                    📋 الأسماء المسجلة في القائمة المنسدلة ({len(projects_list)}):
                </div>
                <div class="proj-mgr-pills-wrap">{pills_html}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            """<div dir="rtl" style="margin-top:2px; padding-top:6px; text-align:right;
                border-top:1px solid rgba(148,163,184,0.28); color:#94a3b8; font-size:0.82rem;">
                📋 القائمة المنسدلة فارغة حالياً — أضف أسماء مشاريعك من تبويب «➕ إضافة اسم مشروع».
            </div>""",
            unsafe_allow_html=True,
        )

    dup_alert_name = str(st.session_state.pop("agr_proj_dup_alert_name", "") or "").strip()
    dup_alert_key = str(st.session_state.pop("agr_proj_dup_alert_key", "agr_proj_add_input") or "agr_proj_add_input")
    if dup_alert_name:
        play_warning_sound(force=True)
        _render_project_duplicate_error_modal(dup_alert_name, target_input_key=dup_alert_key)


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
            background: linear-gradient(150deg, #f8fafc 0%, #e2e8f0 48%, #dbeafe 100%) !important;
            background-color: #f1f5f9 !important;
            border: 3.5px solid #f59e0b !important;
            outline: 2.5px solid #38bdf8 !important;
            outline-offset: 2px !important;
            border-radius: 20px !important;
            box-shadow: 0 0 38px rgba(245, 158, 11, 0.50), 0 0 22px rgba(56, 189, 248, 0.45), 0 28px 72px rgba(0, 0, 0, 0.80) !important;
            color: #0f172a !important;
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
        /* Centered Vibrant Gold Title Bar inside Cost Plus AI Assistant Dialog */
        [data-testid="stDialog"]:has(.cp-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.cp-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.cp-ai-dialog-marker) [data-testid="stDialogHeader"],
        [role="dialog"]:has(.cp-ai-dialog-marker) header {
            width: 100% !important;
            display: flex !important;
            justify-content: center !important;
            align-items: center !important;
            text-align: center !important;
            background: linear-gradient(90deg, #0f172a 0%, #1e3a8a 50%, #0f172a 100%) !important;
            border: 1.5px solid #f59e0b !important;
            border-radius: 14px !important;
            padding: 10px 44px 10px 18px !important;
            margin-bottom: 14px !important;
            color: #fde047 !important;
            font-size: 1.32rem !important;
            font-weight: 900 !important;
            text-shadow: 0 2px 10px rgba(250, 204, 21, 0.45), 0 1px 3px rgba(0, 0, 0, 0.55) !important;
        }
        [role="dialog"]:has(.cp-ai-dialog-marker) [slot="title"] *,
        [role="dialog"]:has(.cp-ai-dialog-marker) h1,
        [role="dialog"]:has(.cp-ai-dialog-marker) h2,
        [role="dialog"]:has(.cp-ai-dialog-marker) h3 {
            color: #fde047 !important;
            font-weight: 900 !important;
            text-align: center !important;
            justify-content: center !important;
        }
        [role="dialog"]:has(.cp-ai-dialog-marker) button[aria-label="Close"] {
            color: #fde047 !important;
            background: #0f172a !important;
            border: 1.5px solid #f59e0b !important;
            border-radius: 50% !important;
        }
        [role="dialog"]:has(.cp-ai-dialog-marker) button[aria-label="Close"]:hover {
            background: #1e3a8a !important;
            color: #ffffff !important;
        }
        /* Proposal 1 Panel — Sapphire Cyan */
        .st-key-cp_ai_prop_card_1 {
            background: linear-gradient(150deg, rgba(12, 74, 110, 0.92) 0%, rgba(7, 89, 133, 0.86) 100%) !important;
            border: 2px solid #38bdf8 !important;
            border-radius: 14px !important;
            padding: 12px 14px !important;
            margin-bottom: 12px !important;
            box-shadow: 0 8px 22px rgba(2, 132, 199, 0.32) !important;
        }
        .st-key-cp_ai_prop_card_1 button {
            background: linear-gradient(135deg, #0284c7 0%, #0ea5e9 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #bae6fd !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
        }
        /* Proposal 2 Panel — Emerald Teal */
        .st-key-cp_ai_prop_card_2 {
            background: linear-gradient(150deg, rgba(6, 78, 59, 0.92) 0%, rgba(17, 94, 89, 0.86) 100%) !important;
            border: 2px solid #34d399 !important;
            border-radius: 14px !important;
            padding: 12px 14px !important;
            margin-bottom: 12px !important;
            box-shadow: 0 8px 22px rgba(16, 185, 129, 0.30) !important;
        }
        .st-key-cp_ai_prop_card_2 button {
            background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #a7f3d0 !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
        }
        /* Proposal 3 Panel — Warm Plum / Copper Rose */
        .st-key-cp_ai_prop_card_3 {
            background: linear-gradient(150deg, rgba(112, 26, 117, 0.90) 0%, rgba(154, 52, 18, 0.84) 100%) !important;
            border: 2px solid #f472b6 !important;
            border-radius: 14px !important;
            padding: 12px 14px !important;
            margin-bottom: 12px !important;
            box-shadow: 0 8px 22px rgba(219, 39, 119, 0.30) !important;
        }
        .st-key-cp_ai_prop_card_3 button {
            background: linear-gradient(135deg, #db2777 0%, #ea580c 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fbcfe8 !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
        }
        .cp-ai-prop-text {
            margin-top: 8px;
            padding: 10px 13px;
            border-radius: 9px;
            background: rgba(15, 23, 42, 0.45);
            border: 1px solid rgba(255, 255, 255, 0.18);
            color: #ffffff;
            font-size: 0.95rem;
            font-weight: 600;
            line-height: 1.6;
            white-space: pre-wrap;
            word-break: break-word;
            unicode-bidi: isolate;
        }
        .st-key-cp_ai_close_btn button,
        .st-key-cp_ai_close_empty_btn button {
            background: #0f172a !important;
            color: #f8fafc !important;
            border: 1.5px solid rgba(196, 181, 253, 0.65) !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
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

    _badge_colors = [
        ("#7dd3fc", "rgba(14, 165, 233, 0.28)"),
        ("#6ee7b7", "rgba(16, 185, 129, 0.28)"),
        ("#fbcfe8", "rgba(236, 72, 153, 0.28)"),
    ]
    for p_idx, prop in enumerate(proposals, start=1):
        p_label = str(prop.get("label") or f"Proposal {p_idx}")
        p_text = str(prop.get("text") or "")
        b_col, b_bg = _badge_colors[(p_idx - 1) % len(_badge_colors)]
        card_key = f"cp_ai_prop_card_{p_idx}" if p_idx <= 3 else f"cp_ai_prop_card_{((p_idx - 1) % 3) + 1}"
        p_dir = _detect_text_dir(p_text)
        p_align = "right" if p_dir == "rtl" else "left"
        with st.container(key=card_key):
            pc1, pc2 = st.columns([3.3, 1.1], vertical_alignment="center")
            with pc1:
                st.markdown(
                    f"""<div dir="auto" style="display:inline-block;
                        padding:4px 12px; border-radius:999px; background:{b_bg};
                        border:1.5px solid {b_col}; color:#ffffff; font-size:0.86rem; font-weight:900;">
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
        /* Luminous Frosted Pearl-Silver Outer Panel for Work Order AI Assistant Dialog (High-Contrast Executive Theme) */
        [data-testid="stDialog"]:has(.wo-ai-dialog-marker) [role="dialog"],
        [role="dialog"]:has(.wo-ai-dialog-marker),
        [data-testid="stDialog"]:has(.wo-ai-dialog-marker) > div:has([role="dialog"]) {
            background: linear-gradient(150deg, #f8fafc 0%, #e2e8f0 48%, #dbeafe 100%) !important;
            background-color: #f1f5f9 !important;
            border: 3.5px solid #f59e0b !important;
            outline: 2.5px solid #38bdf8 !important;
            outline-offset: 2px !important;
            border-radius: 20px !important;
            box-shadow: 0 0 38px rgba(245, 158, 11, 0.50), 0 0 22px rgba(56, 189, 248, 0.45), 0 28px 72px rgba(0, 0, 0, 0.80) !important;
            color: #0f172a !important;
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
        /* Centered Vibrant Gold Title Bar inside Work Order AI Assistant Dialog */
        [data-testid="stDialog"]:has(.wo-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.wo-ai-dialog-marker) [slot="title"],
        [role="dialog"]:has(.wo-ai-dialog-marker) [data-testid="stDialogHeader"],
        [role="dialog"]:has(.wo-ai-dialog-marker) header {
            width: 100% !important;
            display: flex !important;
            justify-content: center !important;
            align-items: center !important;
            text-align: center !important;
            background: linear-gradient(90deg, #0f172a 0%, #1e3a8a 50%, #0f172a 100%) !important;
            border: 1.5px solid #f59e0b !important;
            border-radius: 14px !important;
            padding: 10px 44px 10px 18px !important;
            margin-bottom: 14px !important;
            color: #fde047 !important;
            font-size: 1.32rem !important;
            font-weight: 900 !important;
            text-shadow: 0 2px 10px rgba(250, 204, 21, 0.45), 0 1px 3px rgba(0, 0, 0, 0.55) !important;
        }
        [role="dialog"]:has(.wo-ai-dialog-marker) [slot="title"] *,
        [role="dialog"]:has(.wo-ai-dialog-marker) h1,
        [role="dialog"]:has(.wo-ai-dialog-marker) h2,
        [role="dialog"]:has(.wo-ai-dialog-marker) h3 {
            color: #fde047 !important;
            font-weight: 900 !important;
            text-align: center !important;
            justify-content: center !important;
        }
        [role="dialog"]:has(.wo-ai-dialog-marker) button[aria-label="Close"] {
            color: #fde047 !important;
            background: #0f172a !important;
            border: 1.5px solid #f59e0b !important;
            border-radius: 50% !important;
        }
        [role="dialog"]:has(.wo-ai-dialog-marker) button[aria-label="Close"]:hover {
            background: #1e3a8a !important;
            color: #ffffff !important;
        }
        /* Proposal 1 Panel — Sapphire Cyan */
        .st-key-wo_ai_prop_card_1 {
            background: linear-gradient(150deg, rgba(12, 74, 110, 0.92) 0%, rgba(7, 89, 133, 0.86) 100%) !important;
            border: 2px solid #38bdf8 !important;
            border-radius: 14px !important;
            padding: 12px 14px !important;
            margin-bottom: 12px !important;
            box-shadow: 0 8px 22px rgba(2, 132, 199, 0.32) !important;
        }
        .st-key-wo_ai_prop_card_1 button {
            background: linear-gradient(135deg, #0284c7 0%, #0ea5e9 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #bae6fd !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
        }
        /* Proposal 2 Panel — Emerald Teal */
        .st-key-wo_ai_prop_card_2 {
            background: linear-gradient(150deg, rgba(6, 78, 59, 0.92) 0%, rgba(17, 94, 89, 0.86) 100%) !important;
            border: 2px solid #34d399 !important;
            border-radius: 14px !important;
            padding: 12px 14px !important;
            margin-bottom: 12px !important;
            box-shadow: 0 8px 22px rgba(16, 185, 129, 0.30) !important;
        }
        .st-key-wo_ai_prop_card_2 button {
            background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #a7f3d0 !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
        }
        /* Proposal 3 Panel — Warm Plum / Copper Rose */
        .st-key-wo_ai_prop_card_3 {
            background: linear-gradient(150deg, rgba(112, 26, 117, 0.90) 0%, rgba(154, 52, 18, 0.84) 100%) !important;
            border: 2px solid #f472b6 !important;
            border-radius: 14px !important;
            padding: 12px 14px !important;
            margin-bottom: 12px !important;
            box-shadow: 0 8px 22px rgba(219, 39, 119, 0.30) !important;
        }
        .st-key-wo_ai_prop_card_3 button {
            background: linear-gradient(135deg, #db2777 0%, #ea580c 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fbcfe8 !important;
            font-weight: 900 !important;
            border-radius: 9px !important;
        }
        .wo-ai-prop-text {
            margin-top: 8px;
            padding: 10px 13px;
            border-radius: 9px;
            background: rgba(15, 23, 42, 0.45);
            border: 1px solid rgba(255, 255, 255, 0.18);
            color: #ffffff;
            font-size: 0.95rem;
            font-weight: 600;
            line-height: 1.6;
            white-space: pre-wrap;
            word-break: break-word;
            unicode-bidi: isolate;
        }
        .st-key-wo_ai_close_btn button,
        .st-key-wo_ai_close_empty_btn button {
            background: #0f172a !important;
            color: #f8fafc !important;
            border: 1.5px solid rgba(196, 181, 253, 0.65) !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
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

    _badge_colors = [
        ("#7dd3fc", "rgba(14, 165, 233, 0.28)"),
        ("#6ee7b7", "rgba(16, 185, 129, 0.28)"),
        ("#fbcfe8", "rgba(236, 72, 153, 0.28)"),
    ]
    for p_idx, prop in enumerate(proposals, start=1):
        p_label = str(prop.get("label") or f"Proposal {p_idx}")
        p_text = str(prop.get("text") or "")
        b_col, b_bg = _badge_colors[(p_idx - 1) % len(_badge_colors)]
        card_key = f"wo_ai_prop_card_{p_idx}" if p_idx <= 3 else f"wo_ai_prop_card_{((p_idx - 1) % 3) + 1}"
        p_dir = _detect_text_dir(p_text)
        p_align = "right" if p_dir == "rtl" else "left"
        with st.container(key=card_key):
            pc1, pc2 = st.columns([3.3, 1.1], vertical_alignment="center")
            with pc1:
                st.markdown(
                    f"""<div dir="auto" style="display:inline-block;
                        padding:4px 12px; border-radius:999px; background:{b_bg};
                        border:1.5px solid {b_col}; color:#ffffff; font-size:0.86rem; font-weight:900;">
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
            st.session_state[f"agr_cp_desc_{int(_upd_idx)}"] = str(_upd_txt or "")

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
        _rec = migrate_wo_record(_pending_wo_load)
        if _rec is not None:
            st.session_state["agr_wo_editing_id"] = _rec["id"]
            st.session_state["agr_wo_editing_number"] = _rec["wo_number"]
            st.session_state["agr_wo_number_input"] = _rec["wo_number"]
            try:
                st.session_state["agr_wo_issue_date_input"] = datetime.date.fromisoformat(
                    str(_rec.get("issue_date") or "")[:10]
                )
            except Exception:
                st.session_state["agr_wo_issue_date_input"] = datetime.date.today()
            _loaded_ps = str(_rec.get("project_site") or "").strip()
            st.session_state["agr_wo_project_site_input"] = _loaded_ps if _loaded_ps else _PROJECT_NONE_OPTION
            st.session_state["agr_wo_contractor_input"] = _rec.get("contractor", "")
            st.session_state["agr_wo_duration_input"] = _rec.get("duration", "")
            st.session_state["agr_wo_work_desc"] = _rec.get("work_description", "")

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

            for _i_idx, _it in enumerate(_rec.get("items", []), start=1):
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
            st.session_state["agr_cost_plus_count"] = len(_cp_rows_to_load)
            for _cp_i, _cp_it in enumerate(_cp_rows_to_load, start=1):
                st.session_state[f"agr_cp_desc_{_cp_i}"] = clean_cell_str(_cp_it.get("Description", ""))
                _u_val = clean_cell_str(_cp_it.get("Unit", ""))
                if _u_val and _u_val != "—":
                    st.session_state[f"cost_plus_unit_{_cp_i}"] = _u_val
                st.session_state[f"agr_cp_qty_{_cp_i}"] = round(clean_float(_cp_it.get("W.O Qty", 0.0), 0.0), 2)
                st.session_state[f"agr_cp_rate_{_cp_i}"] = round(clean_float(_cp_it.get("Unit_Price", 0.0), 0.0), 2)

            st.session_state["agr_last_wo"] = _rec
            _clear_wo_ai_proposals()
            st.session_state["agr_wo_success_msg"] = (
                f"📂 Loaded saved Work Order '{_rec['wo_number']}' into the workspace for review & editing."
            )

    if st.session_state.pop("_agr_pending_wo_cancel_edit", False):
        st.session_state["agr_wo_editing_id"] = ""
        st.session_state["agr_wo_editing_number"] = ""
        st.session_state["agr_wo_number_input"] = suggest_next_wo_number(get_wo_history())
        st.session_state["agr_wo_success_msg"] = "🆕 Switched back to New Work Order mode."

    if st.session_state.pop("_agr_pending_wo_reset_after_save", False):
        # Clear Agreement Cart, Draft, Search, Filter & Pagination so Agreement Items returns to initial fresh state
        st.session_state["agr_cart"] = {}
        st.session_state["agr_draft"] = {}
        st.session_state["agr_cart_sync_payload"] = ""
        st.session_state["agr_search_query"] = ""
        st.session_state["agr_section_filter"] = "Show all"
        st.session_state["agr_page"] = 1
        st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
        # Clear all Cost Plus rows & inputs
        _execute_clear_all_cost_plus()
        # Reset Work Order Generation Form inputs for a new Work Order
        st.session_state["agr_wo_editing_id"] = ""
        st.session_state["agr_wo_editing_number"] = ""
        st.session_state["agr_wo_issue_date_input"] = datetime.date.today()
        st.session_state["agr_wo_project_site_input"] = _PROJECT_NONE_OPTION
        st.session_state["agr_wo_contractor_input"] = ""
        st.session_state["agr_wo_duration_input"] = ""
        st.session_state["agr_wo_work_desc"] = ""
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

    # ── 2. Persistent Change-Detection Warning Banner ──
    chg_df_live: pd.DataFrame = st.session_state.get("agr_changelog", pd.DataFrame())
    if isinstance(chg_df_live, pd.DataFrame) and not chg_df_live.empty:
        st.warning(
            f"⚠️ **{len(chg_df_live)} change(s) detected in the Agreement Excel file compared to the previous cached version!** "
            "Review the details below."
        )
        chg_exp_kwargs: Dict[str, Any] = {"expanded": False}
        if _EXPANDER_SUPPORTS_ON_CHANGE:
            chg_exp_kwargs["key"] = "agr_changes_exp"
            chg_exp_kwargs["on_change"] = "rerun"
        with st.expander(f"🔎 View Detected Changes ({len(chg_df_live)} change(s))", **chg_exp_kwargs):
            if (not _EXPANDER_SUPPORTS_ON_CHANGE) or st.session_state.get("agr_changes_exp", False):
                st.dataframe(chg_df_live, hide_index=True, **_DF_STRETCH_KWARGS)
                if st.button("✔️ Dismiss Changes Banner", key="agr_dismiss_chg_btn"):
                    st.session_state["agr_changelog"] = pd.DataFrame()
                    st.rerun()

    # ── 3. Direct Excel Upload Control ──
    uploaded_xlsx = st.file_uploader(
        "📤 Upload Agreement Excel File (.xlsx):",
        type=["xlsx"],
        key="agr_file_uploader",
    )
    if uploaded_xlsx is None:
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

        _has_persisted_up, _persisted_meta, _ = is_uploaded_file_synced(
            st.session_state["agr_excel_path"]
        )
        if _has_persisted_up and isinstance(_persisted_meta, dict):
            _p_fname = str(_persisted_meta.get("filename") or "agreement.xlsx")
            _p_rows = int(_persisted_meta.get("rows_count") or 0)
            _p_at = str(_persisted_meta.get("uploaded_at") or "")
            try:
                _p_kb = os.path.getsize(st.session_state["agr_excel_path"]) / 1024.0
                _p_size_txt = f"{_p_kb:.1f} KB"
            except Exception:
                _p_size_txt = ""
            c_up_chip, c_up_rm = st.columns([5.2, 0.8], gap="small")
            with c_up_chip:
                st.markdown(
                    f"""<div dir="ltr" style="direction:ltr; display:flex; align-items:center; justify-content:space-between;
                        padding:7px 14px; border-radius:8px; margin-top:-6px; margin-bottom:6px;
                        background:rgba(16,185,129,0.12); border:1.5px solid rgba(16,185,129,0.55); color:#d1fae5;
                        font-size:0.88rem; font-weight:700;">
                        <span>📄 <strong style="color:#ffffff;">{html.escape(_p_fname)}</strong>
                            {f' &nbsp;•&nbsp; <span style="color:#94a3b8;">{_p_size_txt}</span>' if _p_size_txt else ''}
                            &nbsp;•&nbsp; <span style="color:#6ee7b7;">{_p_rows} items</span>
                        </span>
                        <span style="color:#34d399; font-size:0.82rem;">✅ Uploaded &amp; Synced{f' ({html.escape(_p_at)})' if _p_at else ''}</span>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with c_up_rm:
                if st.button("✕", key="agr_remove_uploaded_file_btn", help="Remove uploaded Excel file", **_BTN_STRETCH_KWARGS):
                    st.session_state["agr_uploader_had_file"] = False
                    st.session_state["agr_last_processed_upload_token"] = None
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
    else:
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
        if (code_val_r == "") and (unit_val_r == "") and all_prices_empty_r and (desc_val_r != ""):
            current_section = desc_val_r
            if desc_val_r not in seen_sections:
                seen_sections.add(desc_val_r)
                section_titles.append(desc_val_r)
        row_copy["_section_title"] = current_section
        all_rows.append(row_copy)
    full_df = pd.DataFrame(all_rows)

    # ── 4. Styled Panel 1: Agreement Items (Sapphire Blue Theme) ──
    st.markdown(
        """<style>
        /* Panel 1: Agreement Items — Light Green Theme */
        .st-key-agr_items_panel {
            background: linear-gradient(160deg, #dcfce7 0%, #bbf7d0 52%, #d1fae5 100%) !important;
            border: 2px solid #22c55e !important;
            border-radius: 16px !important;
            padding: 16px 18px 14px 18px !important;
            margin: 6px 0 18px 0 !important;
            box-shadow: 0 12px 30px rgba(34, 197, 94, 0.24), inset 0 1px 0 rgba(255, 255, 255, 0.65) !important;
        }
        .st-key-agr_items_panel label,
        .st-key-agr_items_panel label p {
            color: #064e3b !important;
            font-weight: 800 !important;
        }
        .agr-panel-hdr {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            padding: 10px 14px;
            margin-bottom: 10px;
            border-radius: 11px;
            background: linear-gradient(135deg, rgba(22, 163, 74, 0.16) 0%, rgba(16, 185, 129, 0.14) 100%);
            border: 1.5px solid rgba(22, 163, 74, 0.45);
            direction: ltr;
        }
        .agr-panel-title {
            font-size: 1.08rem;
            font-weight: 900;
            color: #064e3b;
            letter-spacing: 0.01em;
        }
        .agr-panel-sub {
            font-size: 0.79rem;
            font-weight: 700;
            color: #166534;
        }
        .agr-panel-pill {
            padding: 4px 12px;
            border-radius: 999px;
            background: #15803d;
            border: 1px solid #166534;
            color: #ffffff;
            font-size: 0.78rem;
            font-weight: 800;
            white-space: nowrap;
        }
        /* Panel 2: Cost Plus Items — Matching Light Green Theme */
        .st-key-cost_plus_panel {
            background: linear-gradient(160deg, #dcfce7 0%, #bbf7d0 52%, #d1fae5 100%) !important;
            border: 2px solid #22c55e !important;
            border-radius: 16px !important;
            padding: 16px 18px 16px 18px !important;
            margin: 6px 0 18px 0 !important;
            box-shadow: 0 12px 30px rgba(34, 197, 94, 0.24), inset 0 1px 0 rgba(255, 255, 255, 0.65) !important;
        }
        .st-key-cost_plus_panel label,
        .st-key-cost_plus_panel label p {
            color: #064e3b !important;
            font-weight: 800 !important;
        }
        /* Inner Dark Navy Table Container Inside Cost Plus Panel (Matching Agreement Items Table) */
        .st-key-cp_items_inner_table {
            background: linear-gradient(180deg, #111c33 0%, #0f172a 100%) !important;
            border: 2px solid #10b981 !important;
            border-radius: 12px !important;
            padding: 10px 12px 12px 12px !important;
            margin-top: 10px !important;
            box-shadow: 0 8px 24px rgba(15, 23, 42, 0.42) !important;
        }
        .cp-panel-hdr {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            padding: 10px 14px;
            margin-bottom: 12px;
            border-radius: 11px;
            background: linear-gradient(135deg, rgba(22, 163, 74, 0.16) 0%, rgba(16, 185, 129, 0.14) 100%);
            border: 1.5px solid rgba(22, 163, 74, 0.45);
            direction: ltr;
        }
        .cp-panel-title {
            font-size: 1.08rem;
            font-weight: 900;
            color: #064e3b;
            letter-spacing: 0.01em;
        }
        .cp-panel-sub {
            font-size: 0.79rem;
            font-weight: 700;
            color: #166534;
        }
        .cp-panel-pill {
            padding: 4px 12px;
            border-radius: 999px;
            background: #15803d;
            border: 1px solid #166534;
            color: #ffffff;
            font-size: 0.78rem;
            font-weight: 800;
            white-space: nowrap;
        }
        /* Outer Distinctive Royal Sapphire Blue & Gold Frame Wrapping Work Order Items & Generation Form */
        .st-key-wo_combined_outer_frame {
            background: linear-gradient(155deg, #172554 0%, #1e3a8a 46%, #0f172a 100%) !important;
            border: 2.5px solid #f59e0b !important;
            border-radius: 18px !important;
            padding: 18px 20px 18px 20px !important;
            margin: 10px 0 20px 0 !important;
            box-shadow: 0 16px 40px rgba(30, 58, 138, 0.50), inset 0 1px 0 rgba(251, 191, 36, 0.30) !important;
        }
        .wo-outer-frame-hdr {
            display: flex;
            align-items: center;
            justify-content: space-between;
            flex-wrap: wrap;
            gap: 8px;
            padding: 9px 14px;
            margin-bottom: 12px;
            border-radius: 10px;
            background: linear-gradient(90deg, rgba(245, 158, 11, 0.22) 0%, rgba(56, 189, 248, 0.18) 100%);
            border: 1.5px solid rgba(251, 191, 36, 0.55);
            color: #fef3c7;
            font-size: 0.94rem;
            font-weight: 900;
            direction: ltr;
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
            color: #86efac;
            border: 1.5px solid rgba(74, 222, 128, 0.60);
            border-bottom: 5px double #4ade80;
        }
        .section-center-title-cp {
            color: #86efac;
            border: 1.5px solid rgba(74, 222, 128, 0.60);
            border-bottom: 5px double #4ade80;
        }
        .section-center-title-wo {
            color: #fde68a;
            border: 1.5px solid rgba(251, 191, 36, 0.72);
            border-bottom: 5px double #f59e0b;
        }
        /* Prominent Bold Styling for 'Generate & Review Work Order' Primary Button */
        .st-key-agr_wo_generate_submit_btn button {
            min-height: 54px !important;
            border-radius: 12px !important;
            border: 2px solid #fdba74 !important;
            box-shadow: 0 8px 24px rgba(234, 88, 12, 0.45) !important;
            transition: transform 0.14s ease, filter 0.15s ease, box-shadow 0.15s ease !important;
        }
        .st-key-agr_wo_generate_submit_btn button,
        .st-key-agr_wo_generate_submit_btn button p {
            font-size: 1.24rem !important;
            font-weight: 900 !important;
            letter-spacing: 0.02em !important;
            color: #ffffff !important;
            text-shadow: 0 1px 4px rgba(0, 0, 0, 0.38) !important;
        }
        .st-key-agr_wo_generate_submit_btn button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 10px 28px rgba(249, 115, 22, 0.60) !important;
        }
        /* Work Order Form AI Buttons — Unified Vibrant Magenta-Violet Pill Gradient */
        .st-key-agr_wo_ai_translate_btn button,
        div[class*="st-key-agr_wo_ai_translate_btn"] button,
        .st-key-agr_wo_ai_refine_btn button,
        div[class*="st-key-agr_wo_ai_refine_btn"] button {
            background: linear-gradient(135deg, #9333ea 0%, #c026d3 52%, #ec4899 100%) !important;
            background-image: linear-gradient(135deg, #9333ea 0%, #c026d3 52%, #ec4899 100%) !important;
            color: #ffffff !important;
            border: 2px solid #f5d0fe !important;
            font-weight: 900 !important;
            font-size: 0.98rem !important;
            border-radius: 999px !important;
            min-height: 46px !important;
            box-shadow: 0 6px 18px rgba(192, 38, 211, 0.40), inset 0 1px 0 rgba(255, 255, 255, 0.32) !important;
            transition: transform 0.15s ease, filter 0.15s ease, box-shadow 0.15s ease !important;
        }
        .st-key-agr_wo_ai_translate_btn button p,
        div[class*="st-key-agr_wo_ai_translate_btn"] button p,
        .st-key-agr_wo_ai_refine_btn button p,
        div[class*="st-key-agr_wo_ai_refine_btn"] button p {
            color: #ffffff !important;
            font-weight: 900 !important;
            font-size: 0.98rem !important;
            text-shadow: 0 1px 3px rgba(0, 0, 0, 0.32) !important;
        }
        .st-key-agr_wo_ai_translate_btn button:hover,
        div[class*="st-key-agr_wo_ai_translate_btn"] button:hover,
        .st-key-agr_wo_ai_refine_btn button:hover,
        div[class*="st-key-agr_wo_ai_refine_btn"] button:hover {
            filter: brightness(1.14) !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 8px 24px rgba(236, 72, 153, 0.58), inset 0 1px 0 rgba(255, 255, 255, 0.42) !important;
        }
        /* Panel 3: Unified Work Order Items — Deep Emerald Green */
        .st-key-wo_items_unified_panel {
            background: linear-gradient(160deg, rgba(6, 46, 36, 0.94) 0%, rgba(10, 62, 46, 0.86) 52%, rgba(12, 26, 26, 0.96) 100%) !important;
            border: 2px solid rgba(52, 211, 153, 0.62) !important;
            border-radius: 14px !important;
            padding: 14px 16px 12px 16px !important;
            margin: 0 0 14px 0 !important;
            box-shadow: 0 10px 26px rgba(16, 185, 129, 0.20), inset 0 1px 0 rgba(110, 231, 183, 0.24) !important;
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

    st.markdown(
        '<div class="section-center-wrap"><div class="section-center-title section-center-title-agr">📋 Agreement Items</div></div>',
        unsafe_allow_html=True,
    )
    with st.container(key="agr_items_panel"):
        st.markdown(
            f"""<div class="agr-panel-hdr">
                <div>
                    <div class="agr-panel-title">📋 Agreement Items</div>
                    <div class="agr-panel-sub">Search, filter by category, choose rate type &amp; quantity, and click ✓ to add to Work Order Items</div>
                </div>
                <span class="agr-panel-pill">Loaded Rows: {len(full_df)}</span>
            </div>""",
            unsafe_allow_html=True,
        )

        c_srch, c_flt, c_cart_info = st.columns([2.4, 1.6, 1.0], gap="small")

        with c_srch:
            st.session_state.setdefault("agr_search_query", "")
            st.text_input(
                "🔎 Search (Item, Description, Unit...) and create W.O",
                key="agr_search_query",
                placeholder="e.g. C.009, plastering, brick, M2...",
            )

        with c_flt:
            filter_options = ["Show all"] + section_titles
            if st.session_state.get("agr_section_filter") not in filter_options:
                st.session_state["agr_section_filter"] = "Show all"
            selected_section = st.selectbox(
                "📂 Filter (Category):",
                options=filter_options,
                key="agr_section_filter",
            )

        with c_cart_info:
            c_cart_info_ph = st.empty()

        if selected_section and selected_section != "Show all":
            filtered_df = full_df[full_df["_section_title"] == selected_section].reset_index(drop=True)
        else:
            filtered_df = full_df.copy()

        sheet_sig = hashlib.md5(
            f"{st.session_state.get('agr_sheet_name', '')}||{'|'.join(excel_cols)}".encode("utf-8")
        ).hexdigest()[:6]
        table_html = _build_agreement_resizable_table_html(
            filtered_df=filtered_df,
            excel_cols=excel_cols,
            code_col=code_col,
            desc_col=desc_col,
            unit_col=unit_col,
            price_cols=price_cols,
            numeric_cols=numeric_cols,
            cart=cart,
            sheet_sig=sheet_sig,
            draft=draft,
            cart_ver=int(st.session_state.get("agr_cart_ver", 0)),
        )
        est_height = min(610, 120 + max(1, len(filtered_df)) * 42)
        render_html_iframe(table_html, height=est_height, scrolling=False)

    # ── 4b. Cost Plus Items Section (Directly Below Agreement Items Table) ──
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
        /* Centered Red Confirmation Modal for Cost Plus Row Delete */
        div[data-testid="stDialog"] div[role="dialog"]:has(.cp-del-dialog-marker) {
            background: linear-gradient(145deg, #dc3545 0%, #b91c1c 100%) !important;
            border: 2.5px solid #fca5a5 !important;
            border-radius: 16px !important;
            box-shadow: 0 24px 64px rgba(220, 53, 69, 0.58), 0 0 0 1px rgba(254, 202, 202, 0.30) !important;
            color: #ffffff !important;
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
        /* Centered Red Warning Modal for Saved Work Order Delete */
        div[data-testid="stDialog"] div[role="dialog"]:has(.wo-del-dialog-marker) {
            background: linear-gradient(145deg, #dc3545 0%, #b91c1c 100%) !important;
            border: 2.5px solid #fca5a5 !important;
            border-radius: 16px !important;
            box-shadow: 0 24px 64px rgba(220, 53, 69, 0.58), 0 0 0 1px rgba(254, 202, 202, 0.30) !important;
            color: #ffffff !important;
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
        /* Saved Work Orders Manager Expander — Crisp White Header with Bold Larger Black Text */
        .st-key-agr_hist_exp [data-testid="stExpander"],
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] {
            border: 2px solid #cbd5e1 !important;
            border-radius: 12px !important;
            overflow: hidden !important;
        }
        .st-key-agr_hist_exp [data-testid="stExpander"] details:not([open]),
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] details:not([open]) {
            background: #ffffff !important;
            background-color: #ffffff !important;
        }
        .st-key-agr_hist_exp [data-testid="stExpander"] summary,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary {
            background: #ffffff !important;
            background-color: #ffffff !important;
            color: #000000 !important;
            font-weight: 900 !important;
            font-size: 1.14rem !important;
            padding: 0.78rem 1.05rem !important;
            border-radius: 10px !important;
        }
        .st-key-agr_hist_exp [data-testid="stExpander"] details[open] > summary,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] details[open] > summary {
            border-bottom: 1.5px solid #cbd5e1 !important;
            border-radius: 10px 10px 0 0 !important;
        }
        .st-key-agr_hist_exp [data-testid="stExpander"] summary:hover,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary:hover {
            background: #f1f5f9 !important;
            background-color: #f1f5f9 !important;
            color: #000000 !important;
        }
        .st-key-agr_hist_exp [data-testid="stExpander"] summary p,
        .st-key-agr_hist_exp [data-testid="stExpander"] summary span,
        .st-key-agr_hist_exp [data-testid="stExpander"] summary div,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary p,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary span,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary div {
            color: #000000 !important;
            font-weight: 900 !important;
            font-size: 1.14rem !important;
        }
        .st-key-agr_hist_exp [data-testid="stExpander"] summary svg,
        .st-key-agr_saved_wo_expander_wrap [data-testid="stExpander"] summary svg {
            color: #000000 !important;
            fill: #000000 !important;
        }
</style>""",
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="section-center-wrap"><div class="section-center-title section-center-title-cp">➕ Cost Plus Items</div></div>',
        unsafe_allow_html=True,
    )
    with st.container(key="cost_plus_panel"):
        st.markdown(
            """<div class="cp-panel-hdr">
                <div>
                    <div class="cp-panel-title">➕ Cost Plus Items</div>
                    <div class="cp-panel-sub">Add custom non-agreement / Cost Plus items — automatically merged into Work Order Items below</div>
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
                        key="agr_cost_plus_count",
                        label_visibility="collapsed",
                        help="Enter the number of Cost Plus items (0, 1, 2, 3...) to dynamically generate input rows below.",
                    )
                )
            with cp_tot_col:
                cp_tot_ph = st.empty()

        cp_items_live: List[Dict[str, Any]] = []
        cp_grand_total = 0.0

        if cost_plus_count > 0:
            with st.container(key="cp_items_inner_table"):
                st.markdown(
                    """<div dir="ltr" style="margin:0 0 8px 0; padding:7px 10px; border-radius:8px;
                        background:linear-gradient(135deg, rgba(234,88,12,0.34) 0%, rgba(2,132,199,0.34) 100%);
                        border:1px solid rgba(56,189,248,0.42); display:grid;
                        grid-template-columns: 0.32fr 3.15fr 0.60fr 0.60fr 0.94fr 1.10fr 0.98fr 0.44fr;
                        gap:8px; align-items:center; text-align:center; font-size:0.78rem; font-weight:900;">
                        <span style="color:#fb923c;">#</span>
                        <span style="color:#00f5ff; text-align:left; padding-left:4px;">Item Description</span>
                        <span style="color:#c4b5fd;">T / C</span>
                        <span style="color:#fb923c;">Unit</span>
                        <span style="color:#fb923c;">Quantity</span>
                        <span style="color:#fb923c;">Unit Cost / Rate</span>
                        <span style="color:#4ade80;">Total (EGP)</span>
                        <span style="color:#fca5a5;">✕</span>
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
                            key=f"agr_cp_desc_{cp_i}",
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
                                st.session_state["_agr_trigger_cp_ai"] = (cp_i, "translate")
                        with b_c_col:
                            if st.button(
                                "C",
                                key=f"cp_ai_c_{cp_i}",
                                help="Correct & refine description (3 proposals in the same language: Arabic or English)",
                                **_BTN_STRETCH_KWARGS,
                            ):
                                st.session_state["_agr_trigger_cp_ai"] = (cp_i, "refine")
                    with r_c3:
                        _u_key = f"cost_plus_unit_{cp_i}"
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
                                key=f"agr_cp_qty_{cp_i}",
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
                                key=f"agr_cp_rate_{cp_i}",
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

            # Bind single-line starting height (38px) + automatic vertical grow on wrap (also re-runs whenever any CP description changes, e.g. after T/C translation)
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

        st.session_state["agr_cost_plus_items"] = cp_items_live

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

    # Trigger Cost Plus AI Translate (T) / Correct (C) floating modal when clicked
    _cp_ai_trig = st.session_state.pop("_agr_trigger_cp_ai", None)
    if isinstance(_cp_ai_trig, (list, tuple)) and len(_cp_ai_trig) == 2:
        _ai_row_idx, _ai_mode = int(_cp_ai_trig[0]), str(_cp_ai_trig[1])
        _ai_src_text = str(st.session_state.get(f"agr_cp_desc_{_ai_row_idx}", "") or "").strip()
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

    # Trigger audio beep once & open centered red confirmation modal when any row delete is pending
    _dialog_opened_this_run = False
    if (
        st.session_state.get("pending_delete_cost_plus_idx") is not None
        or st.session_state.get("pending_delete_agr_rk")
    ):
        if st.session_state.get("play_delete_cost_plus_beep", False):
            st.session_state["play_delete_cost_plus_beep"] = False
            play_warning_sound(force=True)
        _show_delete_cost_plus_dialog()
        _dialog_opened_this_run = True
    elif st.session_state.get("cp_ai_modal_open", False):
        _show_cost_plus_ai_dialog()
        _dialog_opened_this_run = True

    # Update top live count pill with combined Agreement + active Cost Plus count
    active_cp_live = _get_active_cost_plus_items(cp_items_live)
    valid_agr_count = sum(
        1 for it in cart.values()
        if isinstance(it, dict) and round(clean_float(it.get("qty", 0.0), 0.0), 2) > 0
    )
    unified_wo_count = valid_agr_count + len(active_cp_live)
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

    if "_agr_pending_wo_number" in st.session_state:
        st.session_state["agr_wo_number_input"] = str(st.session_state.pop("_agr_pending_wo_number") or suggested_wo_no)
    elif "agr_wo_number_input" not in st.session_state:
        st.session_state["agr_wo_number_input"] = suggested_wo_no
    if "agr_wo_editing_id" not in st.session_state:
        st.session_state["agr_wo_editing_id"] = ""
    if "agr_wo_editing_number" not in st.session_state:
        st.session_state["agr_wo_editing_number"] = ""
    if "agr_wo_project_site_input" not in st.session_state:
        st.session_state["agr_wo_project_site_input"] = _PROJECT_NONE_OPTION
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

    st.markdown(
        '<div class="section-center-wrap"><div class="section-center-title section-center-title-wo">📦 Work Order Items Unified Agreement + Cost Plus</div></div>',
        unsafe_allow_html=True,
    )
    with st.container(key="wo_combined_outer_frame"):
        st.markdown(
            """<div class="wo-outer-frame-hdr">
                <span>🧾 Work Order Package — Work Order Items &amp; Generation Form</span>
                <span style="font-size:0.78rem; color:#cbd5e1; font-weight:700;">Review combined items &amp; generate Work Order</span>
            </div>""",
            unsafe_allow_html=True,
        )

        # ── 4c. Styled Panel 3: Unified Work Order Items (Emerald Green Theme) ──
        with st.container(key="wo_items_unified_panel"):
            woi_html = _build_work_order_items_table_html(cart, cp_items_live)
            woi_est_height = min(500, 160 + max(1, unified_wo_count) * 40)
            render_html_iframe(woi_html, height=woi_est_height, scrolling=False)

        # ── 5. Work Order Generation Form (with AI Translation & Proofreading Assistant) ──
        st.markdown(
            """<div dir="ltr" style="direction:ltr; text-align:left; font-size:1.05rem; font-weight:900; color:#fbbf24; margin:8px 0 6px 0;">
                📝 Work Order Generation Form
            </div>""",
            unsafe_allow_html=True,
        )

        with st.container(border=True):
            _editing_wo_id = str(st.session_state.get("agr_wo_editing_id") or "").strip()
            _editing_wo_no = str(st.session_state.get("agr_wo_editing_number") or "").strip()
            if _editing_wo_id:
                eb_c1, eb_c2 = st.columns([3.4, 1.2], vertical_alignment="center")
                with eb_c1:
                    st.markdown(
                        f"""<div dir="ltr" style="padding:8px 12px; border-radius:8px;
                            background:rgba(245,158,11,0.16); border:1.5px solid rgba(251,191,36,0.65);
                            color:#fef3c7; font-size:0.9rem; font-weight:800;">
                            ✏️ Editing Saved Work Order: <span style="color:#fbbf24;">{html.escape(_editing_wo_no or _editing_wo_id)}</span>
                            — Modify items/details below, then click <em>Update Saved Work Order</em> or <em>Save as New</em>.
                        </div>""",
                        unsafe_allow_html=True,
                    )
                with eb_c2:
                    if st.button("✖️ Cancel Edit (New W.O)", key="agr_wo_cancel_edit_btn", **_BTN_STRETCH_KWARGS):
                        st.session_state["_agr_pending_wo_cancel_edit"] = True
                        st.rerun()

            f_r1_c1, f_r1_c2, f_r1_c3 = st.columns([1.15, 0.95, 1.55])
            with f_r1_c1:
                wo_number = st.text_input(
                    "🔢 Work Order No. (W.O No.):",
                    key="agr_wo_number_input",
                )
            with f_r1_c2:
                st.session_state.setdefault("agr_wo_issue_date_input", datetime.date.today())
                issue_date = st.date_input(
                    "📅 Issue Date:",
                    key="agr_wo_issue_date_input",
                )
            with f_r1_c3:
                saved_projects = get_projects_list()
                proj_options: List[str] = [_PROJECT_NONE_OPTION] + saved_projects
                cur_proj_state = str(st.session_state.get("agr_wo_project_site_input") or "").strip()
                if not cur_proj_state:
                    st.session_state["agr_wo_project_site_input"] = _PROJECT_NONE_OPTION
                elif cur_proj_state != _PROJECT_NONE_OPTION and cur_proj_state not in proj_options:
                    # Keep legacy / deleted project name visible when editing an older Work Order
                    proj_options.append(cur_proj_state)

                proj_sel_col, proj_btn_col = st.columns([3.3, 1.15], gap="small", vertical_alignment="bottom")
                with proj_sel_col:
                    project_site_sel = st.selectbox(
                        "🏗️ Project / Site:",
                        options=proj_options,
                        key="agr_wo_project_site_input",
                    )
                with proj_btn_col:
                    if st.button(
                        "⚙️ المشاريع",
                        key="agr_open_projects_mgr_btn",
                        **_BTN_STRETCH_KWARGS,
                    ):
                        st.session_state["agr_projects_mgr_open"] = True
                        st.session_state["agr_proj_pending_del_name"] = ""
                        st.rerun()

                project_site = "" if project_site_sel == _PROJECT_NONE_OPTION else project_site_sel

            f_r2_c1, f_r2_c2 = st.columns([1.6, 1.2])
            with f_r2_c1:
                contractor_name = st.text_input(
                    "🏢 Contractor / Company Name:",
                    placeholder="Enter contractor or company name...",
                    key="agr_wo_contractor_input",
                )
            with f_r2_c2:
                exec_duration = st.text_input(
                    "⏱️ Execution Duration (Optional):",
                    placeholder="e.g. 30 Days",
                    key="agr_wo_duration_input",
                )

            work_description = st.text_area(
                "📋 Work Description / Scope of Work:",
                height=110,
                placeholder="Write scope of work in Arabic or English... (T: Translate Arabic → English | C: Correct & Refine in same language: Arabic or English)",
                key="agr_wo_work_desc",
            )
            _bind_work_desc_auto_bidi(work_description)

            ai_btn_c1, ai_btn_c2 = st.columns(2)
            with ai_btn_c1:
                btn_translate_en = st.button(
                    "🌐 Translate to English (T)",
                    key="agr_wo_ai_translate_btn",
                    help="Translate Arabic description to English (3 proposals) — Arabic → English only.",
                    **_BTN_STRETCH_KWARGS,
                )
            with ai_btn_c2:
                btn_correct_refine = st.button(
                    "✨ Correct & Refine (C)",
                    key="agr_wo_ai_refine_btn",
                    help="Correct & refine description (3 proposals in the same language: Arabic or English).",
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

            submitted_wo_new = False
            submitted_wo_update = False
            if _editing_wo_id:
                sub_c1, sub_c2 = st.columns(2)
                with sub_c1:
                    submitted_wo_update = st.button(
                        "💾 Update Saved Work Order",
                        type="primary",
                        key="agr_wo_update_submit_btn",
                        **_BTN_STRETCH_KWARGS,
                    )
                with sub_c2:
                    submitted_wo_new = st.button(
                        "➕ Save as New Work Order",
                        key="agr_wo_save_as_new_btn",
                        **_BTN_STRETCH_KWARGS,
                    )
            else:
                submitted_wo_new = st.button(
                    "Generate & Review Work Order",
                    type="primary",
                    key="agr_wo_generate_submit_btn",
                    **_BTN_STRETCH_KWARGS,
                )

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
        wo_no_clean = str(wo_number or "").strip()
        issue_date_clean = str(issue_date).strip() if issue_date is not None else ""
        project_site_clean = str(project_site or "").strip()
        contractor_clean = str(contractor_name or "").strip()
        work_desc_clean = str(work_description or "").strip()
        is_updating = bool(submitted_wo_update and _editing_wo_id)

        existing_wo_nos = {
            str(h.get("wo_number", "")).strip().lower()
            for h in history
            if isinstance(h, dict)
            and str(h.get("wo_number", "")).strip()
            and (not is_updating or str(h.get("id", "")).strip() != _editing_wo_id)
        }

        missing_fields: List[str] = []
        if not wo_no_clean:
            missing_fields.append("Work Order Number (رقم أمر العمل)")
        if not issue_date_clean:
            missing_fields.append("Issue Date (تاريخ الإصدار)")
        if not project_site_clean:
            missing_fields.append("Project / Site (المشروع / الموقع)")
        if not contractor_clean:
            missing_fields.append("Contractor / Company Name (اسم المقاول / الشركة)")
        if not work_desc_clean:
            missing_fields.append("Work Description / Scope of Work (وصف الأعمال / نطاق العمل)")
        if not selected_agr_pairs and not selected_cp_list:
            missing_fields.append("Work Order Items (بنود أمر العمل — يجب إضافة بند واحد على الأقل)")

        duplicate_wo_no = wo_no_clean if (wo_no_clean and wo_no_clean.lower() in existing_wo_nos) else ""

        if missing_fields:
            play_warning_sound(force=True)
            _render_wo_validation_error_modal(
                missing_fields=missing_fields,
                duplicate_wo=duplicate_wo_no,
            )
        elif duplicate_wo_no:
            play_warning_sound(force=True)
            _render_wo_duplicate_error_modal(duplicate_wo=duplicate_wo_no)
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
            if is_updating:
                for _h in history:
                    if str(_h.get("id", "")) == _editing_wo_id:
                        prev_created = str(_h.get("created_at") or now_ts)
                        break

            wo_meta_raw = {
                "schema_version": WO_SCHEMA_VERSION,
                "id": _editing_wo_id if is_updating else "",
                "wo_number": wo_no_clean,
                "issue_date": str(issue_date),
                "project_site": str(project_site or "").strip(),
                "contractor": str(contractor_name or "").strip(),
                "duration": str(exec_duration or "").strip(),
                "work_description": str(work_description or "").strip(),
                "notes": "",
                "items_count": len(summary_rows),
                "agreement_total": round(agr_total_sum, 2),
                "cost_plus_total": round(cp_total_sum, 2),
                "grand_total": grand_total,
                "created_at": prev_created,
                "updated_at": now_ts,
                "items": summary_rows,
            }
            wo_meta = migrate_wo_record(wo_meta_raw) or wo_meta_raw

            if is_updating:
                replaced = False
                for idx_h, rec_h in enumerate(history):
                    if str(rec_h.get("id", "")) == _editing_wo_id:
                        history[idx_h] = wo_meta
                        replaced = True
                        break
                if not replaced:
                    history.append(wo_meta)
                msg_done = f"✅ Work Order '{wo_meta['wo_number']}' updated and saved locally on your device!"
            else:
                history.append(wo_meta)
                msg_done = f"✅ Work Order '{wo_meta['wo_number']}' generated and saved locally on your device!"

            history = persist_wo_history(history)
            st.session_state["agr_last_wo"] = wo_meta
            st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(history)
            st.session_state["_agr_pending_wo_reset_after_save"] = True

            _clear_wo_ai_proposals()
            st.session_state["agr_wo_success_msg"] = msg_done
            st.session_state["agr_wo_success_toast"] = {
                "wo_number": wo_meta["wo_number"],
                "project_site": wo_meta["project_site"],
                "contractor": wo_meta["contractor"],
                "items_count": wo_meta["items_count"],
                "grand_total": wo_meta["grand_total"],
                "is_update": is_updating,
            }
            st.rerun()

    # ── 6. Saved Work Orders Manager (Local Device Storage) & Cumulative Quantities ──
    hist_exp_kwargs: Dict[str, Any] = {"expanded": False}
    if _EXPANDER_SUPPORTS_ON_CHANGE:
        hist_exp_kwargs["key"] = "agr_hist_exp"
        hist_exp_kwargs["on_change"] = "rerun"
    with st.expander(
        f"📚 Saved Work Orders Manager & Cumulative Quantities ({len(history)})",
        **hist_exp_kwargs,
    ):
        if _EXPANDER_SUPPORTS_ON_CHANGE and not st.session_state.get("agr_hist_exp", False):
            st.caption("💡 Click to manage your locally saved Work Orders (Open/Edit, Preview, Download Excel, Delete, Backup/Restore JSON) and view cumulative quantities.")
        else:
            # Local Storage Status Pill
            ls_ok = bool(st.session_state.get("agr_wo_ls_available", True))
            ls_color = "#34d399" if ls_ok else "#fbbf24"
            ls_label = (
                f"💾 Saved locally on this device (Browser Storage) • Schema v{WO_SCHEMA_VERSION} • {len(history)} Work Order(s)"
                if ls_ok
                else "⚠️ Browser localStorage is restricted — please use Backup (.json) below to save your Work Orders."
            )
            st.markdown(
                f"""<div dir="ltr" style="padding:7px 12px; margin-bottom:10px; border-radius:8px;
                    background:rgba(15,23,42,0.72); border:1px solid rgba(148,163,184,0.35);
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

            if not history:
                st.info("ℹ️ No Work Orders saved on this device yet. Generate a Work Order above or restore a `.json` backup below.")
            else:
                # ── 6a. Project / Site Filter + Interactive Work Order Actions ──
                rev_history = list(reversed(history))
                filter_projects = normalize_project_names(
                    get_projects_list() + extract_projects_from_history(history)
                )
                proj_filter_options: List[str] = [_PROJECT_FILTER_ALL] + filter_projects
                if (
                    "agr_wo_mgr_project_filter" in st.session_state
                    and st.session_state["agr_wo_mgr_project_filter"] not in proj_filter_options
                ):
                    st.session_state["agr_wo_mgr_project_filter"] = _PROJECT_FILTER_ALL

                flt_col, wo_sel_col = st.columns([1.25, 2.75], gap="small")
                with flt_col:
                    selected_proj_filter = st.selectbox(
                        "🔍 Filter by Project / Site:",
                        options=proj_filter_options,
                        index=0,
                        key="agr_wo_mgr_project_filter",
                    )

                if selected_proj_filter == _PROJECT_FILTER_ALL:
                    filtered_rev_history = rev_history
                else:
                    _pf_low = selected_proj_filter.strip().lower()
                    filtered_rev_history = [
                        _r for _r in rev_history
                        if str(_r.get("project_site") or "").strip().lower() == _pf_low
                    ]

                wo_labels: List[str] = [_WO_NONE_OPTION]
                wo_by_label: Dict[str, Dict[str, Any]] = {}
                for _idx_r, _rec_r in enumerate(filtered_rev_history):
                    _wno = str(_rec_r.get("wo_number") or f"WO-{_idx_r + 1}")
                    _site = str(_rec_r.get("project_site") or "—").strip() or "—"
                    _dt = str(_rec_r.get("issue_date") or "—")
                    _gt = round(clean_float(_rec_r.get("grand_total", 0.0)), 2)
                    _wdesc_raw = re.sub(r"\s+", " ", str(_rec_r.get("work_description") or "").strip())
                    if _wdesc_raw:
                        _lbl = f"{_wno}  |  {_site}  |  {_dt}  |  {_gt:,.2f} EGP  -  {_wdesc_raw}"
                    else:
                        _lbl = f"{_wno}  |  {_site}  |  {_dt}  |  {_gt:,.2f} EGP"
                    if _lbl in wo_by_label:
                        _lbl = f"{_lbl}  [{_rec_r.get('id', _idx_r)[-4:]}]"
                    wo_labels.append(_lbl)
                    wo_by_label[_lbl] = _rec_r

                if (
                    "agr_wo_mgr_select" in st.session_state
                    and st.session_state["agr_wo_mgr_select"] not in wo_labels
                ):
                    st.session_state["agr_wo_mgr_select"] = _WO_NONE_OPTION

                with wo_sel_col:
                    selected_lbl = st.selectbox(
                        f"📌 Select a Saved Work Order ({len(filtered_rev_history)}):",
                        options=wo_labels,
                        index=0,
                        key="agr_wo_mgr_select",
                    )
                sel_rec = wo_by_label.get(selected_lbl)

                if selected_proj_filter != _PROJECT_FILTER_ALL:
                    _proj_sum_cost = round(
                        sum(clean_float(_r.get("grand_total", 0.0)) for _r in filtered_rev_history), 2
                    )
                    st.markdown(
                        f"""<div dir="auto" style="padding:7px 12px; margin:2px 0 10px 0; border-radius:8px;
                            background:rgba(30,58,138,0.28); border:1px solid rgba(96,165,250,0.55);
                            color:#e0f2fe; font-size:0.86rem; font-weight:800; display:flex; flex-wrap:wrap; gap:16px;">
                            <span>🏗️ المشروع: <strong>{html.escape(selected_proj_filter)}</strong></span>
                            <span>📄 عدد أوامر العمل: <strong>{len(filtered_rev_history)}</strong></span>
                            <span>💰 إجمالي تكلفة المشروع: <strong>{_proj_sum_cost:,.2f} EGP</strong></span>
                        </div>""",
                        unsafe_allow_html=True,
                    )

                if sel_rec is not None:
                    sel_id = str(sel_rec.get("id") or "")
                    sel_no = str(sel_rec.get("wo_number") or "WorkOrder")
                    sel_df = pd.DataFrame(sel_rec.get("items", []))
                    sel_df = sel_df[[c for c in _WO_DISPLAY_COLS if c in sel_df.columns]] if not sel_df.empty else pd.DataFrame(columns=_WO_DISPLAY_COLS)
                    sel_xlsx = export_wo_to_excel(sel_rec, sel_df)
                    sel_safe_fn = re.sub(r"[^A-Za-z0-9_\-]+", "_", sel_no)

                    act_c1, act_c2, act_c3, act_c4 = st.columns(4)
                    with act_c1:
                        if st.button(
                            "📂 Open / Edit",
                            key=f"agr_wo_mgr_open_{sel_id}",
                            type="primary",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            st.session_state["_agr_pending_wo_load"] = sel_rec
                            st.session_state["agr_wo_mgr_pending_del_rec"] = None
                            st.session_state["agr_wo_mgr_preview_rec"] = None
                            st.rerun()
                    with act_c2:
                        if st.button(
                            "👁️ Preview",
                            key=f"agr_wo_mgr_preview_{sel_id}",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            st.session_state["agr_wo_mgr_preview_rec"] = sel_rec
                            st.session_state["agr_wo_mgr_pending_del_rec"] = None
                            st.rerun()
                    with act_c3:
                        st.download_button(
                            label="📥 Download Excel",
                            data=sel_xlsx,
                            file_name=f"{sel_safe_fn}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"agr_wo_mgr_dl_{sel_id}",
                            **_BTN_STRETCH_KWARGS,
                        )
                    with act_c4:
                        if st.button(
                            "🗑️ Delete",
                            key=f"agr_wo_mgr_del_{sel_id}",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            st.session_state["agr_wo_mgr_pending_del_rec"] = sel_rec
                            st.session_state["play_delete_wo_beep"] = True
                            st.session_state["agr_wo_mgr_preview_rec"] = None
                            st.rerun()

                    # Display selected Work Order details directly below the dropdown & action buttons
                    sel_issue_dt = str(sel_rec.get("issue_date") or "—")
                    sel_site = str(sel_rec.get("project_site") or "—").strip() or "—"
                    sel_contractor = str(sel_rec.get("contractor") or "—").strip() or "—"
                    sel_gt = round(clean_float(sel_rec.get("grand_total", 0.0)), 2)
                    sel_updated = str(sel_rec.get("updated_at") or sel_rec.get("created_at") or "—")
                    sel_items_cnt = int(sel_rec.get("items_count") or len(sel_df))

                    sel_summary_df = pd.DataFrame([{
                        "W.O No.": sel_no,
                        "Issue Date": sel_issue_dt,
                        "Project / Site": sel_site,
                        "Contractor": sel_contractor,
                        "Items Count": sel_items_cnt,
                        "Grand Total (EGP)": sel_gt,
                        "Updated At": sel_updated,
                    }])
                    st.markdown("**📋 Selected Work Order Details:**")
                    st.dataframe(sel_summary_df, hide_index=True, **_DF_STRETCH_KWARGS)

                    if str(sel_rec.get("work_description") or "").strip():
                        _sel_wd_raw = str(sel_rec.get("work_description", ""))
                        _sel_wd_dir = _detect_text_dir(_sel_wd_raw)
                        _sel_wd_align = "right" if _sel_wd_dir == "rtl" else "left"
                        st.markdown(
                            f"""<div style="padding:8px 12px; margin:4px 0 10px 0;
                                border-radius:8px; background:rgba(30,58,138,0.22); border:1px solid rgba(59,130,246,0.45);
                                color:#e2e8f0; font-size:0.9rem;">
                                <div dir="ltr" style="direction:ltr; text-align:left; margin-bottom:4px;"><strong>📝 Work Description / Scope of Work:</strong></div>
                                <div dir="{_sel_wd_dir}" style="direction:{_sel_wd_dir}; text-align:{_sel_wd_align}; unicode-bidi:isolate;">{html.escape(_sel_wd_raw).replace(chr(10), "<br/>")}</div>
                            </div>""",
                            unsafe_allow_html=True,
                        )

                    if not sel_df.empty:
                        st.dataframe(
                            sel_df,
                            hide_index=True,
                            column_config={
                                "Source": st.column_config.TextColumn("Source"),
                                "Item_Code": st.column_config.TextColumn("Item Code"),
                                "Description": st.column_config.TextColumn("Description"),
                                "Unit": st.column_config.TextColumn("Unit"),
                                "Rate_Type": st.column_config.TextColumn("Rate Type"),
                                "W.O Qty": st.column_config.NumberColumn("Req. Quantity", format="%.2f"),
                                "Unit_Price": st.column_config.NumberColumn("Unit Price", format="%.2f"),
                                "Total_Price": st.column_config.NumberColumn("Total Price", format="%.2f"),
                            },
                            **_DF_STRETCH_KWARGS,
                        )

                # ── 6b. Cumulative Consumed Quantities ──
                cum_map: Dict[tuple, Dict[str, Any]] = {}
                for h_rec in filtered_rev_history:
                    for it in h_rec.get("items", []):
                        ic = clean_cell_str(it.get("Item_Code", "")) or clean_cell_str(it.get("Description", ""))[:30]
                        rt = clean_cell_str(it.get("Rate_Type", "")) or "—"
                        cum_key = (ic, rt)
                        if cum_key not in cum_map:
                            cum_map[cum_key] = {
                                "Item": it.get("Item_Code", ""),
                                "Description": it.get("Description", ""),
                                "Unit": it.get("Unit", ""),
                                "Rate Type": rt,
                                "Cumulative Qty": 0.0,
                                "Cumulative Cost (EGP)": 0.0,
                            }
                        cum_map[cum_key]["Cumulative Qty"] = round(
                            cum_map[cum_key]["Cumulative Qty"] + clean_float(it.get("W.O Qty", 0.0)), 2
                        )
                        cum_map[cum_key]["Cumulative Cost (EGP)"] = round(
                            cum_map[cum_key]["Cumulative Cost (EGP)"] + clean_float(it.get("Total_Price", 0.0)), 2
                        )

                if cum_map:
                    _cum_title = (
                        f"**📊 Cumulative Consumed Quantities per Item — {selected_proj_filter}:**"
                        if selected_proj_filter != _PROJECT_FILTER_ALL
                        else "**📊 Cumulative Consumed Quantities per Item:**"
                    )
                    st.markdown(_cum_title)
                    st.dataframe(pd.DataFrame(list(cum_map.values())), hide_index=True, **_DF_STRETCH_KWARGS)

            # ── 6c. Backup & Restore JSON (Transfer / Archive Across Browsers or Devices) ──
            st.markdown("---")
            st.markdown("**💼 Backup & Restore Work Orders & Projects (`.json`)**")
            bk_c1, bk_c2 = st.columns([1.2, 2.0])
            with bk_c1:
                cur_projs_bk = get_projects_list()
                bk_bytes = build_wo_backup_json(history, cur_projs_bk)
                bk_date = datetime.date.today().strftime("%Y-%m-%d")
                st.download_button(
                    label=f"💾 Download Backup ({len(history)} W.O • {len(cur_projs_bk)} Proj)",
                    data=bk_bytes,
                    file_name=f"Petromaint_WO_Backup_{bk_date}.json",
                    mime="application/json",
                    key="agr_wo_mgr_backup_dl_btn",
                    disabled=(len(history) == 0 and len(cur_projs_bk) == 0),
                    **_BTN_STRETCH_KWARGS,
                )
            with bk_c2:
                restored_file = st.file_uploader(
                    "📂 Restore / Import Backup (.json):",
                    type=["json"],
                    key="agr_wo_mgr_restore_uploader",
                    label_visibility="collapsed",
                )
                has_backup_file = restored_file is not None
                rc1, rc2 = st.columns(2, vertical_alignment="center")
                with rc1:
                    btn_merge_backup = st.button(
                        "🔀 Merge Backup",
                        key="agr_wo_mgr_restore_merge_btn",
                        type="primary",
                        disabled=(not has_backup_file),
                        help="Keep existing Work Orders & Projects. If a Work Order has the same number, the existing one is archived as '- Old 1' and the imported one takes the active number.",
                        **_BTN_STRETCH_KWARGS,
                    )
                with rc2:
                    btn_replace_backup = st.button(
                        "♻️ Replace All",
                        key="agr_wo_mgr_restore_replace_btn",
                        disabled=(not has_backup_file),
                        help="Overwrite all currently saved Work Orders & Projects on this device with the uploaded JSON backup.",
                        **_BTN_STRETCH_KWARGS,
                    )

                if has_backup_file and (btn_merge_backup or btn_replace_backup):
                    parsed_recs, parsed_projs, parse_err = parse_wo_backup_json_with_projects(
                        restored_file.getvalue()
                    )
                    if parse_err:
                        st.session_state["agr_wo_mgr_error"] = f"⚠️ {parse_err}"
                        st.rerun()
                    else:
                        mode_key = "replace" if btn_replace_backup else "merge"
                        merged_hist, added_n, archived_n = merge_wo_histories(
                            history, parsed_recs, mode=mode_key
                        )
                        if mode_key == "replace":
                            merged_projs = normalize_project_names(
                                parsed_projs + extract_projects_from_history(merged_hist)
                            )
                        else:
                            merged_projs = normalize_project_names(
                                get_projects_list() + parsed_projs + extract_projects_from_history(merged_hist)
                            )
                        persist_projects_list(merged_projs)
                        persist_wo_history(merged_hist)
                        st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(merged_hist)
                        if mode_key == "replace":
                            st.session_state["agr_wo_mgr_notice"] = (
                                f"✅ Restored {len(merged_hist)} Work Order(s) & {len(merged_projs)} Project(s) (replaced previous list)."
                            )
                        else:
                            st.session_state["agr_wo_mgr_notice"] = (
                                f"✅ Merged backup: {added_n} added, {archived_n} existing archived as '- Old N' (Total: {len(merged_hist)} W.O, {len(merged_projs)} Projects)."
                            )
                        st.rerun()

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
        elif isinstance(st.session_state.get("agr_wo_mgr_preview_rec"), dict):
            _show_wo_preview_dialog()
            _dialog_opened_this_run = True


# Backward-compatible alias
render_m15_agreement_wo_section = render_agreement_wo_section
