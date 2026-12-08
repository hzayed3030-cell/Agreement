"""
modules/agreement_wo.py
Multi-Agreement & Work Order (W.O) — Masonry & Plastering Works
================================================================
Unified architecture featuring:
- Multi-Agreement Management (upload F1, F2, ... without clearing existing agreements)
- Isolated per-agreement workspace & widget keys inside st.session_state
- Full-width centered Active Agreement Banner
- Per-agreement Work Orders History & Interactive Viewer / Editor
- ISO `updated_at` timestamp tracking on Agreements & Work Orders
- 3-Level Independent Save, Export & Import Section:
  1) Persistent Browser LocalStorage (`streamlit-local-storage`)
  2) All-Project JSON Export & Smart Merge / Replace-All Import
  3) Print-Ready RTL Excel (.xlsx) Export Only
"""

from __future__ import annotations

import datetime
import hashlib
import html
import inspect
import json
import re
from typing import Any, Dict, List, Optional

import pandas as pd
import streamlit as st

from utils.agreement_parser import (
    agreement_to_dataframe,
    build_unique_key_map,
    clean_cell_str,
    clean_exact_dataframe,
    clean_float,
    parse_agreement_excel_bytes,
    resolve_column_roles,
)
from utils.ai_assistant import GEMINI_WO_MODELS, call_wo_ai_assistant
from utils.excel_exporter import (
    export_all_agreement_wos_to_excel,
    export_single_wo_to_excel,
)
from utils.iframe_helper import render_html_iframe
from utils.sound_alert import play_warning_sound
from utils.state_manager import (
    add_agreement,
    count_state_totals,
    create_empty_state,
    create_local_storage,
    delete_agreement,
    delete_work_order,
    export_state_to_json_bytes,
    flush_local_storage_if_needed,
    format_display_timestamp,
    hydrate_state_from_local_storage,
    normalize_state,
    parse_and_validate_import_json,
    parse_iso_timestamp,
    queue_local_storage_clear,
    queue_local_storage_save,
    replace_all_state,
    smart_merge_states,
    suggest_next_wo_number,
    upsert_work_order,
)


_EXPANDER_SUPPORTS_ON_CHANGE = "on_change" in inspect.signature(st.expander).parameters
_COLS_SUPPORTS_VALIGN = "vertical_alignment" in inspect.signature(st.columns).parameters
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
# Per-Agreement Workspace Helpers & Bidi / Cart Callbacks
# ═════════════════════════════════════════════════════════════════════════════

def _agr_slug(agr_id: str) -> str:
    """Return a stable ASCII slug for isolating widget keys per agreement."""
    return hashlib.md5(str(agr_id or "").encode("utf-8")).hexdigest()[:8]


def _parse_date_safe(date_str: Any) -> datetime.date:
    raw = str(date_str or "").strip()
    if raw:
        try:
            return datetime.date.fromisoformat(raw[:10])
        except Exception:
            pass
    return datetime.date.today()


def _detect_text_dir(text: str) -> str:
    """Return 'rtl' if the first strong directional letter in text is Arabic, else 'ltr'."""
    for ch in str(text or ""):
        if (
            ("\u0600" <= ch <= "\u06FF")
            or ("\u0750" <= ch <= "\u077F")
            or ("\u08A0" <= ch <= "\u08FF")
            or ("\uFB50" <= ch <= "\uFDFF")
            or ("\uFE70" <= ch <= "\uFEFF")
        ):
            return "rtl"
        if ("A" <= ch <= "Z") or ("a" <= ch <= "z"):
            return "ltr"
    return "ltr"


def _bind_work_desc_auto_bidi(current_value: str, widget_key: str) -> None:
    """
    Dynamically switch Work Description textarea direction between RTL (Arabic)
    and LTR (English) in real time on every keystroke and after programmatic updates.
    """
    init_dir = _detect_text_dir(current_value)
    init_align = "right" if init_dir == "rtl" else "left"
    key_json = json.dumps(widget_key)
    st.markdown(
        f"""
        <style>
        .st-key-{widget_key} textarea {{
            direction: {init_dir};
            text-align: {init_align};
            unicode-bidi: plaintext;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )
    js_code = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var wKey = {key_json};
        var AR_RE = /[\\u0600-\\u06FF\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF]/;
        var EN_RE = /[A-Za-z]/;

        function detectDir(val) {{
          var s = String(val || '');
          for (var i = 0; i < s.length; i++) {{
            var ch = s.charAt(i);
            if (AR_RE.test(ch)) return 'rtl';
            if (EN_RE.test(ch)) return 'ltr';
          }}
          return 'ltr';
        }}

        function applyDir(ta) {{
          if (!ta) return;
          var d = detectDir(ta.value);
          ta.setAttribute('dir', d);
          ta.style.direction = d;
          ta.style.textAlign = (d === 'rtl') ? 'right' : 'left';
          ta.style.unicodeBidi = 'plaintext';
        }}

        function findTextarea() {{
          var ta = pDoc.querySelector('.st-key-' + wKey + ' textarea');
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
          applyDir(ta);
          if (ta.dataset.agrAutoBidiBound !== wKey) {{
            ta.dataset.agrAutoBidiBound = wKey;
            var handler = function() {{ applyDir(ta); }};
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


def _ensure_workspace(agr_id: str, agreement: Dict[str, Any]) -> Dict[str, Any]:
    """Return isolated workspace state for `agr_id`, initializing defaults if absent."""
    workspaces: Dict[str, Dict[str, Any]] = st.session_state.setdefault("agr_workspaces", {})
    if agr_id not in workspaces or not isinstance(workspaces[agr_id], dict):
        wos = agreement.get("work_orders") or {}
        workspaces[agr_id] = {
            "active_wo_number": None,
            "cart": {},
            "cart_ver": 0,
            "editor_rev": 1,
            "row_lookup": {},
            "section_filter": "Show all",
            "form_wo_number": suggest_next_wo_number(agreement.get("name", agr_id), wos),
            "form_issue_date": datetime.date.today().isoformat(),
            "form_project_site": "",
            "form_contractor": "",
            "form_duration": "",
            "form_work_desc": "",
            "form_notes": "",
            "ai_proposals": [],
            "ai_mode": "",
            "ai_error": "",
            "ai_applied_notice": "",
            "gemini_model": GEMINI_WO_MODELS[0],
        }
    return workspaces[agr_id]


def _reset_workspace_to_new_wo(agr_id: str, agreement: Dict[str, Any]) -> None:
    """Switch the active agreement's workspace into clean 'New Work Order' mode."""
    ws = _ensure_workspace(agr_id, agreement)
    wos = agreement.get("work_orders") or {}
    ws["active_wo_number"] = None
    ws["cart"] = {}
    ws["cart_ver"] = int(ws.get("cart_ver", 0)) + 1
    ws["editor_rev"] = int(ws.get("editor_rev", 1)) + 1
    ws["form_wo_number"] = suggest_next_wo_number(agreement.get("name", agr_id), wos)
    ws["form_issue_date"] = datetime.date.today().isoformat()
    ws["form_project_site"] = ""
    ws["form_contractor"] = ""
    ws["form_duration"] = ""
    ws["form_work_desc"] = ""
    ws["form_notes"] = ""
    ws["ai_proposals"] = []
    ws["ai_mode"] = ""
    ws["ai_error"] = ""
    ws["ai_applied_notice"] = ""


def _load_wo_into_workspace(
    agr_id: str,
    agreement: Dict[str, Any],
    wo_record: Dict[str, Any],
    row_lookup: Dict[str, Dict[str, Any]],
    price_cols: List[str],
) -> None:
    """Load an existing saved Work Order into the active agreement's workspace for viewing/editing."""
    ws = _ensure_workspace(agr_id, agreement)
    cart: Dict[str, Dict[str, Any]] = {}

    # Build fallback matching maps for imported/crafted WOs without row_key
    code_to_rks: Dict[str, List[str]] = {}
    desc_to_rk: Dict[str, str] = {}
    for rk_l, info_l in row_lookup.items():
        ic_low = clean_cell_str(info_l.get("Item_Code", "")).lower()
        dc_low = clean_cell_str(info_l.get("Description", "")).lower()
        if ic_low:
            code_to_rks.setdefault(ic_low, []).append(rk_l)
        if dc_low:
            desc_to_rk[dc_low] = rk_l

    for idx_it, it in enumerate(wo_record.get("items") or []):
        rk = clean_cell_str(it.get("row_key", ""))
        it_code = clean_cell_str(it.get("Item_Code", ""))
        it_desc = clean_cell_str(it.get("Description", ""))
        if not rk or rk not in row_lookup:
            cands = code_to_rks.get(it_code.lower(), [])
            if len(cands) == 1:
                rk = cands[0]
            elif len(cands) > 1:
                matched = next(
                    (c for c in cands if clean_cell_str(row_lookup[c].get("Description", "")).lower() == it_desc.lower()),
                    cands[0],
                )
                rk = matched
            elif it_desc.lower() in desc_to_rk:
                rk = desc_to_rk[it_desc.lower()]
            else:
                rk = it_code or f"CUSTOM_{idx_it + 1}"

        rate_type = clean_cell_str(it.get("Rate_Type", ""))
        base_info = row_lookup.get(rk, {})
        prices_map = base_info.get("prices", {}) if isinstance(base_info, dict) else {}
        if rate_type and prices_map and rate_type not in prices_map:
            matched_pc = next((pc for pc in prices_map if pc.lower() == rate_type.lower()), "")
            rate_type = matched_pc or (price_cols[0] if price_cols else rate_type)
        elif (not rate_type or rate_type == "—") and price_cols:
            rate_type = price_cols[0]

        qty_v = round(clean_float(it.get("W.O Qty", it.get("qty", 0.0)), 0.0), 2)
        u_price = round(clean_float(it.get("Unit_Price", 0.0), 0.0), 2)
        if prices_map and rate_type in prices_map and u_price == 0.0:
            u_price = round(clean_float(prices_map[rate_type], 0.0), 2)

        cart[rk] = {
            "Item_Code": it_code or clean_cell_str(base_info.get("Item_Code", rk)),
            "Description": it_desc or clean_cell_str(base_info.get("Description", "")),
            "Unit": clean_cell_str(it.get("Unit", "")) or clean_cell_str(base_info.get("Unit", "")),
            "Unit_Price": u_price,
            "selected_price_col": rate_type,
            "qty": qty_v,
        }

    ws["active_wo_number"] = wo_record.get("wo_number")
    ws["cart"] = cart
    ws["cart_ver"] = int(ws.get("cart_ver", 0)) + 1
    ws["editor_rev"] = int(ws.get("editor_rev", 1)) + 1
    ws["form_wo_number"] = str(wo_record.get("wo_number") or "")
    ws["form_issue_date"] = str(wo_record.get("issue_date") or datetime.date.today().isoformat())
    ws["form_project_site"] = str(wo_record.get("project_site") or "")
    ws["form_contractor"] = str(wo_record.get("contractor") or "")
    ws["form_duration"] = str(wo_record.get("duration") or "")
    ws["form_work_desc"] = str(wo_record.get("work_description") or "")
    ws["form_notes"] = str(wo_record.get("notes") or "")
    ws["ai_proposals"] = []
    ws["ai_mode"] = ""
    ws["ai_error"] = ""
    ws["ai_applied_notice"] = ""


def _apply_wo_ai_proposal(agr_id: str, widget_key: str, proposal_text: str) -> None:
    """Populate Work Description with the chosen AI proposal for the active agreement."""
    workspaces = st.session_state.get("agr_workspaces") or {}
    ws = workspaces.get(agr_id)
    text_val = str(proposal_text or "")
    if isinstance(ws, dict):
        ws["form_work_desc"] = text_val
        ws["ai_applied_notice"] = "✅ Proposal applied to Work Description / Scope of Work."
    st.session_state[widget_key] = text_val


def _clear_wo_ai_proposals(agr_id: str) -> None:
    """Clear stored AI translation/refinement proposals for the active agreement."""
    workspaces = st.session_state.get("agr_workspaces") or {}
    ws = workspaces.get(agr_id)
    if isinstance(ws, dict):
        ws["ai_proposals"] = []
        ws["ai_mode"] = ""
        ws["ai_error"] = ""
        ws["ai_applied_notice"] = ""


def _process_agr_cart_sync(expected_agr_id: str, sync_key: str) -> None:
    """Process incoming JSON cart updates dispatched from the resizable Agreement table iframe."""
    raw = str(st.session_state.get(sync_key, "") or "").strip()
    if not raw:
        return
    try:
        payload = json.loads(raw)
        if not isinstance(payload, dict):
            return
        payload_agr = payload.get("agreement_id")
        if payload_agr and payload_agr != expected_agr_id:
            return

        workspaces = st.session_state.get("agr_workspaces") or {}
        ws = workspaces.get(expected_agr_id)
        if not isinstance(ws, dict):
            return

        if payload.get("action") == "clear_all_selection":
            ws["cart"] = {}
            ws["cart_ver"] = int(ws.get("cart_ver", 0)) + 1
            return

        updates = payload.get("updates")
        if isinstance(updates, dict):
            cart: Dict[str, Dict[str, Any]] = dict(ws.get("cart") or {})
            lookup: Dict[str, Dict[str, Any]] = ws.get("row_lookup") or {}
            for rk, info in updates.items():
                if not isinstance(info, dict):
                    continue
                sel_price_col = str(info.get("selected_price_col") or "").strip()
                qty_val = round(clean_float(info.get("qty", 0.0), 0.0), 2)
                if sel_price_col:
                    base_item = lookup.get(rk, cart.get(rk, {}))
                    prices_map = base_item.get("prices", {}) if isinstance(base_item, dict) else {}
                    u_price = round(
                        clean_float(prices_map.get(sel_price_col, base_item.get("Unit_Price", 0.0)), 0.0),
                        2,
                    )
                    cart[rk] = {
                        "Item_Code": clean_cell_str(base_item.get("Item_Code", rk)),
                        "Description": clean_cell_str(base_item.get("Description", "")),
                        "Unit": clean_cell_str(base_item.get("Unit", "")),
                        "Unit_Price": u_price,
                        "selected_price_col": sel_price_col,
                        "qty": qty_val,
                    }
                else:
                    cart.pop(rk, None)
            ws["cart"] = cart
    except Exception:
        pass
    finally:
        st.session_state[sync_key] = ""


# ═════════════════════════════════════════════════════════════════════════════
# Parent Viewport Modals & Toasts
# ═════════════════════════════════════════════════════════════════════════════

def _render_upload_error_modal(
    found_cols: List[str],
    diffs: List[str],
    filename: str,
    sheet_name: str,
) -> None:
    """Render a centered red warning modal in the parent viewport explaining upload validation errors."""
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
        title.textContent = '⚠️ Invalid Agreement Excel File — Upload Rejected';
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

        if (foundCols.length) {{
          var wrap = pDoc.createElement('div');
          wrap.style.cssText = 'margin-bottom:10px;padding:9px 12px;border-radius:8px;background:rgba(0,0,0,0.28);border:1px solid rgba(248,113,113,0.32);';
          var lbl = pDoc.createElement('div');
          lbl.style.cssText = 'font-size:13px;font-weight:800;color:#fca5a5;margin-bottom:6px;';
          lbl.textContent = 'Detected Excel Column Headers:';
          wrap.appendChild(lbl);
          var list = pDoc.createElement('div');
          list.style.cssText = 'display:flex;flex-wrap:wrap;gap:6px;';
          foundCols.forEach(function(it, idx) {{
            var b = pDoc.createElement('span');
            b.style.cssText = 'padding:3px 9px;border-radius:6px;font-size:13px;font-weight:800;background:rgba(239,68,68,0.26);border:1px solid #f87171;color:#fee2e2;';
            b.textContent = (idx + 1) + '. ' + it;
            list.appendChild(b);
          }});
          wrap.appendChild(list);
          body.appendChild(wrap);
        }}

        var diffBox = pDoc.createElement('div');
        diffBox.style.cssText = 'margin-top:10px;padding:10px 14px;border-radius:8px;background:rgba(0,0,0,0.35);border-left:4px solid #f87171;';
        var diffTitle = pDoc.createElement('div');
        diffTitle.style.cssText = 'font-size:14px;font-weight:900;color:#fde047;margin-bottom:6px;';
        diffTitle.textContent = 'Validation Errors:';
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
        note.textContent = 'Please upload a valid Agreement BOQ Excel file (.xlsx) containing Item/Description/Unit/Rate columns (without Work Order export columns like Req. Quantity or Estimated Cost).';
        body.appendChild(note);

        var footer = pDoc.createElement('div');
        footer.style.cssText = 'padding:12px 20px;background:rgba(0,0,0,0.25);border-top:1px solid rgba(248,113,113,0.30);display:flex;justify-content:flex-end;';
        var okBtn = pDoc.createElement('button');
        okBtn.type = 'button';
        okBtn.textContent = 'OK';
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


def _render_upload_success_toast(agr_name: str, filename: str, rows_count: int, sheet_name: str) -> None:
    """Render a centered green success panel for 3 seconds in the parent viewport."""
    aname_json = json.dumps(str(agr_name or ""), ensure_ascii=False)
    fname_json = json.dumps(str(filename or ""), ensure_ascii=False)
    sname_json = json.dumps(str(sheet_name or ""), ensure_ascii=False)

    toast_html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><script>
    (function() {{
      try {{
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var TOAST_ID = 'agr-upload-ok-toast';
        var old = pDoc.getElementById(TOAST_ID);
        if (old) old.remove();

        var agrName = {aname_json};
        var fileName = {fname_json};
        var sheetName = {sname_json};

        var box = pDoc.createElement('div');
        box.id = TOAST_ID;
        box.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);z-index:999999;background:linear-gradient(145deg,#065f46 0%,#064e3b 100%);border:2.5px solid #10b981;border-radius:14px;padding:20px 30px;min-width:340px;max-width:580px;text-align:center;color:#ecfdf5;font-family:Segoe UI,Tahoma,sans-serif;direction:ltr;box-shadow:0 20px 55px rgba(16,185,129,0.48),0 0 0 1px rgba(167,243,208,0.25);transition:opacity 0.35s ease;';

        var title = pDoc.createElement('div');
        title.style.cssText = 'font-size:17px;font-weight:900;color:#6ee7b7;margin-bottom:6px;';
        title.textContent = '✅ Agreement Loaded & Saved: ' + agrName;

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


# ═════════════════════════════════════════════════════════════════════════════
# Resizable Interactive LTR Agreement Items Table Builder
# ═════════════════════════════════════════════════════════════════════════════

def _build_agreement_resizable_table_html(
    agreement_id: str,
    filtered_df: pd.DataFrame,
    excel_cols: List[str],
    code_col: Optional[str],
    desc_col: Optional[str],
    unit_col: Optional[str],
    price_cols: List[str],
    numeric_cols: set,
    cart: Dict[str, Dict[str, Any]],
    sheet_sig: str,
    sync_input_label: str,
    search_input_label: str,
    editor_rev: int,
    cart_ver: int,
    full_df: Optional[pd.DataFrame] = None,
) -> str:
    """
    Build an LTR, non-sortable HTML table inside iframe scoped strictly to `agreement_id`:
    - Table 1 (Agreement Items Table): displays Excel columns + Select + Estimated cost
    - Table 2 (Active Work Order Table): حصر وتكلفة البنود الخاصة بالمقايسة
    """
    agr_col_specs: List[Dict[str, Any]] = []
    for c in excel_cols:
        if c in price_cols:
            agr_col_specs.append({"kind": "price", "name": c, "label": c})
            agr_col_specs.append({"kind": "select", "name": f"__sel__{c}", "label": "Select", "price_col": c})
        elif c == code_col:
            agr_col_specs.append({"kind": "code", "name": c, "label": c})
        elif c == desc_col:
            agr_col_specs.append({"kind": "desc", "name": c, "label": c})
        elif c == unit_col:
            agr_col_specs.append({"kind": "unit", "name": c, "label": c})
        else:
            agr_col_specs.append({"kind": "other", "name": c, "label": c})
    agr_col_specs.append({"kind": "est_cost", "name": "Estimated cost", "label": "Estimated cost"})

    wo_col_specs: List[Dict[str, Any]] = []
    qty_inserted = False
    for c in excel_cols:
        if c in price_cols:
            if not qty_inserted:
                wo_col_specs.append({"kind": "qty", "name": "Req. Quantity", "label": "Req. Quantity"})
                qty_inserted = True
            wo_col_specs.append({"kind": "price", "name": c, "label": c})
        elif c == code_col:
            wo_col_specs.append({"kind": "code", "name": c, "label": c})
        elif c == desc_col:
            wo_col_specs.append({"kind": "desc", "name": c, "label": c})
        elif c == unit_col:
            wo_col_specs.append({"kind": "unit", "name": c, "label": c})
            if not qty_inserted:
                wo_col_specs.append({"kind": "qty", "name": "Req. Quantity", "label": "Req. Quantity"})
                qty_inserted = True
        else:
            wo_col_specs.append({"kind": "other", "name": c, "label": c})

    if not qty_inserted:
        wo_col_specs.append({"kind": "qty", "name": "Req. Quantity", "label": "Req. Quantity"})
    wo_col_specs.append({"kind": "est_cost", "name": "Estimated cost", "label": "Estimated cost"})
    wo_col_specs.append({"kind": "delete", "name": "__del__", "label": "X"})

    agr_n_cols = len(agr_col_specs)
    wo_n_cols = len(wo_col_specs)
    wo_qty_col_idx = next((idx for idx, sp in enumerate(wo_col_specs) if sp["kind"] == "qty"), -1)
    wo_qty_has_divider = (
        wo_qty_col_idx >= 0
        and (wo_qty_col_idx + 1 < wo_n_cols)
        and wo_col_specs[wo_qty_col_idx + 1]["kind"] in ("price", "est_cost")
    )

    def _has_price_group_divider(specs: List[Dict[str, Any]], idx: int) -> bool:
        n = len(specs)
        if idx + 1 >= n:
            return False
        cur_k = specs[idx]["kind"]
        nxt_k = specs[idx + 1]["kind"]
        if cur_k in ("qty", "select") and nxt_k in ("price", "est_cost"):
            return True
        if cur_k == "price" and nxt_k == "est_cost":
            return True
        if cur_k not in ("price", "select", "qty") and nxt_k == "price":
            return True
        return False

    wo_divider_indices = [idx for idx in range(wo_n_cols) if _has_price_group_divider(wo_col_specs, idx)]

    def _compute_col_layout(specs: List[Dict[str, Any]], col_prefix: str) -> tuple[List[float], List[int], str]:
        weights: List[float] = []
        mins: List[int] = []
        for spec in specs:
            k = spec["kind"]
            if k == "code":
                weights.append(0.80)
                mins.append(54)
            elif k == "desc":
                weights.append(3.55)
                mins.append(135)
            elif k == "unit":
                weights.append(0.60)
                mins.append(46)
            elif k == "price":
                weights.append(1.10)
                mins.append(72)
            elif k == "select":
                weights.append(0.56)
                mins.append(46)
            elif k == "qty":
                weights.append(1.00)
                mins.append(80)
            elif k == "est_cost":
                weights.append(1.15)
                mins.append(85)
            elif k == "delete":
                weights.append(0.42)
                mins.append(40)
            else:
                weights.append(0.95)
                mins.append(60)
        tot = sum(weights) or 1.0
        ratios = [round(w / tot, 5) for w in weights]
        cg_html = "".join(
            f'<col id="{col_prefix}{i}" style="width: {(w / tot) * 100.0:.2f}%;">'
            for i, w in enumerate(weights)
        )
        return ratios, mins, cg_html

    def _build_thead_html(specs: List[Dict[str, Any]]) -> str:
        n = len(specs)
        parts: List[str] = []
        for i, spec in enumerate(specs):
            th_cls = "agr-th agr-th-blue" if spec["kind"] == "desc" else "agr-th agr-th-orange"
            if spec["kind"] == "delete":
                th_cls += " agr-th-del"
            if _has_price_group_divider(specs, i):
                th_cls += " price-group-divider-r"
            col_resizer_html = (
                f'<div class="col-resizer" data-col="{i}" title="Drag with mouse to resize column width"></div>'
                if i < n - 1 else ""
            )
            parts.append(
                f'<th class="{th_cls}">'
                f'<span class="th-main-title">{html.escape(str(spec["label"]))}</span>'
                f'{col_resizer_html}'
                f'<div class="row-resizer" data-row="header" title="Drag with mouse to resize header row height"></div>'
                f'</th>'
            )
        return "".join(parts)

    agr_default_ratios, agr_min_widths, agr_colgroup_html = _compute_col_layout(agr_col_specs, "agr-col-")
    wo_default_ratios, wo_min_widths, wo_colgroup_html = _compute_col_layout(wo_col_specs, "wo-col-")
    agr_thead_row_html = _build_thead_html(agr_col_specs)
    wo_thead_row_html = _build_thead_html(wo_col_specs)

    def _build_data_row_html(
        r: pd.Series,
        row_idx: int,
        excel_order: int,
        is_wo_table: bool,
    ) -> tuple[str, float]:
        specs = wo_col_specs if is_wo_table else agr_col_specs
        rk = str(r["_row_key"])
        rk_esc = html.escape(rk, quote=True)
        hay_text = " ".join(clean_cell_str(r[c]) for c in excel_cols).lower()
        hay_esc = html.escape(hay_text, quote=True)

        in_cart = rk in cart
        cur_qty = round(clean_float(cart[rk]["qty"], 0.0), 2) if in_cart else 0.0
        cur_sel_pcol = str(cart[rk].get("selected_price_col") or "") if in_cart else ""
        if in_cart and not cur_sel_pcol and price_cols:
            cur_sel_pcol = price_cols[0]

        sel_price_val = round(clean_float(r[cur_sel_pcol], 0.0), 2) if (cur_sel_pcol and cur_sel_pcol in r) else 0.0
        est_cost_val = round(cur_qty * sel_price_val, 2) if (cur_sel_pcol and cur_qty > 0) else 0.0
        est_cost_str = f"{est_cost_val:,.2f}" if est_cost_val > 0 else "0.00"

        qty_str = f"{cur_qty:.2f}" if cur_qty > 0 else "0"
        zebra_cls = "agr-even-row" if (row_idx % 2 == 0) else "agr-odd-row"
        row_key_attr = f"wo_{rk_esc}" if is_wo_table else str(row_idx)
        row_extra_cls = " wo-row" if is_wo_table else (" agr-row-selected" if bool(cur_sel_pcol) else "")

        tds: List[str] = []
        for col_i, spec in enumerate(specs):
            k = spec["kind"]
            div_cls = " price-group-divider-r" if _has_price_group_divider(specs, col_i) else ""
            if k == "code":
                tds.append(
                    f'<td class="agr-td cell-code{div_cls}">'
                    f'<div class="cell-center-wrap">{html.escape(clean_cell_str(r[spec["name"]]) or "—")}</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            elif k == "desc":
                tds.append(
                    f'<td class="agr-td cell-desc{div_cls}">'
                    f'<div class="cell-desc-wrap">{html.escape(clean_cell_str(r[spec["name"]]))}</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            elif k == "unit":
                tds.append(
                    f'<td class="agr-td cell-unit{div_cls}">'
                    f'<div class="cell-center-wrap">{html.escape(clean_cell_str(r[spec["name"]]) or "—")}</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            elif k == "price":
                p_col_name = spec["name"]
                p_col_esc = html.escape(p_col_name, quote=True)
                p_raw = r[p_col_name]
                num_str = "—" if clean_cell_str(p_raw) == "" else f"{clean_float(p_raw, 0.0):,.2f}"
                if is_wo_table and (p_col_name != cur_sel_pcol):
                    display_price_str = "—"
                    muted_cls = " cell-price-muted"
                else:
                    display_price_str = num_str
                    muted_cls = ""
                tds.append(
                    f'<td class="agr-td cell-price-ml{muted_cls}{div_cls}" data-pcol="{p_col_esc}" data-raw-price-str="{html.escape(num_str, quote=True)}">'
                    f'<div class="cell-center-wrap">{display_price_str}</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            elif k == "select":
                p_col_name = spec["price_col"]
                p_col_esc = html.escape(p_col_name, quote=True)
                p_val_num = round(clean_float(r[p_col_name], 0.0), 2) if p_col_name in r else 0.0
                chk_attr = " checked" if (cur_sel_pcol == p_col_name) else ""
                tds.append(
                    f'<td class="agr-td cell-sel-ml{div_cls}">'
                    f'<div class="cell-center-wrap">'
                    f'<input type="checkbox" class="agr-price-chk" data-rk="{rk_esc}" data-pcol="{p_col_esc}" data-price="{p_val_num:.2f}"{chk_attr} />'
                    f'</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            elif k == "qty":
                tds.append(
                    f'<td class="agr-td cell-qty{div_cls}">'
                    f'<div class="cell-center-wrap">'
                    f'<input type="number" class="agr-qty-input" min="0" step="1" value="{qty_str}" data-rk="{rk_esc}" />'
                    f'</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            elif k == "est_cost":
                tds.append(
                    f'<td class="agr-td cell-est-cost{div_cls}">'
                    f'<div class="cell-center-wrap"><span class="agr-est-val" data-rk="{rk_esc}">{est_cost_str}</span></div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            elif k == "delete":
                tds.append(
                    f'<td class="agr-td cell-wo-del{div_cls}">'
                    f'<div class="cell-center-wrap">'
                    f'<button type="button" class="wo-del-btn" data-rk="{rk_esc}" title="حذف البند">X</button>'
                    f'</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )
            else:
                tds.append(
                    f'<td class="agr-td cell-unit{div_cls}">'
                    f'<div class="cell-center-wrap">{html.escape(clean_cell_str(r[spec["name"]]) or "—")}</div>'
                    f'<div class="row-resizer" data-row="{row_key_attr}" title="Drag with mouse to resize row height"></div>'
                    f'</td>'
                )

        wo_sel_attrs = (
            f' data-sel-pcol="{html.escape(cur_sel_pcol, quote=True)}" data-sel-price="{sel_price_val:.2f}"'
            if is_wo_table else ""
        )
        row_html = (
            f'<tr class="agr-row {zebra_cls}{row_extra_cls}" data-row-idx="{row_key_attr}" '
            f'data-rk="{rk_esc}" data-excel-order="{excel_order}" data-search="{hay_esc}"{wo_sel_attrs}>'
            + "".join(tds)
            + '</tr>'
        )
        return row_html, est_cost_val

    tbody_parts: List[str] = []
    if filtered_df.empty:
        tbody_parts.append(
            f'<tr><td colspan="{agr_n_cols}" style="padding:28px; text-align:center; color:#94a3b8; font-weight:700; font-size:0.88rem;">'
            f'No matching items found.</td></tr>'
        )
    else:
        for row_idx, (_, r) in enumerate(filtered_df.iterrows()):
            code_val = clean_cell_str(r[code_col]) if code_col else ""
            desc_val = clean_cell_str(r[desc_col]) if desc_col else ""
            unit_val = clean_cell_str(r[unit_col]) if unit_col else ""
            all_prices_empty = all(clean_cell_str(r[pc]) == "" for pc in price_cols) if price_cols else True
            hay_text = " ".join(clean_cell_str(r[c]) for c in excel_cols).lower()
            hay_esc = html.escape(hay_text, quote=True)
            excel_order = int(r["_excel_order"]) if "_excel_order" in r else row_idx

            is_section_banner = (code_val == "") and (unit_val == "") and all_prices_empty and (desc_val != "")
            if is_section_banner:
                tbody_parts.append(
                    f'<tr class="agr-row agr-section-row" data-row-idx="{row_idx}" data-excel-order="{excel_order}" data-search="{hay_esc}">'
                    f'<td colspan="{agr_n_cols}" class="agr-td agr-section-td">'
                    f'<div class="agr-section-inner">📌 {html.escape(desc_val)}</div>'
                    f'<div class="row-resizer" data-row="{row_idx}" title="Drag with mouse to resize row height"></div>'
                    f'</td></tr>'
                )
                continue

            row_html, _ = _build_data_row_html(r, row_idx, excel_order, is_wo_table=False)
            tbody_parts.append(row_html)

        tbody_parts.append(
            f'<tr id="agr-no-match-row" style="display:none;">'
            f'<td colspan="{agr_n_cols}" style="padding:28px; text-align:center; color:#94a3b8; font-weight:700; font-size:0.88rem;">'
            f'No matching items found.</td></tr>'
        )

    source_for_wo = full_df if (isinstance(full_df, pd.DataFrame) and not full_df.empty) else filtered_df
    wo_tbody_parts: List[str] = []
    wo_row_count = 0
    wo_grand_total = 0.0
    if source_for_wo is not None and not source_for_wo.empty:
        for order_i, (_, r) in enumerate(source_for_wo.iterrows()):
            rk = str(r["_row_key"])
            if rk not in cart:
                continue
            code_val = clean_cell_str(r[code_col]) if code_col else ""
            desc_val = clean_cell_str(r[desc_col]) if desc_col else ""
            unit_val = clean_cell_str(r[unit_col]) if unit_col else ""
            all_prices_empty = all(clean_cell_str(r[pc]) == "" for pc in price_cols) if price_cols else True
            if (code_val == "") and (unit_val == "") and all_prices_empty and (desc_val != ""):
                continue
            excel_order = int(r["_excel_order"]) if "_excel_order" in r else order_i
            wo_row_html, row_est = _build_data_row_html(r, wo_row_count, excel_order, is_wo_table=True)
            wo_tbody_parts.append(wo_row_html)
            wo_grand_total = round(wo_grand_total + row_est, 2)
            wo_row_count += 1

    wo_empty_style = ' style="display:none;"' if wo_row_count > 0 else ''
    wo_tfoot_style = '' if wo_row_count > 0 else ' style="display:none;"'
    wo_tbody_parts.append(
        f'<tr id="wo-empty-row"{wo_empty_style}>'
        f'<td colspan="{wo_n_cols}" style="padding:22px 16px; text-align:center; color:#94a3b8; font-weight:700; font-size:0.84rem;" dir="rtl">'
        f'لا توجد بنود محددة بعد — اختر أي بند من جدول "Agreement Items Table" أعلاه ليظهر هنا تلقائياً لإدخال الكمية.'
        f'</td></tr>'
    )

    tbody_joined = "".join(tbody_parts)
    wo_tbody_joined = "".join(wo_tbody_parts)
    wo_grand_total_str = f"{wo_grand_total:,.2f}"
    agr_default_ratios_json = json.dumps(agr_default_ratios)
    agr_min_widths_json = json.dumps(agr_min_widths)
    wo_default_ratios_json = json.dumps(wo_default_ratios)
    wo_min_widths_json = json.dumps(wo_min_widths)
    wo_divider_indices_json = json.dumps(wo_divider_indices)

    slug = _agr_slug(agreement_id)
    col_storage_key = f"agr_ui_col_v5_{slug}_{sheet_sig}_{agr_n_cols}"
    row_storage_key = f"agr_ui_row_v3_{slug}_{sheet_sig}"
    wo_col_storage_key = f"wo_ui_col_v4_{slug}_{sheet_sig}_{wo_n_cols}"
    wo_row_storage_key = f"wo_ui_row_v2_{slug}_{sheet_sig}"

    agr_id_json = json.dumps(agreement_id, ensure_ascii=False)
    sync_label_json = json.dumps(sync_input_label, ensure_ascii=False)
    search_label_json = json.dumps(search_input_label, ensure_ascii=False)

    return f"""<!DOCTYPE html>
<!-- agr:{slug}|rev:{editor_rev}|cart:{cart_ver} -->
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
  #wo-table-wrapper {{
    max-height: 460px;
  }}
  #wo-section-container {{
    margin-top: 18px;
  }}
  .wo-ar-title {{
    font-size: 0.94rem;
    unicode-bidi: isolate;
  }}
  table#agr-items-table,
  table#wo-items-table {{
    width: 100% !important;
    min-width: 100% !important;
    max-width: 100% !important;
    table-layout: fixed;
    border-collapse: collapse;
    border-spacing: 0;
    direction: ltr;
    background: #0f172a;
  }}
  tfoot#wo-tfoot {{
    position: sticky;
    bottom: 0;
    z-index: 35;
  }}
  tfoot#wo-tfoot tr.wo-total-row td {{
    background: linear-gradient(180deg, rgba(6, 78, 59, 0.96) 0%, rgba(15, 23, 42, 0.98) 100%);
    border-top: 2px solid #10b981;
    padding: 7px 10px;
    vertical-align: middle;
  }}
  tfoot#wo-tfoot td.wo-total-label-td {{
    text-align: right;
    font-size: 0.80rem;
    font-weight: 900;
    color: #a7f3d0;
    border-right: 1.5px solid rgba(16, 185, 129, 0.45);
  }}
  tfoot#wo-tfoot td.wo-total-val-td {{
    text-align: center;
    font-size: 0.86rem;
    font-weight: 900;
    color: #34d399;
    text-shadow: 0 0 8px rgba(16, 185, 129, 0.45);
  }}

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
  td.cell-price-muted .cell-center-wrap {{
    color: #64748b !important;
    font-weight: 700 !important;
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
  th.agr-th-del .th-main-title {{
    color: #f87171 !important;
    text-shadow: 0 0 8px rgba(239, 68, 68, 0.75), 0 1px 2px #000000 !important;
  }}
  td.cell-wo-del {{
    background: rgba(239, 68, 68, 0.06);
  }}
  .wo-del-btn {{
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 26px;
    height: 24px;
    border-radius: 6px;
    border: 1.5px solid rgba(239, 68, 68, 0.55);
    background: rgba(220, 38, 38, 0.16);
    color: #ef4444;
    font-size: 0.84rem;
    font-weight: 900;
    line-height: 1;
    cursor: pointer;
    font-family: inherit;
    transition: all 0.14s ease;
  }}
  .wo-del-btn:hover {{
    background: #dc2626;
    border-color: #fca5a5;
    color: #ffffff;
    box-shadow: 0 0 10px rgba(239, 68, 68, 0.65);
    transform: scale(1.06);
  }}
  tfoot#wo-tfoot td.wo-total-spacer-td {{
    border-left: 1px solid rgba(16, 185, 129, 0.30);
  }}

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
        <span class="agr-main-title">📋 Agreement Items Table ({html.escape(agreement_id)} — LTR)</span>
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
        {agr_colgroup_html}
      </colgroup>
      <thead class="agr-thead">
        <tr class="agr-header-row" id="agr-header-tr" data-row-idx="header">
          {agr_thead_row_html}
        </tr>
      </thead>
      <tbody id="agr-tbody">
        {tbody_joined}
      </tbody>
    </table>
  </div>

  <div id="wo-section-container" dir="ltr">
    <div class="agr-top-banner">
      <div class="agr-top-flex">
        <div class="agr-title-group">
          <span class="agr-main-title wo-ar-title" dir="rtl">📋 حصر وتكلفة البنود الخاصة بالمقايسة ({html.escape(agreement_id)})</span>
          <span class="agr-sub-badge">
            Work Order (W.O) Items: <strong id="wo-selected-count" style="color:#34d399;">{wo_row_count}</strong> item(s)
            &nbsp;•&nbsp; Total Estimated Cost: <strong id="wo-banner-total" style="color:#34d399;">{wo_grand_total_str}</strong>
            &nbsp;•&nbsp; Drag column borders (⟷) or row borders (↕) with mouse to resize widths &amp; heights
          </span>
        </div>
        <div class="agr-actions-group">
          <span id="wo-save-indicator" class="agr-save-status">💾 Synced</span>
          <button type="button" id="wo-empty-sel-btn" class="agr-empty-btn" title="Clear all selected items from the Work Order cart"{' disabled' if wo_row_count == 0 else ''}>
            🗑️ Empty all Selection
          </button>
          <button type="button" id="wo-reset-dims-btn" class="agr-reset-btn" title="Reset column widths and row heights to defaults">
            ↺ Reset Table Dimensions
          </button>
        </div>
      </div>
    </div>

    <div class="agr-table-wrapper" id="wo-table-wrapper">
      <table id="wo-items-table" dir="ltr">
        <colgroup>
          {wo_colgroup_html}
        </colgroup>
        <thead class="agr-thead">
          <tr class="agr-header-row" id="wo-header-tr" data-row-idx="header">
            {wo_thead_row_html}
          </tr>
        </thead>
        <tbody id="wo-tbody">
          {wo_tbody_joined}
        </tbody>
        <tfoot id="wo-tfoot"{wo_tfoot_style}>
          <tr class="wo-total-row">
            <td colspan="{max(1, wo_n_cols - 2)}" class="wo-total-label-td" dir="rtl">
              💰 الإجمالي التقديري للمقايسة — Work Order Grand Total (<span id="wo-tfoot-count">{wo_row_count}</span> item(s))
            </td>
            <td class="wo-total-val-td">
              <span id="wo-grand-total-val">{wo_grand_total_str}</span>
            </td>
            <td class="wo-total-spacer-td"></td>
          </tr>
        </tfoot>
      </table>
    </div>
  </div>
</div>

<script>
(function() {{
  const AGR_ID = {agr_id_json};
  const EDITOR_REV = {int(editor_rev)};
  const SYNC_INPUT_LABEL = {sync_label_json};
  const SEARCH_INPUT_LABEL = {search_label_json};
  const AGR_N_COLS = {agr_n_cols};
  const AGR_DEFAULT_RATIOS = {agr_default_ratios_json};
  const AGR_MIN_COL_WIDTHS = {agr_min_widths_json};
  const WO_N_COLS = {wo_n_cols};
  const WO_DEFAULT_RATIOS = {wo_default_ratios_json};
  const WO_MIN_COL_WIDTHS = {wo_min_widths_json};
  const WO_QTY_COL_IDX = {wo_qty_col_idx};
  const WO_QTY_HAS_DIVIDER = {'true' if wo_qty_has_divider else 'false'};
  const WO_DIVIDER_INDICES = {wo_divider_indices_json};
  let knownCartCount = {len(cart)};

  const rootContainer = document.getElementById('agr-root-container');
  const agrTable = document.getElementById('agr-items-table');
  const agrWrapper = document.getElementById('agr-table-wrapper');
  const agrTbody = document.getElementById('agr-tbody');

  const woTable = document.getElementById('wo-items-table');
  const woWrapper = document.getElementById('wo-table-wrapper');
  const woTbody = document.getElementById('wo-tbody');
  const woTfoot = document.getElementById('wo-tfoot');
  const woEmptyRow = document.getElementById('wo-empty-row');

  function updateIframeHeight() {{
    try {{
      if (!rootContainer) return;
      const rect = rootContainer.getBoundingClientRect();
      const contentH = Math.ceil(rect.height || rootContainer.scrollHeight || rootContainer.offsetHeight || 0);
      if (contentH < 120) return;
      const h = contentH + 10;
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

  function createResizableTableController(cfg) {{
    const tbl = cfg.table;
    const wrap = cfg.wrapper;
    const hdrTr = document.getElementById(cfg.headerTrId);
    const colKey = cfg.colStorageKey;
    const rowKey = cfg.rowStorageKey;
    const nCols = cfg.nCols;
    const defaultRatios = cfg.defaultRatios;
    const minColWidths = cfg.minColWidths;
    const cols = [];
    for (let i = 0; i < nCols; i++) {{
      cols.push(document.getElementById(cfg.colPrefix + i));
    }}

    let hasInitVisible = false;
    let activeColIdx = null;
    let colStartX = 0;
    let colStartW = 0;
    let nextColStartW = 0;
    let activeColHandle = null;

    let activeRowTr = null;
    let activeRowKey = null;
    let rowStartY = 0;
    let rowStartH = 0;
    let activeRowHandle = null;

    function initColumnWidths(forceDefault) {{
      if (!tbl) return;
      let savedWidths = null;
      if (!forceDefault) {{
        try {{
          const raw = localStorage.getItem(colKey);
          if (raw) {{
            const parsed = JSON.parse(raw);
            if (Array.isArray(parsed) && parsed.length === nCols && parsed.every(x => typeof x === 'number' && x >= 30)) {{
              savedWidths = parsed;
            }}
          }}
        }} catch (e) {{}}
      }}
      if (savedWidths) {{
        const totalW = savedWidths.reduce((a, b) => a + b, 0);
        if (totalW > 0) {{
          for (let i = 0; i < nCols; i++) {{
            if (cols[i]) cols[i].style.width = ((savedWidths[i] / totalW) * 100).toFixed(2) + '%';
          }}
        }}
      }} else {{
        for (let i = 0; i < nCols; i++) {{
          if (cols[i]) cols[i].style.width = (defaultRatios[i] * 100).toFixed(2) + '%';
        }}
      }}
      tbl.style.width = '100%';
      updateIframeHeight();
    }}

    function initRowHeights(forceDefault) {{
      if (!tbl) return;
      if (forceDefault) {{
        if (hdrTr) hdrTr.style.height = '';
        tbl.querySelectorAll('tbody tr.agr-row').forEach(tr => {{ tr.style.height = ''; }});
        updateIframeHeight();
        return;
      }}
      try {{
        const raw = localStorage.getItem(rowKey);
        if (!raw) return;
        const savedRows = JSON.parse(raw);
        if (savedRows && typeof savedRows === 'object') {{
          if (savedRows['header'] && hdrTr) {{
            hdrTr.style.height = savedRows['header'] + 'px';
          }}
          tbl.querySelectorAll('tbody tr.agr-row').forEach(tr => {{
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
        const ths = tbl.querySelectorAll('thead th.agr-th');
        const arr = Array.from(ths).map(th => Math.round(th.getBoundingClientRect().width));
        if (arr.length === nCols) {{
          localStorage.setItem(colKey, JSON.stringify(arr));
        }}
      }} catch (e) {{}}
    }}

    function saveRowHeight(rKey, hPx) {{
      try {{
        let savedRows = {{}};
        const raw = localStorage.getItem(rowKey);
        if (raw) savedRows = JSON.parse(raw) || {{}};
        savedRows[rKey] = Math.round(hPx);
        localStorage.setItem(rowKey, JSON.stringify(savedRows));
      }} catch (e) {{}}
    }}

    if (tbl) {{
      tbl.addEventListener('mousedown', function(e) {{
        const colHandle = e.target && e.target.closest ? e.target.closest('.col-resizer') : null;
        if (colHandle && tbl.contains(colHandle)) {{
          e.preventDefault();
          e.stopPropagation();
          const cIdx = parseInt(colHandle.getAttribute('data-col'), 10);
          if (isNaN(cIdx) || cIdx < 0 || cIdx >= nCols - 1) return;
          const ths = tbl.querySelectorAll('thead th.agr-th');
          const curWidths = Array.from(ths).map(th => th.getBoundingClientRect().width);
          for (let i = 0; i < nCols; i++) {{
            if (cols[i]) cols[i].style.width = Math.round(curWidths[i]) + 'px';
          }}
          activeColIdx = cIdx;
          colStartX = e.clientX;
          colStartW = curWidths[cIdx];
          nextColStartW = curWidths[cIdx + 1];
          activeColHandle = colHandle;
          colHandle.classList.add('active-resize');
          document.body.classList.add('is-resizing-col');
          return;
        }}

        const rowHandle = e.target && e.target.closest ? e.target.closest('.row-resizer') : null;
        if (rowHandle && tbl.contains(rowHandle)) {{
          e.preventDefault();
          e.stopPropagation();
          const rKey = rowHandle.getAttribute('data-row');
          const tr = rowHandle.closest('tr');
          if (!tr) return;
          activeRowTr = tr;
          activeRowKey = rKey;
          rowStartY = e.clientY;
          rowStartH = tr.getBoundingClientRect().height;
          activeRowHandle = rowHandle;
          rowHandle.classList.add('active-resize');
          document.body.classList.add('is-resizing-row');
        }}
      }});
    }}

    window.addEventListener('mousemove', function(e) {{
      if (activeColIdx !== null) {{
        e.preventDefault();
        const deltaRight = e.clientX - colStartX;
        const minCur = minColWidths[activeColIdx] || 46;
        const minNext = minColWidths[activeColIdx + 1] || 46;

        let newCurW = Math.max(minCur, colStartW + deltaRight);
        let actualDelta = newCurW - colStartW;
        let newNextW = nextColStartW - actualDelta;

        if (newNextW < minNext) {{
          newNextW = minNext;
          actualDelta = nextColStartW - minNext;
          newCurW = colStartW + actualDelta;
        }}

        const tblW = tbl.getBoundingClientRect().width || (wrap ? wrap.clientWidth : 1000) || 1000;
        if (cols[activeColIdx]) cols[activeColIdx].style.width = ((newCurW / tblW) * 100).toFixed(2) + '%';
        if (cols[activeColIdx + 1]) cols[activeColIdx + 1].style.width = ((newNextW / tblW) * 100).toFixed(2) + '%';

        tbl.style.width = '100%';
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

    const resetBtn = document.getElementById(cfg.resetBtnId);
    if (resetBtn) {{
      resetBtn.addEventListener('click', function() {{
        try {{
          localStorage.removeItem(colKey);
          localStorage.removeItem(rowKey);
        }} catch (e) {{}}
        initColumnWidths(true);
        initRowHeights(true);
      }});
    }}

    initColumnWidths(false);
    initRowHeights(false);

    return {{
      onVisible: function() {{
        if (wrap && wrap.clientWidth > 350 && !hasInitVisible) {{
          hasInitVisible = true;
          initColumnWidths(false);
          initRowHeights(false);
        }}
      }},
    }};
  }}

  const agrCtrl = createResizableTableController({{
    table: agrTable,
    wrapper: agrWrapper,
    headerTrId: 'agr-header-tr',
    colPrefix: 'agr-col-',
    colStorageKey: '{col_storage_key}',
    rowStorageKey: '{row_storage_key}',
    resetBtnId: 'agr-reset-dims-btn',
    nCols: AGR_N_COLS,
    defaultRatios: AGR_DEFAULT_RATIOS,
    minColWidths: AGR_MIN_COL_WIDTHS,
  }});

  const woCtrl = createResizableTableController({{
    table: woTable,
    wrapper: woWrapper,
    headerTrId: 'wo-header-tr',
    colPrefix: 'wo-col-',
    colStorageKey: '{wo_col_storage_key}',
    rowStorageKey: '{wo_row_storage_key}',
    resetBtnId: 'wo-reset-dims-btn',
    nCols: WO_N_COLS,
    defaultRatios: WO_DEFAULT_RATIOS,
    minColWidths: WO_MIN_COL_WIDTHS,
  }});

  if (typeof ResizeObserver !== 'undefined' && rootContainer) {{
    const ro = new ResizeObserver(function() {{
      agrCtrl.onVisible();
      woCtrl.onVisible();
      updateIframeHeight();
    }});
    ro.observe(rootContainer);
    if (agrWrapper) ro.observe(agrWrapper);
    if (woWrapper) ro.observe(woWrapper);
  }}

  const pendingUpdates = {{}};
  let syncTimer = null;

  function formatMoney(num) {{
    const n = Number(num) || 0;
    return n.toLocaleString('en-US', {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
  }}

  function findRowByRk(tbodyEl, rk) {{
    if (!tbodyEl || !rk) return null;
    const rows = tbodyEl.querySelectorAll('tr[data-rk]');
    for (let i = 0; i < rows.length; i++) {{
      if (rows[i].getAttribute('data-rk') === rk) return rows[i];
    }}
    return null;
  }}

  function computeRowState(tr) {{
    const qtyInp = tr.querySelector('.agr-qty-input');
    const qty = qtyInp ? Math.max(0, parseFloat(qtyInp.value) || 0) : 0;
    if (tr.classList.contains('wo-row')) {{
      const selPcol = tr.getAttribute('data-sel-pcol') || '';
      const selPrice = parseFloat(tr.getAttribute('data-sel-price')) || 0;
      const estCost = (selPcol && qty > 0) ? (qty * selPrice) : 0;
      return {{ qty, selPcol, selPrice, estCost, activeChk: null }};
    }}
    const chks = Array.from(tr.querySelectorAll('.agr-price-chk'));
    const activeChk = chks.find(c => c.checked) || null;
    const selPcol = activeChk ? (activeChk.getAttribute('data-pcol') || '') : '';
    const selPrice = activeChk ? (parseFloat(activeChk.getAttribute('data-price')) || 0) : 0;
    const estCost = (selPcol && qty > 0) ? (qty * selPrice) : 0;
    return {{ qty, selPcol, selPrice, estCost, activeChk }};
  }}

  function applyWoPriceCells(woTr, selPcol, selPrice) {{
    if (!woTr) return;
    woTr.setAttribute('data-sel-pcol', selPcol || '');
    woTr.setAttribute('data-sel-price', (Number(selPrice) || 0).toFixed(2));
    woTr.querySelectorAll('td.cell-price-ml[data-pcol]').forEach(td => {{
      const tdPcol = td.getAttribute('data-pcol') || '';
      const wrap = td.querySelector('.cell-center-wrap');
      const rawStr = td.getAttribute('data-raw-price-str') || formatMoney(selPrice);
      if (tdPcol === selPcol) {{
        td.classList.remove('cell-price-muted');
        if (wrap) wrap.textContent = rawStr;
      }} else {{
        td.classList.add('cell-price-muted');
        if (wrap) wrap.textContent = '—';
      }}
    }});
  }}

  function applyRowVisuals(tr, selPcol, qtyValStr, estCost, isAgrTable) {{
    if (!tr) return;
    tr.querySelectorAll('.agr-price-chk').forEach(c => {{
      c.checked = Boolean(selPcol && c.getAttribute('data-pcol') === selPcol);
    }});
    const qtyInp = tr.querySelector('.agr-qty-input');
    if (qtyInp && qtyValStr !== null && qtyValStr !== undefined && document.activeElement !== qtyInp) {{
      qtyInp.value = qtyValStr;
    }}
    const estSpan = tr.querySelector('.agr-est-val');
    if (estSpan) estSpan.textContent = formatMoney(estCost);
    if (isAgrTable) {{
      tr.classList.toggle('agr-row-selected', Boolean(selPcol));
    }}
  }}

  function refreshWoTableSummary() {{
    if (!woTbody) return;
    const woRows = Array.from(woTbody.querySelectorAll('tr.wo-row'));
    let grandTotal = 0;
    woRows.forEach((tr, idx) => {{
      tr.classList.toggle('agr-even-row', idx % 2 === 0);
      tr.classList.toggle('agr-odd-row', idx % 2 !== 0);
      const st = computeRowState(tr);
      grandTotal += st.estCost;
    }});

    const count = woRows.length;
    knownCartCount = count;
    const formattedTotal = formatMoney(grandTotal);

    const cntEl = document.getElementById('wo-selected-count');
    if (cntEl) cntEl.textContent = String(count);
    const bannerTotEl = document.getElementById('wo-banner-total');
    if (bannerTotEl) bannerTotEl.textContent = formattedTotal;
    const tfootCntEl = document.getElementById('wo-tfoot-count');
    if (tfootCntEl) tfootCntEl.textContent = String(count);
    const tfootTotEl = document.getElementById('wo-grand-total-val');
    if (tfootTotEl) tfootTotEl.textContent = formattedTotal;

    if (woEmptyRow) woEmptyRow.style.display = (count === 0) ? '' : 'none';
    if (woTfoot) woTfoot.style.display = (count === 0) ? 'none' : '';

    updateEmptySelBtnState();
    updateIframeHeight();
  }}

  function getLiveQtyForRk(rk) {{
    if (!woTbody || !rk) return {{ qty: 0, qtyStr: '0' }};
    const woTr = findRowByRk(woTbody, rk);
    if (!woTr) return {{ qty: 0, qtyStr: '0' }};
    const qInp = woTr.querySelector('.agr-qty-input');
    if (!qInp) return {{ qty: 0, qtyStr: '0' }};
    return {{ qty: Math.max(0, parseFloat(qInp.value) || 0), qtyStr: qInp.value || '0' }};
  }}

  function createWoQtyTd(rk, qtyValStr) {{
    const qtyTd = document.createElement('td');
    qtyTd.className = 'agr-td cell-qty' + (WO_QTY_HAS_DIVIDER ? ' price-group-divider-r' : '');
    const wrapDiv = document.createElement('div');
    wrapDiv.className = 'cell-center-wrap';
    const qtyInput = document.createElement('input');
    qtyInput.type = 'number';
    qtyInput.className = 'agr-qty-input';
    qtyInput.min = '0';
    qtyInput.step = '1';
    qtyInput.value = (qtyValStr !== null && qtyValStr !== undefined && String(qtyValStr) !== '') ? String(qtyValStr) : '0';
    qtyInput.setAttribute('data-rk', rk);
    wrapDiv.appendChild(qtyInput);
    const resDiv = document.createElement('div');
    resDiv.className = 'row-resizer';
    resDiv.setAttribute('data-row', 'wo_' + rk);
    resDiv.setAttribute('title', 'Drag with mouse to resize row height');
    qtyTd.appendChild(wrapDiv);
    qtyTd.appendChild(resDiv);
    return qtyTd;
  }}

  function createWoDeleteTd(rk) {{
    const delTd = document.createElement('td');
    delTd.className = 'agr-td cell-wo-del';
    const wrapDiv = document.createElement('div');
    wrapDiv.className = 'cell-center-wrap';
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'wo-del-btn';
    btn.setAttribute('data-rk', rk);
    btn.setAttribute('title', 'حذف البند');
    btn.textContent = 'X';
    wrapDiv.appendChild(btn);
    const resDiv = document.createElement('div');
    resDiv.className = 'row-resizer';
    resDiv.setAttribute('data-row', 'wo_' + rk);
    resDiv.setAttribute('title', 'Drag with mouse to resize row height');
    delTd.appendChild(wrapDiv);
    delTd.appendChild(resDiv);
    return delTd;
  }}

  function syncAgrRowToWoTable(agrTr, rk, selPcol, selPrice, qtyValStr, estCost) {{
    if (!woTbody || !rk) return;
    let woTr = findRowByRk(woTbody, rk);
    if (!selPcol) {{
      if (woTr) woTr.remove();
      refreshWoTableSummary();
      return;
    }}

    if (!woTr && agrTr) {{
      woTr = agrTr.cloneNode(true);
      woTr.classList.remove('agr-row-selected');
      woTr.classList.add('wo-row');
      woTr.style.display = '';
      woTr.style.height = '';
      woTr.setAttribute('data-row-idx', 'wo_' + rk);
      woTr.querySelectorAll('.row-resizer').forEach(r => r.setAttribute('data-row', 'wo_' + rk));
      woTr.querySelectorAll('td.cell-sel-ml').forEach(td => td.remove());

      if (!woTr.querySelector('.agr-qty-input') && WO_QTY_COL_IDX >= 0) {{
        const qtyTd = createWoQtyTd(rk, qtyValStr);
        if (WO_QTY_COL_IDX < woTr.children.length) {{
          woTr.insertBefore(qtyTd, woTr.children[WO_QTY_COL_IDX]);
        }} else {{
          woTr.appendChild(qtyTd);
        }}
      }}

      if (!woTr.querySelector('.wo-del-btn')) {{
        woTr.appendChild(createWoDeleteTd(rk));
      }}

      const divSet = new Set(WO_DIVIDER_INDICES);
      Array.from(woTr.children).forEach((td, idx) => {{
        td.classList.toggle('price-group-divider-r', divSet.has(idx));
      }});

      const newOrder = parseInt(woTr.getAttribute('data-excel-order') || '0', 10) || 0;
      const existingRows = Array.from(woTbody.querySelectorAll('tr.wo-row'));
      let insertBeforeNode = woEmptyRow || null;
      for (let i = 0; i < existingRows.length; i++) {{
        const exOrder = parseInt(existingRows[i].getAttribute('data-excel-order') || '0', 10) || 0;
        if (newOrder < exOrder) {{
          insertBeforeNode = existingRows[i];
          break;
        }}
      }}
      woTbody.insertBefore(woTr, insertBeforeNode);
    }}

    if (woTr) {{
      applyWoPriceCells(woTr, selPcol, selPrice);
      applyRowVisuals(woTr, selPcol, qtyValStr, estCost, false);
    }}
    refreshWoTableSummary();
  }}

  function syncWoRowToAgrTable(rk, selPcol, qtyValStr, estCost) {{
    if (!agrTbody || !rk) return;
    const agrTr = findRowByRk(agrTbody, rk);
    if (!agrTr) return;
    applyRowVisuals(agrTr, selPcol, qtyValStr, estCost, true);
  }}

  function queueRowSync(rk, selPcol, qty, delayMs) {{
    if (!rk) return;
    pendingUpdates[rk] = {{ selected_price_col: selPcol, qty: qty }};
    updateEmptySelBtnState();
    if (syncTimer) clearTimeout(syncTimer);
    syncTimer = setTimeout(flushSyncToStreamlit, delayMs);
  }}

  function dispatchCartPayload(payload) {{
    payload.agreement_id = AGR_ID;
    payload.editor_rev = EDITOR_REV;
    const jsonStr = JSON.stringify(payload);
    try {{
      if (window.parent && window.parent.document) {{
        const pDoc = window.parent.document;
        const input = pDoc.querySelector('input[aria-label="' + SYNC_INPUT_LABEL + '"]');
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

  function flushSyncToStreamlit() {{
    const keys = Object.keys(pendingUpdates);
    if (!keys.length) return;
    const payload = {{ ts: Date.now(), updates: Object.assign({{}}, pendingUpdates) }};
    for (const k of keys) delete pendingUpdates[k];

    ['agr-save-indicator', 'wo-save-indicator'].forEach(function(id) {{
      const badge = document.getElementById(id);
      if (badge) {{
        badge.style.display = 'inline-flex';
        setTimeout(() => {{ badge.style.display = 'none'; }}, 2000);
      }}
    }});

    dispatchCartPayload(payload);
  }}

  const emptySelBtn = document.getElementById('agr-empty-sel-btn');
  const woEmptySelBtn = document.getElementById('wo-empty-sel-btn');

  function updateEmptySelBtnState() {{
    const woRowCount = woTbody ? woTbody.querySelectorAll('tr.wo-row').length : 0;
    const anyAgrChecked = agrTbody ? agrTbody.querySelectorAll('.agr-price-chk:checked').length > 0 : false;
    const isDisabled = !(woRowCount > 0 || anyAgrChecked || knownCartCount > 0);
    if (emptySelBtn) emptySelBtn.disabled = isDisabled;
    if (woEmptySelBtn) woEmptySelBtn.disabled = isDisabled;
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

    function onKeyDown(ev) {{ if (ev.key === 'Escape') closeModal(); }}
    function closeModal() {{
      try {{ targetDoc.removeEventListener('keydown', onKeyDown); }} catch (e) {{}}
      try {{ backdrop.remove(); }} catch (e) {{}}
    }}

    targetDoc.addEventListener('keydown', onKeyDown);
    btnCancel.addEventListener('click', closeModal);
    backdrop.addEventListener('click', function(ev) {{ if (ev.target === backdrop) closeModal(); }});
    btnConfirm.addEventListener('click', function() {{
      btnConfirm.disabled = true;
      btnConfirm.textContent = '⏳ جارٍ الإفراغ...';
      closeModal();
      if (syncTimer) {{ clearTimeout(syncTimer); syncTimer = null; }}
      for (const k of Object.keys(pendingUpdates)) delete pendingUpdates[k];
      knownCartCount = 0;
      if (agrTbody) {{
        agrTbody.querySelectorAll('.agr-price-chk').forEach(c => {{ c.checked = false; }});
        agrTbody.querySelectorAll('.agr-qty-input').forEach(inp => {{ inp.value = '0'; }});
        agrTbody.querySelectorAll('.agr-est-val').forEach(sp => {{ sp.textContent = '0.00'; }});
        agrTbody.querySelectorAll('tr.agr-row').forEach(tr => {{ tr.classList.remove('agr-row-selected'); }});
      }}
      if (woTbody) {{
        woTbody.querySelectorAll('tr.wo-row').forEach(tr => tr.remove());
      }}
      refreshWoTableSummary();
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

  [emptySelBtn, woEmptySelBtn].forEach(function(btn) {{
    if (!btn) return;
    btn.addEventListener('click', function() {{
      if (btn.disabled) return;
      playEmptySelectionBeep();
      showEmptySelectionConfirmModal();
    }});
  }});

  function getParentScrollInfo() {{
    try {{
      const pWin = (window.parent && window.parent.document) ? window.parent : null;
      if (!pWin) return null;
      const pDoc = pWin.document;
      const targets = [];
      const seen = new Set();
      const addEl = function(el) {{
        if (!el || seen.has(el)) return;
        seen.add(el);
        targets.push(el);
      }};
      if (window.frameElement) {{
        let cur = window.frameElement.parentElement;
        while (cur && cur !== pDoc.body && cur !== pDoc.documentElement) {{
          if (cur.scrollHeight > cur.clientHeight + 2) addEl(cur);
          cur = cur.parentElement;
        }}
      }}
      addEl(pDoc.querySelector('section[data-testid="stMain"]'));
      addEl(pDoc.querySelector('div[data-testid="stAppViewContainer"]'));
      addEl(pDoc.scrollingElement || pDoc.documentElement);
      return {{ pWin, pDoc, targets }};
    }} catch (e) {{
      return null;
    }}
  }}

  function saveAgrAnchorState(stayOnAgrTable) {{
    try {{
      const info = getParentScrollInfo();
      if (!info) return;
      const tops = info.targets.map(el => ({{ el: el, top: el.scrollTop }}));
      info.pWin.__agrScrollAnchor = {{
        ts: Date.now(),
        agrId: AGR_ID,
        stayOnAgr: Boolean(stayOnAgrTable),
        agrTop: agrWrapper ? agrWrapper.scrollTop : 0,
        woTop: woWrapper ? woWrapper.scrollTop : 0,
        winY: info.pWin.scrollY || 0,
        tops: tops,
      }};
    }} catch (e) {{}}
  }}

  function restoreAgrAnchorState() {{
    try {{
      const info = getParentScrollInfo();
      if (!info) return;
      const st = info.pWin.__agrScrollAnchor;
      if (!st || st.agrId !== AGR_ID || (Date.now() - st.ts) > 6000) return;

      if (agrWrapper && typeof st.agrTop === 'number') agrWrapper.scrollTop = st.agrTop;
      if (woWrapper && typeof st.woTop === 'number') woWrapper.scrollTop = st.woTop;
      if (Array.isArray(st.tops)) {{
        st.tops.forEach(item => {{
          try {{
            if (item && item.el && item.el.isConnected) item.el.scrollTop = item.top;
          }} catch (e) {{}}
        }});
      }}
      try {{
        if (typeof st.winY === 'number') info.pWin.scrollTo(0, st.winY);
      }} catch (e) {{}}

      if (st.stayOnAgr && window.frameElement) {{
        const rect = window.frameElement.getBoundingClientRect();
        const vh = info.pWin.innerHeight || 800;
        if (rect.top > vh * 0.65 || rect.top < -360) {{
          window.frameElement.scrollIntoView({{ block: 'start', behavior: 'auto' }});
        }}
      }}
    }} catch (e) {{}}
  }}

  function cleanupExpiredAddToast() {{
    try {{
      const pWin = (window.parent && window.parent.document) ? window.parent : window;
      const el = pWin.document.getElementById('agr-item-added-ok-toast');
      if (!el) return;
      const exp = parseInt(el.getAttribute('data-expires-at') || '0', 10) || 0;
      if (exp && Date.now() >= exp) el.remove();
    }} catch (e) {{}}
  }}

  function showItemAddedSuccessToast() {{
    try {{
      const pWin = (window.parent && window.parent.document) ? window.parent : window;
      const pDoc = pWin.document;
      const TOAST_ID = 'agr-item-added-ok-toast';
      const STYLE_ID = 'agr-item-added-ok-toast-style';

      if (pWin.__agrAddToastRemoveTimer) {{
        try {{ pWin.clearTimeout(pWin.__agrAddToastRemoveTimer); }} catch (e) {{}}
      }}
      let stEl = pDoc.getElementById(STYLE_ID);
      if (!stEl) {{
        stEl = pDoc.createElement('style');
        stEl.id = STYLE_ID;
        (pDoc.head || pDoc.documentElement).appendChild(stEl);
      }}
      stEl.textContent = '@keyframes agrAddToastLife{{0%{{opacity:1;visibility:visible;}}80%{{opacity:1;visibility:visible;}}100%{{opacity:0;visibility:hidden;}}}}';

      const old = pDoc.getElementById(TOAST_ID);
      if (old) old.remove();

      const box = pDoc.createElement('div');
      box.id = TOAST_ID;
      box.setAttribute('dir', 'rtl');
      box.setAttribute('data-expires-at', String(Date.now() + 1250));
      box.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);z-index:9999999;pointer-events:none;background:linear-gradient(145deg,#065f46 0%,#064e3b 100%);border:2px solid #10b981;border-radius:14px;padding:16px 34px;min-width:260px;max-width:440px;text-align:center;color:#ecfdf5;font-family:Segoe UI,Cairo,Tahoma,sans-serif;box-shadow:0 20px 55px rgba(16,185,129,0.50),0 0 0 1px rgba(167,243,208,0.28);animation:agrAddToastLife 1.25s ease forwards;';

      const title = pDoc.createElement('div');
      title.style.cssText = 'font-size:1.12rem;font-weight:900;color:#6ee7b7;';
      title.textContent = '✅ تم الاضافة بنجاح';

      box.appendChild(title);
      pDoc.body.appendChild(box);

      try {{
        const parentCleanup = new pWin.Function("var el=document.getElementById('agr-item-added-ok-toast');if(el)el.remove();");
        pWin.__agrAddToastRemoveTimer = pWin.setTimeout(parentCleanup, 1300);
      }} catch (e) {{}}
    }} catch (e) {{}}
  }}

  if (agrTbody) {{
    agrTbody.addEventListener('change', function(e) {{
      const target = e.target;
      if (!target) return;

      if (target.classList.contains('agr-price-chk')) {{
        const rk = target.getAttribute('data-rk');
        const tr = target.closest('tr');
        if (!tr || !rk) return;
        const wasChecked = Boolean(target.checked);
        if (wasChecked) {{
          tr.querySelectorAll('.agr-price-chk').forEach(other => {{
            if (other !== target) other.checked = false;
          }});
        }}
        const chks = Array.from(tr.querySelectorAll('.agr-price-chk'));
        const activeChk = chks.find(c => c.checked) || null;
        const selPcol = activeChk ? (activeChk.getAttribute('data-pcol') || '') : '';
        const selPrice = activeChk ? (parseFloat(activeChk.getAttribute('data-price')) || 0) : 0;
        const liveQ = getLiveQtyForRk(rk);
        const estCost = (selPcol && liveQ.qty > 0) ? (liveQ.qty * selPrice) : 0;

        const estSpan = tr.querySelector('.agr-est-val');
        if (estSpan) estSpan.textContent = formatMoney(estCost);
        tr.classList.toggle('agr-row-selected', Boolean(selPcol));
        syncAgrRowToWoTable(tr, rk, selPcol, selPrice, liveQ.qtyStr, estCost);
        saveAgrAnchorState(true);
        if (wasChecked && selPcol) {{
          showItemAddedSuccessToast();
        }}
        queueRowSync(rk, selPcol, liveQ.qty, 80);
        return;
      }}
    }});
  }}

  function showDeleteItemConfirmModal(woTr, rk) {{
    const targetDoc = (window.parent && window.parent.document) ? window.parent.document : document;
    const MODAL_ID = 'wo-delete-item-confirm-modal';
    const existing = targetDoc.getElementById(MODAL_ID);
    if (existing) existing.remove();

    const codeCell = woTr ? woTr.querySelector('td.cell-code .cell-center-wrap') : null;
    const descCell = woTr ? woTr.querySelector('td.cell-desc .cell-desc-wrap') : null;
    const itemCodeTxt = codeCell ? String(codeCell.textContent || '').trim() : '';
    const itemDescRaw = descCell ? String(descCell.textContent || '').trim() : '';
    const itemDescShort = itemDescRaw.length > 110 ? (itemDescRaw.slice(0, 110) + '...') : itemDescRaw;

    const backdrop = targetDoc.createElement('div');
    backdrop.id = MODAL_ID;
    backdrop.setAttribute('dir', 'rtl');
    backdrop.style.cssText = 'position:fixed;inset:0;background:rgba(2,6,23,0.72);backdrop-filter:blur(4px);z-index:9999999;display:flex;align-items:center;justify-content:center;padding:16px;font-family:Segoe UI,Cairo,Tahoma,sans-serif;';

    const card = targetDoc.createElement('div');
    card.style.cssText = 'width:100%;max-width:460px;background:linear-gradient(145deg,#b91c1c 0%,#7f1d1d 100%);border:2px solid #fca5a5;border-radius:14px;padding:20px 22px;box-shadow:0 22px 55px rgba(185,28,28,0.62),0 0 0 1px rgba(254,202,202,0.22);color:#fef2f2;text-align:right;';

    const hdr = targetDoc.createElement('div');
    hdr.style.cssText = 'display:flex;align-items:center;gap:8px;font-size:1.05rem;font-weight:900;color:#ffffff;margin-bottom:10px;';
    hdr.textContent = '⚠️ تحذير: تأكيد حذف البند';

    const msg = targetDoc.createElement('div');
    msg.style.cssText = 'font-size:0.95rem;font-weight:700;color:#fef2f2;line-height:1.65;margin-bottom:16px;background:rgba(0,0,0,0.22);border:1px solid rgba(254,202,202,0.35);border-radius:10px;padding:11px 13px;';
    msg.textContent = 'هل أنت متأكد من حذف هذا البند من جدول "حصر وتكلفة البنود الخاصة بالمقايسة"؟';

    if (itemCodeTxt || itemDescShort) {{
      const itemMeta = targetDoc.createElement('div');
      itemMeta.setAttribute('dir', 'ltr');
      itemMeta.style.cssText = 'margin-top:8px;padding-top:7px;border-top:1px solid rgba(254,202,202,0.28);font-size:0.86rem;font-weight:700;color:#fde047;text-align:left;line-height:1.45;';
      itemMeta.textContent = (itemCodeTxt ? ('[' + itemCodeTxt + '] ') : '') + itemDescShort;
      msg.appendChild(itemMeta);
    }}

    const btnsRow = targetDoc.createElement('div');
    btnsRow.style.cssText = 'display:flex;gap:10px;justify-content:flex-start;';

    const btnConfirm = targetDoc.createElement('button');
    btnConfirm.type = 'button';
    btnConfirm.textContent = 'تأكيد الحذف';
    btnConfirm.style.cssText = 'flex:1;padding:9px 14px;border-radius:9px;border:1.5px solid #fecaca;background:linear-gradient(135deg,#dc2626 0%,#991b1b 100%);color:#ffffff;font-size:0.94rem;font-weight:900;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.35);';

    const btnCancel = targetDoc.createElement('button');
    btnCancel.type = 'button';
    btnCancel.textContent = 'إلغاء';
    btnCancel.style.cssText = 'flex:1;padding:9px 14px;border-radius:9px;border:1.5px solid rgba(254,202,202,0.55);background:rgba(15,23,42,0.85);color:#f8fafc;font-size:0.94rem;font-weight:800;cursor:pointer;';

    function onKeyDown(ev) {{ if (ev.key === 'Escape') closeModal(); }}
    function closeModal() {{
      try {{ targetDoc.removeEventListener('keydown', onKeyDown); }} catch (e) {{}}
      try {{ backdrop.remove(); }} catch (e) {{}}
    }}

    targetDoc.addEventListener('keydown', onKeyDown);
    btnCancel.addEventListener('click', closeModal);
    backdrop.addEventListener('click', function(ev) {{ if (ev.target === backdrop) closeModal(); }});
    btnConfirm.addEventListener('click', function() {{
      btnConfirm.disabled = true;
      closeModal();
      const targetRow = woTr && woTr.parentElement ? woTr : findRowByRk(woTbody, rk);
      if (targetRow) targetRow.remove();
      syncWoRowToAgrTable(rk, '', '0', 0);
      refreshWoTableSummary();
      queueRowSync(rk, '', 0, 50);
    }});

    btnsRow.appendChild(btnConfirm);
    btnsRow.appendChild(btnCancel);
    card.appendChild(hdr);
    card.appendChild(msg);
    card.appendChild(btnsRow);
    backdrop.appendChild(card);
    targetDoc.body.appendChild(backdrop);
  }}

  if (woTbody) {{
    woTbody.addEventListener('click', function(e) {{
      const delBtn = e.target && e.target.closest ? e.target.closest('.wo-del-btn') : null;
      if (!delBtn || !woTbody.contains(delBtn)) return;
      e.preventDefault();
      e.stopPropagation();
      const rk = delBtn.getAttribute('data-rk');
      const tr = delBtn.closest('tr');
      if (!rk || !tr) return;
      playEmptySelectionBeep();
      showDeleteItemConfirmModal(tr, rk);
    }});

    woTbody.addEventListener('change', function(e) {{
      const target = e.target;
      if (!target) return;
      if (target.classList.contains('agr-qty-input')) {{
        const rk = target.getAttribute('data-rk');
        const tr = target.closest('tr');
        if (!tr || !rk) return;
        const st = computeRowState(tr);
        const estSpan = tr.querySelector('.agr-est-val');
        if (estSpan) estSpan.textContent = formatMoney(st.estCost);
        syncWoRowToAgrTable(rk, st.selPcol, target.value, st.estCost);
        refreshWoTableSummary();
        queueRowSync(rk, st.selPcol, st.qty, 120);
      }}
    }});

    woTbody.addEventListener('input', function(e) {{
      const target = e.target;
      if (!target || !target.classList.contains('agr-qty-input')) return;
      const rk = target.getAttribute('data-rk');
      const tr = target.closest('tr');
      if (!tr || !rk) return;
      const st = computeRowState(tr);
      const estSpan = tr.querySelector('.agr-est-val');
      if (estSpan) estSpan.textContent = formatMoney(st.estCost);
      syncWoRowToAgrTable(rk, st.selPcol, target.value, st.estCost);
      refreshWoTableSummary();
    }});

    woTbody.addEventListener('keydown', function(e) {{
      if (e.key === 'Enter' && e.target && e.target.classList.contains('agr-qty-input')) {{
        e.target.blur();
      }}
    }});
  }}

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
        pDoc.querySelector('input[aria-label="' + SEARCH_INPUT_LABEL + '"]')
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

  cleanupExpiredAddToast();
  bindParentLiveSearch();
  restoreAgrAnchorState();
  window.addEventListener('load', function() {{
    cleanupExpiredAddToast();
    bindParentLiveSearch();
    updateIframeHeight();
    restoreAgrAnchorState();
  }});
  window.addEventListener('resize', updateIframeHeight);
  setTimeout(function() {{ bindParentLiveSearch(); updateIframeHeight(); restoreAgrAnchorState(); }}, 60);
  setTimeout(function() {{ bindParentLiveSearch(); updateIframeHeight(); restoreAgrAnchorState(); }}, 220);
  setTimeout(function() {{
    bindParentLiveSearch();
    updateIframeHeight();
    restoreAgrAnchorState();
    cleanupExpiredAddToast();
    try {{
      if (window.parent && window.parent.__agrScrollAnchor && (Date.now() - window.parent.__agrScrollAnchor.ts) > 400) {{
        delete window.parent.__agrScrollAnchor;
      }}
    }} catch (e) {{}}
  }}, 500);
  setTimeout(function() {{ cleanupExpiredAddToast(); }}, 1400);
}})();
</script>
</body>
</html>"""


# ═════════════════════════════════════════════════════════════════════════════
# In-Memory Agreement Preview Dialog
# ═════════════════════════════════════════════════════════════════════════════

def _render_agreement_review_body(agreement: Dict[str, Any]) -> None:
    """Render full read-only review of the currently active agreement from memory."""
    raw_df = agreement_to_dataframe(agreement)
    agr_name = str(agreement.get("name") or agreement.get("id") or "—")
    fname = str(agreement.get("source_filename") or f"{agr_name}.xlsx")
    sheet_name = str(agreement.get("sheet_name") or "—")
    updated_txt = format_display_timestamp(agreement.get("updated_at") or agreement.get("created_at"))

    st.markdown(
        f"""<div dir="ltr" style="direction:ltr; display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; gap:8px;
            padding:10px 14px; border-radius:9px; margin-bottom:10px;
            background:linear-gradient(135deg, rgba(15,23,42,0.95) 0%, rgba(30,41,59,0.92) 100%);
            border:1.5px solid rgba(56,189,248,0.55); color:#e2e8f0; font-size:0.86rem; font-weight:700;">
            <span>📄 <strong style="color:#fb923c;">{html.escape(agr_name)}</strong>
                ({html.escape(fname)}) &nbsp;•&nbsp; Sheet: <strong style="color:#38bdf8;">{html.escape(sheet_name)}</strong>
            </span>
            <span>
                Rows: <strong style="color:#34d399;">{len(raw_df)}</strong>
                &nbsp;•&nbsp; Columns: <strong style="color:#fbbf24;">{len(raw_df.columns)}</strong>
                &nbsp;•&nbsp; <span style="color:#94a3b8;">Updated: {html.escape(updated_txt)}</span>
            </span>
        </div>""",
        unsafe_allow_html=True,
    )

    if raw_df.empty:
        st.info("ℹ️ This agreement contains no data rows.")
        return

    review_q = st.text_input(
        "🔎 Search inside agreement table:",
        value="",
        placeholder="Type code, description, unit, or price to filter preview...",
        key=f"agr_review_search_{_agr_slug(agr_name)}",
    )
    disp_df = raw_df.copy()
    if str(review_q or "").strip():
        tokens = [t for t in str(review_q).strip().lower().split() if t]
        if tokens:
            row_text = disp_df.astype(str).agg(" ".join, axis=1).str.lower()
            mask = pd.Series(True, index=disp_df.index)
            for tok in tokens:
                mask &= row_text.str.contains(re.escape(tok), regex=True, na=False)
            disp_df = disp_df[mask].copy()

    disp_df.index = range(1, len(disp_df) + 1)
    disp_df.index.name = "#"
    st.caption(f"Showing **{len(disp_df)}** of **{len(raw_df)}** row(s) (read-only).")
    st.dataframe(disp_df, height=420, **_DF_STRETCH_KWARGS)


if hasattr(st, "dialog"):
    @st.dialog("📄 معاينة جدول الاتفاقية النشطة (Agreement Review)", width="large")
    def _open_agreement_review_dialog(agreement: Dict[str, Any]) -> None:
        _render_agreement_review_body(agreement)
else:
    def _open_agreement_review_dialog(agreement: Dict[str, Any]) -> None:
        with st.expander("📄 معاينة جدول الاتفاقية النشطة", expanded=True):
            _render_agreement_review_body(agreement)


# ═════════════════════════════════════════════════════════════════════════════
# Sub-Renderers: Work Orders History & Viewer + 3-Level Storage Hub
# ═════════════════════════════════════════════════════════════════════════════

def _render_work_orders_history_and_viewer(
    state: Dict[str, Any],
    active_agr_id: str,
    active_agr: Dict[str, Any],
    ws: Dict[str, Any],
    row_lookup: Dict[str, Dict[str, Any]],
    price_cols: List[str],
) -> Optional[Dict[str, Any]]:
    """
    Render the Work Orders History & Viewer directly under the Full-Width Active Agreement Banner.
    Shows ONLY Work Orders belonging to `active_agr_id`.
    Returns the currently loaded Work Order record (or None if in New Work Order mode).
    """
    wos: Dict[str, Dict[str, Any]] = active_agr.get("work_orders") or {}
    ordered_wos = sorted(
        [wo for wo in wos.values() if isinstance(wo, dict)],
        key=lambda rec: parse_iso_timestamp(rec.get("updated_at") or rec.get("created_at")),
        reverse=True,
    )
    active_wo_no = ws.get("active_wo_number")
    if active_wo_no and active_wo_no not in wos:
        ws["active_wo_number"] = None
        active_wo_no = None

    slug = _agr_slug(active_agr_id)

    st.markdown(
        f"""<div class="agr-section-heading">
            📋 سجل أوامر الشغل للاتفاقية النشطة: <span style="color:#fb923c;">{html.escape(active_agr['name'])}</span>
            ({len(ordered_wos)} أمر شغل)
        </div>""",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        top_c1, top_c2 = st.columns([3.0, 1.5], gap="small")
        with top_c1:
            if active_wo_no:
                st.markdown(
                    f"""<div dir="rtl" style="direction:rtl; text-align:right; padding:6px 10px; border-radius:8px;
                        background:rgba(16,185,129,0.14); border:1px solid rgba(52,211,153,0.55); color:#a7f3d0; font-weight:800;">
                        ✏️ المعروض حالياً للمعاينة والتعديل: <strong style="color:#ffffff;">{html.escape(active_wo_no)}</strong>
                    </div>""",
                    unsafe_allow_html=True,
                )
            else:
                st.markdown(
                    """<div dir="rtl" style="direction:rtl; text-align:right; padding:6px 10px; border-radius:8px;
                        background:rgba(56,189,248,0.12); border:1px solid rgba(56,189,248,0.45); color:#bae6fd; font-weight:800;">
                        🆕 الوضع الحالي: إنشاء أمر شغل جديد (اختر البنود من الجدول أدناه أو اضغط على أي أمر شغل قديم لاستعراضه)
                    </div>""",
                    unsafe_allow_html=True,
                )
        with top_c2:
            if st.button(
                "➕ إنشاء أمر شغل جديد (New W.O)",
                key=f"agr_new_wo_btn_{slug}",
                type="primary",
                **_BTN_STRETCH_KWARGS,
            ):
                _reset_workspace_to_new_wo(active_agr_id, active_agr)
                st.rerun()

        if not ordered_wos:
            st.info(
                f"ℹ️ لا توجد أوامر شغل محفوظة للاتفاقية **{active_agr['name']}** حتى الآن. "
                "حدد البنود والكميات من الجدول أدناه ثم احفظ أول أمر شغل."
            )
        else:
            # Structured header row
            h1, h2, h3, h4, h5, h6 = st.columns([1.6, 1.1, 0.9, 1.3, 1.5, 1.6], gap="small")
            h1.markdown("**رقم أمر الشغل**")
            h2.markdown("**التاريخ**")
            h3.markdown("**البنود**")
            h4.markdown("**إجمالي القيمة (EGP)**")
            h5.markdown("**آخر تحديث (updated_at)**")
            h6.markdown("**إجراءات**")

            for idx_w, wo in enumerate(ordered_wos):
                wo_no = str(wo.get("wo_number") or "")
                is_cur = (active_wo_no == wo_no)
                wo_slug = hashlib.md5(f"{active_agr_id}::{wo_no}".encode("utf-8")).hexdigest()[:8]

                c1, c2, c3, c4, c5, c6 = st.columns([1.6, 1.1, 0.9, 1.3, 1.5, 1.6], gap="small")
                with c1:
                    badge = "🟢 " if is_cur else "📄 "
                    st.markdown(f"**{badge}{wo_no}**")
                with c2:
                    st.write(str(wo.get("issue_date") or "—"))
                with c3:
                    st.write(f"{int(wo.get('items_count', len(wo.get('items') or [])))}")
                with c4:
                    st.write(f"{clean_float(wo.get('grand_total', 0.0)):,.2f}")
                with c5:
                    st.caption(format_display_timestamp(wo.get("updated_at") or wo.get("created_at")))
                with c6:
                    act_a, act_b = st.columns([2.2, 1.0], gap="small")
                    with act_a:
                        btn_lbl = "✅ معروض" if is_cur else "📂 عرض / تعديل"
                        if st.button(
                            btn_lbl,
                            key=f"wo_load_{slug}_{wo_slug}_{idx_w}",
                            disabled=is_cur,
                            **_BTN_STRETCH_KWARGS,
                        ):
                            _load_wo_into_workspace(active_agr_id, active_agr, wo, row_lookup, price_cols)
                            st.rerun()
                    with act_b:
                        if st.button(
                            "🗑️",
                            key=f"wo_del_{slug}_{wo_slug}_{idx_w}",
                            help=f"حذف أمر الشغل {wo_no}",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            updated_state = delete_work_order(state, active_agr_id, wo_no)
                            st.session_state["app_state"] = updated_state
                            if active_wo_no == wo_no:
                                _reset_workspace_to_new_wo(
                                    active_agr_id,
                                    updated_state["agreements"][active_agr_id],
                                )
                            queue_local_storage_save()
                            st.session_state["agr_wo_success_msg"] = f"🗑️ تم حذف أمر الشغل '{wo_no}'."
                            st.rerun()

    loaded_wo = wos.get(active_wo_no) if active_wo_no else None
    if isinstance(loaded_wo, dict) and loaded_wo.get("items"):
        with st.container(border=True):
            st.markdown(
                f"""<div dir="rtl" style="direction:rtl; text-align:right; font-weight:900; color:#34d399; font-size:1.0rem; margin-bottom:8px;">
                    📄 تفاصيل أمر الشغل المعروض حالياً: <span style="color:#ffffff;">{html.escape(str(loaded_wo['wo_number']))}</span>
                    &nbsp;|&nbsp; <span style="color:#fb923c;">الاتفاقية: {html.escape(active_agr['name'])}</span>
                </div>""",
                unsafe_allow_html=True,
            )
            mc1, mc2, mc3, mc4 = st.columns(4)
            with mc1:
                st.metric("رقم أمر الشغل", str(loaded_wo.get("wo_number", "")))
            with mc2:
                st.metric("التاريخ", str(loaded_wo.get("issue_date", "")))
            with mc3:
                st.metric("عدد البنود", f"{len(loaded_wo.get('items', []))} بند")
            with mc4:
                st.metric("الإجمالي (EGP)", f"{clean_float(loaded_wo.get('grand_total', 0.0)):,.2f}")

            meta_line_parts = []
            if loaded_wo.get("project_site"):
                meta_line_parts.append(f"**المشروع / الموقع:** {loaded_wo['project_site']}")
            if loaded_wo.get("contractor"):
                meta_line_parts.append(f"**المقاول:** {loaded_wo['contractor']}")
            if loaded_wo.get("duration"):
                meta_line_parts.append(f"**المدة:** {loaded_wo['duration']}")
            meta_line_parts.append(f"**آخر تحديث:** {format_display_timestamp(loaded_wo.get('updated_at'))}")
            st.caption("  •  ".join(meta_line_parts))

            if str(loaded_wo.get("work_description") or "").strip():
                wd_raw = str(loaded_wo.get("work_description", ""))
                wd_dir = _detect_text_dir(wd_raw)
                wd_align = "right" if wd_dir == "rtl" else "left"
                st.markdown(
                    f"""<div dir="{wd_dir}" style="direction:{wd_dir}; text-align:{wd_align}; unicode-bidi:plaintext; padding:8px 12px; margin:6px 0 10px 0;
                        border-radius:8px; background:rgba(30,58,138,0.22); border:1px solid rgba(59,130,246,0.45);
                        color:#e2e8f0; font-size:0.9rem;">
                        <div dir="ltr" style="direction:ltr; text-align:left; margin-bottom:4px;"><strong>📋 Work Description / Scope of Work:</strong></div>
                        {html.escape(wd_raw).replace(chr(10), "<br/>")}
                    </div>""",
                    unsafe_allow_html=True,
                )

            view_df = pd.DataFrame(loaded_wo["items"])
            disp_cols = [c for c in ("Item_Code", "Description", "Unit", "Rate_Type", "W.O Qty", "Unit_Price", "Total_Price") if c in view_df.columns]
            st.dataframe(
                view_df[disp_cols],
                hide_index=True,
                column_config={
                    "Item_Code": st.column_config.TextColumn("Item"),
                    "Description": st.column_config.TextColumn("Description"),
                    "Unit": st.column_config.TextColumn("Unit"),
                    "Rate_Type": st.column_config.TextColumn("Rate Type"),
                    "W.O Qty": st.column_config.NumberColumn("Req. Quantity", format="%.2f"),
                    "Unit_Price": st.column_config.NumberColumn("Unit Price", format="%.2f"),
                    "Total_Price": st.column_config.NumberColumn("Total Price", format="%.2f"),
                },
                **_DF_STRETCH_KWARGS,
            )

    return loaded_wo


def _render_unified_storage_hub(
    state: Dict[str, Any],
    active_agr_id: str,
    active_agr: Optional[Dict[str, Any]],
    loaded_wo: Optional[Dict[str, Any]],
) -> None:
    """
    Render the unified, independent 3-Level Save, Export & Import Section:
      Level 1: Persistent Browser LocalStorage (`streamlit-local-storage`) + Reset Session
      Level 2: Export All Data (.json) & Import/Restore (.json) with Smart Merge / Replace All
      Level 3: Export-Only Excel (.xlsx) for Current Work Order & All Active Agreement Work Orders
    """
    agr_count, wo_count = count_state_totals(state)

    st.markdown(
        """<div class="storage-hub-banner">
            <h3>🗄️ منظومة الحفظ والتصدير والاستيراد الموحدة (3 مستويات مستقلة)</h3>
            <p>المستوى الأول: الحفظ التلقائي الدائم في المتصفح (LocalStorage) &nbsp;•&nbsp; المستوى الثاني: النسخ الاحتياطي الشامل (.json) والدمج الذكي &nbsp;•&nbsp; المستوى الثالث: التصدير بصيغة Excel للطباعة (.xlsx Export Only)</p>
        </div>""",
        unsafe_allow_html=True,
    )

    # Display Smart Merge / Replace All completion summary if available
    imp_report = st.session_state.get("import_summary_report")
    if isinstance(imp_report, dict) and imp_report:
        with st.container(border=True):
            rep_c1, rep_c2 = st.columns([9, 1])
            with rep_c1:
                if imp_report.get("mode") == "smart_merge":
                    agrs_add = imp_report.get("agreements_added") or []
                    agrs_upd = imp_report.get("agreements_updated") or []
                    wos_add = imp_report.get("wo_added") or []
                    wos_upd = imp_report.get("wo_updated") or []
                    wos_kept = imp_report.get("wo_kept_local") or []
                    st.success("✅ **تم تنفيذ الدمج الذكي (Smart Merge) وحفظ النتيجة في LocalStorage بنجاح!**")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("اتفاقيات مضافة", len(agrs_add))
                    m2.metric("أوامر شغل مضافة", len(wos_add))
                    m3.metric("أوامر شغل مُحدَّثة (أحدث)", len(wos_upd))
                    m4.metric("أوامر شغل مُبقى عليها (المتصفح أحدث)", len(wos_kept))

                    details_lines: List[str] = []
                    if agrs_add:
                        details_lines.append("• **اتفاقيات جديدة أُضيفت:** " + ", ".join(agrs_add))
                    if agrs_upd:
                        details_lines.append("• **اتفاقيات حُدثت بياناتها:** " + ", ".join(agrs_upd))
                    if wos_add:
                        details_lines.append(
                            "• **أوامر شغل جديدة أُضيفت:** "
                            + ", ".join(f"{x['agreement']}/{x['wo_number']}" for x in wos_add)
                        )
                    if wos_upd:
                        details_lines.append(
                            "• **أوامر شغل حُدّثت لأن الملف المستورد أحدث (`updated_at`):** "
                            + ", ".join(f"{x['agreement']}/{x['wo_number']}" for x in wos_upd)
                        )
                    if wos_kept:
                        details_lines.append(
                            "• **أوامر شغل تم الإبقاء على نسخة المتصفح لكونها أحدث (`updated_at`):** "
                            + ", ".join(f"{x['agreement']}/{x['wo_number']}" for x in wos_kept)
                        )
                    if details_lines:
                        st.markdown("\n".join(details_lines))
                    else:
                        st.info("ℹ️ جميع البيانات متطابقة بالفعل ولا توجد تغييرات جديدة.")
                else:
                    st.success(
                        f"✅ **تم تنفيذ الاستبدال الكامل (Replace All) بنجاح!** "
                        f"تم استبدال ({imp_report.get('previous_agreements_count', 0)} اتفاقية / {imp_report.get('previous_wo_count', 0)} أمر شغل) "
                        f"بـ ({imp_report.get('new_agreements_count', 0)} اتفاقية / {imp_report.get('new_wo_count', 0)} أمر شغل) وحفظها في LocalStorage."
                    )
            with rep_c2:
                if st.button("✕", key="dismiss_import_report_btn", help="إخفاء ملخص الاستيراد", **_BTN_STRETCH_KWARGS):
                    st.session_state.pop("import_summary_report", None)
                    st.rerun()

    col_l1, col_l2, col_l3 = st.columns(3, gap="medium")

    # ── Level 1: Persistent Browser LocalStorage ──
    with col_l1:
        with st.container(border=True):
            st.markdown('<span class="storage-level-badge lvl-1-badge">المستوى الأول — Browser LocalStorage</span>', unsafe_allow_html=True)
            st.markdown("#### 💾 الحفظ التلقائي الدائم على الجهاز")
            last_saved = format_display_timestamp(st.session_state.get("_ls_last_saved_at") or state.get("updated_at"))
            if agr_count > 0:
                st.success(f"محفوظ تلقائياً على هذا الجهاز ✓\n\n**{agr_count}** اتفاقية • **{wo_count}** أمر شغل\n\nآخر حفظ: `{last_saved}`")
            else:
                st.info("جلسة جديدة — سيتم الحفظ تلقائياً في LocalStorage فور رفع أول اتفاقية.")

            if st.button(
                "🗑️ مسح البيانات وبدء جلسة جديدة",
                key="ls_reset_request_btn",
                disabled=(agr_count == 0 and st.session_state.get("_ls_status") != "saved"),
                **_BTN_STRETCH_KWARGS,
            ):
                st.session_state["confirm_ls_reset"] = True
                st.rerun()

            if st.session_state.get("confirm_ls_reset", False):
                st.warning(
                    f"⚠️ تحذير: سيتم مسح جميع البيانات المحفوظة على هذا الجهاز نهائياً "
                    f"({agr_count} اتفاقية و {wo_count} أمر شغل) وبدء جلسة فارغة!"
                )
                rc1, rc2 = st.columns(2)
                with rc1:
                    if st.button("✅ تأكيد المسح النهائي", key="ls_reset_confirm_btn", type="primary", **_BTN_STRETCH_KWARGS):
                        st.session_state["app_state"] = create_empty_state()
                        st.session_state["agr_workspaces"] = {}
                        st.session_state["confirm_ls_reset"] = False
                        st.session_state.pop("pending_json_import", None)
                        st.session_state.pop("import_summary_report", None)
                        st.session_state["agr_uploader_nonce"] = int(st.session_state.get("agr_uploader_nonce", 0)) + 1
                        queue_local_storage_clear()
                        st.rerun()
                with rc2:
                    if st.button("❌ إلغاء", key="ls_reset_cancel_btn", **_BTN_STRETCH_KWARGS):
                        st.session_state["confirm_ls_reset"] = False
                        st.rerun()

    # ── Level 2: JSON Export & Smart Merge / Replace-All Import ──
    with col_l2:
        with st.container(border=True):
            st.markdown('<span class="storage-level-badge lvl-2-badge">المستوى الثاني — .json Backup &amp; Smart Merge</span>', unsafe_allow_html=True)
            st.markdown("#### 🔄 تصدير واستيراد حالة المشروع الشاملة (.json)")

            json_bytes = export_state_to_json_bytes(state)
            ts_tag = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            st.download_button(
                label="📤 Export All Data (.json)",
                data=json_bytes,
                file_name=f"agreements_work_orders_backup_{ts_tag}.json",
                mime="application/json",
                key="json_export_all_btn",
                disabled=(agr_count == 0),
                help="تنزيل ملف JSON واحد شامل يضم جميع الاتفاقيات وكافة أوامر الشغل المرتبطة بها",
                **_BTN_STRETCH_KWARGS,
            )

            json_nonce = int(st.session_state.get("json_import_nonce", 0))
            uploaded_json = st.file_uploader(
                "📥 Import & Restore (.json):",
                type=["json"],
                key=f"json_import_uploader_{json_nonce}",
                help="رفع ملف .json محفوظ مسبقاً لاستعادة أو دمج الاتفاقيات وأوامر الشغل",
            )

            if uploaded_json is not None:
                raw_j_bytes = uploaded_json.getvalue()
                j_md5 = hashlib.md5(raw_j_bytes).hexdigest()
                if st.session_state.get("_last_json_import_md5") != j_md5:
                    ok_j, parsed_inc, err_j = parse_and_validate_import_json(raw_j_bytes)
                    if not ok_j or parsed_inc is None:
                        st.error(f"❌ {err_j}")
                    else:
                        st.session_state["_last_json_import_md5"] = j_md5
                        st.session_state["pending_json_import"] = {
                            "filename": getattr(uploaded_json, "name", "backup.json"),
                            "state": parsed_inc,
                        }
                        st.rerun()

            pending_imp = st.session_state.get("pending_json_import")
            if isinstance(pending_imp, dict) and isinstance(pending_imp.get("state"), dict):
                inc_state = pending_imp["state"]
                inc_agr_cnt, inc_wo_cnt = count_state_totals(inc_state)
                inc_names = ", ".join(inc_state.get("agreements", {}).keys()) or "—"

                st.info(
                    f"📦 **ملف جاهز للاستيراد:** `{pending_imp.get('filename', 'backup.json')}`\n\n"
                    f"يحتوي على **{inc_agr_cnt}** اتفاقية ({inc_names}) و **{inc_wo_cnt}** أمر شغل."
                )

                if agr_count > 0:
                    st.warning("🛡️ **حماية ضد فقدان البيانات:** المتصفح يحتوي بالفعل على بيانات سابقة. اختر طريقة الاستيراد:")
                    merge_choice = st.radio(
                        "طريقة الاستيراد (Import Mode):",
                        options=[
                            "الدمج الذكي (Smart Merge — الخيار الافتراضي)",
                            "الاستبدال الكامل (Replace All)",
                        ],
                        index=0,
                        key="json_import_mode_radio",
                    )
                    is_replace_mode = merge_choice.startswith("الاستبدال الكامل")
                    if is_replace_mode:
                        st.error(
                            f"⚠️ **تحذير قبل التأكيد:** سيتم مسح جميع البيانات الحالية في المتصفح بالكامل "
                            f"(**{agr_count} اتفاقية** و **{wo_count} أمر شغل حالية**) واستبدالها بمحتوى ملف `.json` المستورد!"
                        )
                    ic1, ic2 = st.columns(2)
                    with ic1:
                        confirm_lbl = "⚠️ تأكيد الاستبدال الكامل" if is_replace_mode else "✅ تنفيذ الدمج الذكي"
                        if st.button(confirm_lbl, key="json_import_exec_btn", type="primary", **_BTN_STRETCH_KWARGS):
                            if is_replace_mode:
                                final_state, rep = replace_all_state(state, inc_state)
                            else:
                                final_state, rep = smart_merge_states(state, inc_state)
                            st.session_state["app_state"] = final_state
                            st.session_state["agr_workspaces"] = {}
                            st.session_state["import_summary_report"] = rep
                            st.session_state.pop("pending_json_import", None)
                            st.session_state.pop("_last_json_import_md5", None)
                            st.session_state["json_import_nonce"] = json_nonce + 1
                            queue_local_storage_save()
                            st.rerun()
                    with ic2:
                        if st.button("❌ إلغاء الاستيراد", key="json_import_cancel_btn", **_BTN_STRETCH_KWARGS):
                            st.session_state.pop("pending_json_import", None)
                            st.session_state.pop("_last_json_import_md5", None)
                            st.session_state["json_import_nonce"] = json_nonce + 1
                            st.rerun()
                else:
                    ic1, ic2 = st.columns(2)
                    with ic1:
                        if st.button("✅ استعادة البيانات الآن", key="json_restore_empty_btn", type="primary", **_BTN_STRETCH_KWARGS):
                            final_state, rep = smart_merge_states(state, inc_state)
                            st.session_state["app_state"] = final_state
                            st.session_state["agr_workspaces"] = {}
                            st.session_state["import_summary_report"] = rep
                            st.session_state.pop("pending_json_import", None)
                            st.session_state.pop("_last_json_import_md5", None)
                            st.session_state["json_import_nonce"] = json_nonce + 1
                            queue_local_storage_save()
                            st.rerun()
                    with ic2:
                        if st.button("❌ إلغاء", key="json_restore_cancel_btn", **_BTN_STRETCH_KWARGS):
                            st.session_state.pop("pending_json_import", None)
                            st.session_state.pop("_last_json_import_md5", None)
                            st.session_state["json_import_nonce"] = json_nonce + 1
                            st.rerun()

    # ── Level 3: Print-Ready Excel (.xlsx) Export Only ──
    with col_l3:
        with st.container(border=True):
            st.markdown('<span class="storage-level-badge lvl-3-badge">المستوى الثالث — Excel (.xlsx Export Only)</span>', unsafe_allow_html=True)
            st.markdown("#### 📊 التصدير بصيغة Excel للطباعة والتسليم")

            agr_name_disp = active_agr.get("name", active_agr_id) if isinstance(active_agr, dict) else ""
            active_wos = (active_agr.get("work_orders") or {}) if isinstance(active_agr, dict) else {}

            if isinstance(loaded_wo, dict) and loaded_wo.get("items"):
                single_bytes = export_single_wo_to_excel(agr_name_disp, loaded_wo)
                safe_wo_fn = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(loaded_wo.get("wo_number") or "WO"))
                st.download_button(
                    label=f"📥 تصدير أمر الشغل المعروض ({loaded_wo['wo_number']}) (.xlsx)",
                    data=single_bytes,
                    file_name=f"{safe_wo_fn}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key=f"xl_export_single_{_agr_slug(active_agr_id)}_{safe_wo_fn}",
                    **_BTN_STRETCH_KWARGS,
                )
            else:
                st.download_button(
                    label="📥 تصدير أمر الشغل المعروض حالياً (.xlsx)",
                    data=b"",
                    file_name="work_order.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="xl_export_single_disabled",
                    disabled=True,
                    help="اختر أمر شغل من السجل أو أنشئ أمر شغل جديداً ثم اضغط هنا لتصديره",
                    **_BTN_STRETCH_KWARGS,
                )

            if active_wos and isinstance(active_agr, dict):
                all_bytes = export_all_agreement_wos_to_excel(agr_name_disp, active_wos)
                safe_agr_fn = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(agr_name_disp or "Agreement"))
                st.download_button(
                    label=f"📚 تصدير جميع أوامر الشغل للاتفاقية {agr_name_disp} ({len(active_wos)}) (.xlsx)",
                    data=all_bytes,
                    file_name=f"{safe_agr_fn}_All_Work_Orders.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"xl_export_all_{_agr_slug(active_agr_id)}_{len(active_wos)}",
                    **_BTN_STRETCH_KWARGS,
                )
            else:
                st.download_button(
                    label="📚 تصدير جميع أوامر الشغل للاتفاقية النشطة (.xlsx)",
                    data=b"",
                    file_name="all_work_orders.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="xl_export_all_disabled",
                    disabled=True,
                    help="أنشئ أمر شغل واحداً على الأقل في الاتفاقية النشطة لتفعيل التصدير الجماعي",
                    **_BTN_STRETCH_KWARGS,
                )

            st.caption("ℹ️ تصدير Excel بتنسيق هندسي RTL جاهز للطباعة والتسليم فقط (لا يوجد استيراد Excel لأوامر الشغل).")


# ═════════════════════════════════════════════════════════════════════════════
# Main UI Renderer
# ═════════════════════════════════════════════════════════════════════════════

def render_agreement_wo_section() -> None:
    """Render the complete Multi-Agreement & Work Order Management interface."""
    # ── Stage A: Persistent LocalStorage Initialization & Hydration ──
    local_s, had_ls_key_before = create_local_storage()
    hydrated = hydrate_state_from_local_storage(local_s, had_ls_key_before)

    state: Dict[str, Any] = normalize_state(st.session_state.get("app_state"))
    st.session_state["app_state"] = state

    agr_count, wo_count = count_state_totals(state)
    ls_status = st.session_state.get("_ls_status", "checking")

    if not hydrated and agr_count == 0:
        pill_cls = "ls-status-checking"
        pill_txt = "🔄 جارٍ فحص البيانات المحفوظة على هذا الجهاز..."
    elif agr_count > 0 or ls_status == "saved":
        pill_cls = "ls-status-saved"
        pill_txt = "محفوظ تلقائياً على هذا الجهاز ✓"
    else:
        pill_cls = "ls-status-empty"
        pill_txt = "ℹ️ جلسة جديدة — جاهز لرفع الاتفاقيات أو استيراد نسخة .json"

    st.markdown(
        f"""<div class="ls-status-bar">
            <span class="ls-status-pill {pill_cls}">{pill_txt}</span>
            <span class="ls-meta-counts">إجمالي المحفوظ: <strong style="color:#f8fafc;">{agr_count}</strong> اتفاقية &nbsp;•&nbsp; <strong style="color:#34d399;">{wo_count}</strong> أمر شغل</span>
        </div>""",
        unsafe_allow_html=True,
    )

    # Show 3-second green success panel after uploading valid Agreement Excel file(s)
    ok_toast = st.session_state.pop("agr_upload_success_toast", None)
    if isinstance(ok_toast, dict):
        _render_upload_success_toast(
            agr_name=str(ok_toast.get("agr_name", "")),
            filename=str(ok_toast.get("filename", "")),
            rows_count=int(ok_toast.get("rows", 0)),
            sheet_name=str(ok_toast.get("sheet", "")),
        )

    # ── Stage B: Multi-Agreement Dropdown & Upload Additional Agreement Control ──
    agreements: Dict[str, Dict[str, Any]] = state.get("agreements") or {}
    agreement_ids = list(agreements.keys())

    if agreement_ids:
        active_id = state.get("active_agreement_id", "")
        if active_id not in agreements:
            active_id = agreement_ids[0]
            state["active_agreement_id"] = active_id

        top_sel_col, top_add_col, top_rev_col = st.columns([2.6, 1.8, 1.3], gap="small")
        with top_sel_col:
            selected_id = st.selectbox(
                "📂 الاتفاقية النشطة (Select Loaded Agreement):",
                options=agreement_ids,
                index=agreement_ids.index(active_id),
                key="agr_active_selector",
            )
        if selected_id and selected_id != active_id and selected_id in agreements:
            state["active_agreement_id"] = selected_id
            active_id = selected_id
            queue_local_storage_save()

        with top_add_col:
            st.markdown('<div style="height: 28px;"></div>', unsafe_allow_html=True)
            if st.button(
                "➕ رفع اتفاقية جديدة / إضافية (Upload Additional Agreement)",
                key="agr_toggle_add_btn",
                **_BTN_STRETCH_KWARGS,
            ):
                st.session_state["show_add_agreement_panel"] = not bool(
                    st.session_state.get("show_add_agreement_panel", False)
                )
                st.rerun()

        with top_rev_col:
            st.markdown('<div style="height: 28px;"></div>', unsafe_allow_html=True)
            if st.button(
                "📄 معاينة جدول الاتفاقية",
                key="agr_review_active_btn",
                **_BTN_STRETCH_KWARGS,
            ):
                _open_agreement_review_dialog(agreements[active_id])

    show_upload_panel = (len(agreement_ids) == 0) or bool(st.session_state.get("show_add_agreement_panel", False))
    if show_upload_panel:
        with st.container(border=True):
            up_hdr_l, up_hdr_r = st.columns([5.0, 1.0])
            with up_hdr_l:
                st.markdown(
                    "**📤 رفع ملف اتفاقية جديد / إضافي (.xlsx)** — تتم إضافة الاتفاقيات الجديدة دون مسح الاتفاقيات المحملة مسبقاً."
                )
            with up_hdr_r:
                if len(agreement_ids) > 0:
                    if st.button("✕ إغلاق", key="close_add_agr_panel_btn", **_BTN_STRETCH_KWARGS):
                        st.session_state["show_add_agreement_panel"] = False
                        st.rerun()

            up_nonce = int(st.session_state.get("agr_uploader_nonce", 0))
            custom_agr_name = st.text_input(
                "🏷️ اسم الاتفاقية (اختياري — يُؤخذ تلقائياً من اسم الملف مثل F1, F2):",
                value="",
                placeholder="مثال: F1 أو F2 (اتركه فارغاً لاستخدام اسم الملف تلقائياً عند رفع ملف أو عدة ملفات)",
                key=f"agr_custom_name_input_{up_nonce}",
            )
            uploaded_files = st.file_uploader(
                "اختر ملف أو ملفات Excel للاتفاقيات (.xlsx):",
                type=["xlsx"],
                accept_multiple_files=True,
                key=f"agr_multi_uploader_{up_nonce}",
            )

            if uploaded_files:
                files_list = uploaded_files if isinstance(uploaded_files, list) else [uploaded_files]
                added_summary: List[Dict[str, Any]] = []
                rejected_first: Optional[Dict[str, Any]] = None

                for idx_f, uf in enumerate(files_list):
                    raw_b = uf.getvalue()
                    fname = getattr(uf, "name", f"Agreement_{idx_f + 1}.xlsx")
                    ok_p, payload, diffs, found_hdrs, used_sheet = parse_agreement_excel_bytes(
                        file_bytes=raw_b,
                        filename=fname,
                        sheet_name=None,
                    )
                    if not ok_p or payload is None:
                        if rejected_first is None:
                            rejected_first = {
                                "found_cols": found_hdrs,
                                "diffs": diffs,
                                "filename": fname,
                                "sheet_name": used_sheet,
                            }
                    else:
                        desired_name = (
                            custom_agr_name.strip()
                            if (custom_agr_name.strip() and len(files_list) == 1)
                            else ""
                        )
                        state, new_id = add_agreement(
                            state=state,
                            name=desired_name,
                            source_filename=fname,
                            sheet_name=payload["sheet_name"],
                            columns=payload["columns"],
                            rows=payload["rows"],
                        )
                        added_summary.append({
                            "agr_name": new_id,
                            "filename": fname,
                            "rows": payload["rows_count"],
                            "sheet": payload["sheet_name"],
                        })

                if rejected_first is not None:
                    play_warning_sound(force=True)
                    _render_upload_error_modal(
                        found_cols=rejected_first["found_cols"],
                        diffs=rejected_first["diffs"],
                        filename=rejected_first["filename"],
                        sheet_name=rejected_first["sheet_name"],
                    )

                if added_summary:
                    st.session_state["app_state"] = state
                    st.session_state["show_add_agreement_panel"] = False
                    st.session_state["agr_uploader_nonce"] = up_nonce + 1
                    st.session_state["agr_upload_success_toast"] = added_summary[-1]
                    queue_local_storage_save()
                    st.rerun()

    # If no agreements loaded yet, show prompt + unified 3-level storage hub (so Level 2 JSON restore works right away)
    if not agreement_ids:
        st.info(
            "📤 ارفع ملف **اتفاقية Excel (.xlsx)** أعلاه (مثل `F1.xlsx`, `F2.xlsx`) أو استورد ملف حالة محفوظة **`.json`** من القسم الموحد أدناه."
        )
        _render_unified_storage_hub(state=state, active_agr_id="", active_agr=None, loaded_wo=None)
        flush_local_storage_if_needed(local_s)
        return

    # ── Stage C: Full-Width Centered Active Agreement Banner (100% width) ──
    active_agr_id = state["active_agreement_id"]
    active_agr = agreements[active_agr_id]
    agr_name = str(active_agr.get("name") or active_agr_id)
    agr_fname = str(active_agr.get("source_filename") or f"{agr_name}.xlsx")
    agr_wos = active_agr.get("work_orders") or {}
    agr_rows_cnt = len(active_agr.get("rows") or [])
    agr_updated = format_display_timestamp(active_agr.get("updated_at") or active_agr.get("created_at"))

    st.markdown(
        f"""<div class="active-agr-banner">
            <div class="active-agr-banner-title">
                الاتفاقية النشطة: <span class="agr-name-highlight">{html.escape(agr_name)}</span>
            </div>
            <div class="active-agr-banner-sub">
                الملف المرجعي: <strong>{html.escape(agr_fname)}</strong>
                &nbsp;•&nbsp; عدد بنود الاتفاقية: <strong>{agr_rows_cnt}</strong>
                &nbsp;•&nbsp; عدد أوامر الشغل المحفوظة: <strong>{len(agr_wos)}</strong>
                &nbsp;•&nbsp; آخر تحديث: <strong>{html.escape(agr_updated)}</strong>
            </div>
        </div>""",
        unsafe_allow_html=True,
    )

    # Prepare active agreement DataFrame, column roles, and lookup map
    agr_df = agreement_to_dataframe(active_agr)
    excel_cols = [
        c for c in agr_df.columns
        if not str(c).startswith("_") and c not in ("Select", "Req. Quantity", "اختيار", "الكمية المطلوبة")
    ]
    roles = resolve_column_roles(agr_df[excel_cols]) if not agr_df.empty else {
        "code_col": None, "desc_col": None, "unit_col": None, "price_cols": [], "numeric_cols": set()
    }
    code_col = roles["code_col"]
    desc_col = roles["desc_col"]
    unit_col = roles["unit_col"]
    price_cols = roles["price_cols"]
    numeric_cols = roles["numeric_cols"]

    key_map = build_unique_key_map(agr_df[excel_cols]) if not agr_df.empty else {}
    all_rows = []
    section_titles: List[str] = []
    seen_sections: set = set()
    current_section = ""
    for order_idx, (u_key, r_dict) in enumerate(key_map.items()):
        row_copy = {c: r_dict.get(c, "") for c in excel_cols}
        row_copy["_row_key"] = u_key
        row_copy["_excel_order"] = order_idx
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

    row_lookup: Dict[str, Dict[str, Any]] = {}
    if not full_df.empty:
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

    ws = _ensure_workspace(active_agr_id, active_agr)
    ws["row_lookup"] = row_lookup

    # Display feedback message after WO save/update/delete
    wo_success_msg = st.session_state.pop("agr_wo_success_msg", "")
    if wo_success_msg:
        st.success(wo_success_msg)

    # ── Stage D: Work Orders History & Viewer (Active Agreement Only) ──
    loaded_wo = _render_work_orders_history_and_viewer(
        state=state,
        active_agr_id=active_agr_id,
        active_agr=active_agr,
        ws=ws,
        row_lookup=row_lookup,
        price_cols=price_cols,
    )

    # ── Stage E: Interactive Search, Filter & Resizable Agreement/W.O Tables ──
    slug = _agr_slug(active_agr_id)
    editor_rev = int(ws.get("editor_rev", 1))
    cart_ver = int(ws.get("cart_ver", 0))
    search_label = f"🔎 Search ({agr_name} — Item, Description, Unit...) and create W.O"
    search_key = f"agr_search_{slug}"
    filter_key = f"agr_section_filter_{slug}"
    sync_key = f"agr_cart_sync_payload_{slug}_{editor_rev}"

    c_srch, c_flt, c_cart_info = st.columns([2.4, 1.6, 1.0], gap="small")
    with c_srch:
        st.text_input(
            search_label,
            value=st.session_state.get(search_key, ""),
            key=search_key,
            placeholder="e.g. C.009, plastering, brick, M2...",
        )

    with c_flt:
        filter_options = ["Show all"] + section_titles
        if st.session_state.get(filter_key) not in filter_options:
            st.session_state[filter_key] = "Show all"
        selected_section = st.selectbox(
            "📂 Filter (Category):",
            options=filter_options,
            key=filter_key,
        )

    st.markdown(
        """<style>
        div[data-testid="stTextInput"]:has(input[aria-label^="agr_cart_sync_payload"]) {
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
        div[data-testid="stTextInput"]:has(input[aria-label*="Search ("]) div[data-testid="InputInstructions"] {
            display: none !important;
        }
        </style>""",
        unsafe_allow_html=True,
    )
    st.text_input(
        sync_key,
        key=sync_key,
        label_visibility="collapsed",
        on_change=_process_agr_cart_sync,
        args=(active_agr_id, sync_key),
    )

    cart: Dict[str, Dict[str, Any]] = ws["cart"]
    for rk_c, c_item in cart.items():
        if rk_c in row_lookup:
            sel_pc = str(c_item.get("selected_price_col") or (price_cols[0] if price_cols else ""))
            c_item["selected_price_col"] = sel_pc
            c_item["Unit_Price"] = row_lookup[rk_c]["prices"].get(sel_pc, row_lookup[rk_c]["Unit_Price"])

    with c_cart_info:
        st.markdown(
            f"""<div dir="ltr" style="direction:ltr; margin-top:26px; padding:7px 10px; border-radius:8px;
                background:rgba(16,185,129,0.16); border:1.5px solid #10b981; color:#a7f3d0;
                font-weight:800; text-align:center;">
                Selected W.O items: {len(cart)}
            </div>""",
            unsafe_allow_html=True,
        )

    if selected_section and selected_section != "Show all" and not full_df.empty:
        filtered_df = full_df[full_df["_section_title"] == selected_section].reset_index(drop=True)
    else:
        filtered_df = full_df.copy()

    sheet_sig = hashlib.md5(
        f"{agr_name}||{active_agr.get('sheet_name', '')}||{'|'.join(excel_cols)}".encode("utf-8")
    ).hexdigest()[:6]

    table_html = _build_agreement_resizable_table_html(
        agreement_id=active_agr_id,
        filtered_df=filtered_df,
        excel_cols=excel_cols,
        code_col=code_col,
        desc_col=desc_col,
        unit_col=unit_col,
        price_cols=price_cols,
        numeric_cols=numeric_cols,
        cart=cart,
        sheet_sig=sheet_sig,
        sync_input_label=sync_key,
        search_input_label=search_label,
        editor_rev=editor_rev,
        cart_ver=cart_ver,
        full_df=full_df,
    )
    est_height_agr = min(610, 120 + max(1, len(filtered_df)) * 42)
    est_height_wo = min(560, 150 + max(1, len(cart)) * 44)
    est_height = est_height_agr + est_height_wo + 28
    render_html_iframe(table_html, height=est_height, scrolling=False)

    # ── Stage F: Work Order Creation / Editing Form (with AI Assistant) ──
    editing_wo_no = ws.get("active_wo_number")
    form_prefix = f"agr_{slug}_{editor_rev}"
    wo_no_key = f"{form_prefix}_wo_number"
    date_key = f"{form_prefix}_issue_date"
    site_key = f"{form_prefix}_project_site"
    contr_key = f"{form_prefix}_contractor"
    dur_key = f"{form_prefix}_duration"
    desc_key = f"{form_prefix}_work_desc"
    notes_key = f"{form_prefix}_notes"

    form_heading = (
        f"✏️ تعديل أمر الشغل: {editing_wo_no} (الاتفاقية: {agr_name})"
        if editing_wo_no
        else f"📝 إنشاء أمر شغل جديد (الاتفاقية: {agr_name})"
    )
    st.markdown(
        f"""<div dir="rtl" style="direction:rtl; text-align:right; font-size:1.05rem; font-weight:900; color:#fbbf24; margin:14px 0 6px 0;">
            {html.escape(form_heading)}
        </div>""",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        f_r1_c1, f_r1_c2, f_r1_c3 = st.columns([1.2, 1.0, 1.4])
        with f_r1_c1:
            wo_number = st.text_input(
                "🔢 Work Order No. (W.O No.):",
                value=str(ws.get("form_wo_number") or suggest_next_wo_number(agr_name, agr_wos)),
                key=wo_no_key,
            )
            ws["form_wo_number"] = wo_number
        with f_r1_c2:
            issue_date = st.date_input(
                "📅 Issue Date:",
                value=_parse_date_safe(ws.get("form_issue_date")),
                key=date_key,
            )
            ws["form_issue_date"] = str(issue_date)
        with f_r1_c3:
            project_site = st.text_input(
                "🏗️ Project / Site:",
                value=str(ws.get("form_project_site") or ""),
                placeholder="Enter project or site name...",
                key=site_key,
            )
            ws["form_project_site"] = project_site

        f_r2_c1, f_r2_c2 = st.columns([1.6, 1.2])
        with f_r2_c1:
            contractor_name = st.text_input(
                "🏢 Contractor / Company Name:",
                value=str(ws.get("form_contractor") or ""),
                placeholder="Enter contractor or company name...",
                key=contr_key,
            )
            ws["form_contractor"] = contractor_name
        with f_r2_c2:
            exec_duration = st.text_input(
                "⏱️ Execution Duration (Optional):",
                value=str(ws.get("form_duration") or ""),
                placeholder="e.g. 30 Days",
                key=dur_key,
            )
            ws["form_duration"] = exec_duration

        work_description = st.text_area(
            "📋 Work Description / Scope of Work:",
            value=str(ws.get("form_work_desc") or ""),
            height=110,
            placeholder="Write scope of work in Arabic (for engineering English translation) or English (for proofreading & refinement)...",
            key=desc_key,
        )
        ws["form_work_desc"] = work_description
        _bind_work_desc_auto_bidi(work_description, desc_key)

        wo_notes = st.text_input(
            "🗒️ Notes (Optional):",
            value=str(ws.get("form_notes") or ""),
            placeholder="Any additional notes...",
            key=notes_key,
        )
        ws["form_notes"] = wo_notes

        ai_btn_c1, ai_btn_c2 = st.columns(2)
        with ai_btn_c1:
            btn_translate_en = st.button(
                "🌐 Translate to English",
                key=f"{form_prefix}_ai_translate_btn",
                help="Translate Arabic work description into 3 professional civil/masonry/plastering English proposals.",
                **_BTN_STRETCH_KWARGS,
            )
        with ai_btn_c2:
            btn_correct_refine = st.button(
                "✨ Correct & Refine",
                key=f"{form_prefix}_ai_refine_btn",
                help="Proofread & refine English work description into 3 engineering proposals (Concise, Standard, Detailed).",
                **_BTN_STRETCH_KWARGS,
            )

        if btn_translate_en or btn_correct_refine:
            ai_mode = "translate" if btn_translate_en else "refine"
            ws["ai_applied_notice"] = ""
            ws["ai_error"] = ""
            spinner_msg = (
                "🌐 Translating Arabic scope into 3 engineering English proposals..."
                if ai_mode == "translate"
                else "✨ Proofreading & refining English scope into 3 engineering proposals..."
            )
            with st.spinner(spinner_msg):
                proposals_res, err_res = call_wo_ai_assistant(
                    text=work_description,
                    mode=ai_mode,
                    model_name=ws.get("gemini_model", GEMINI_WO_MODELS[0]),
                )
            if proposals_res:
                ws["ai_proposals"] = proposals_res
                ws["ai_mode"] = ai_mode
            if err_res:
                ws["ai_error"] = err_res

        if ws.get("ai_error"):
            st.warning(f"⚠️ {ws['ai_error']}")
        if ws.get("ai_applied_notice"):
            st.success(ws["ai_applied_notice"])

        ai_proposals = ws.get("ai_proposals") or []
        if ai_proposals:
            p_mode = ws.get("ai_mode", "")
            p_title = (
                "🌐 AI Engineering English Translation Proposals"
                if p_mode == "translate"
                else "✨ AI Proofread & Refined Engineering Proposals"
            )
            hdr_left, hdr_right = st.columns([3.8, 1.0])
            with hdr_left:
                st.markdown(
                    f"""<div dir="ltr" style="direction:ltr; text-align:left; font-size:0.95rem; font-weight:800; color:#38bdf8; margin:6px 0 4px 0;">
                        {p_title}
                    </div>""",
                    unsafe_allow_html=True,
                )
            with hdr_right:
                st.button(
                    "🗑️ Clear",
                    key=f"{form_prefix}_ai_clear_btn",
                    on_click=_clear_wo_ai_proposals,
                    args=(active_agr_id,),
                    **_BTN_STRETCH_KWARGS,
                )

            _badge_colors = [
                ("#0ea5e9", "rgba(14,165,233,0.14)"),
                ("#10b981", "rgba(16,185,129,0.14)"),
                ("#a855f7", "rgba(168,85,247,0.14)"),
            ]
            for p_idx, prop in enumerate(ai_proposals, start=1):
                p_label = str(prop.get("label") or f"Proposal {p_idx}")
                p_text = str(prop.get("text") or "")
                b_col, b_bg = _badge_colors[(p_idx - 1) % len(_badge_colors)]
                with st.container(border=True):
                    pc1, pc2 = st.columns([3.4, 1.0])
                    with pc1:
                        st.markdown(
                            f"""<div dir="ltr" style="direction:ltr; text-align:left; display:inline-block;
                                padding:3px 10px; border-radius:6px; background:{b_bg};
                                border:1px solid {b_col}; color:#f8fafc; font-size:0.84rem; font-weight:700;">
                                Proposal {p_idx}: {html.escape(p_label)}
                            </div>""",
                            unsafe_allow_html=True,
                        )
                    with pc2:
                        st.button(
                            "📥 Use This",
                            key=f"{form_prefix}_ai_use_btn_{p_idx}",
                            on_click=_apply_wo_ai_proposal,
                            args=(active_agr_id, desc_key, p_text),
                            **_BTN_STRETCH_KWARGS,
                        )
                    st.code(p_text, language=None, wrap_lines=True)

        submit_label = (
            f"💾 حفظ التعديلات على أمر الشغل ({editing_wo_no})"
            if editing_wo_no
            else "💾 حفظ وإنشاء أمر الشغل (Save Work Order)"
        )
        submitted_wo = st.button(
            submit_label,
            type="primary",
            key=f"{form_prefix}_submit_btn",
            **_BTN_STRETCH_KWARGS,
        )

    if submitted_wo:
        selected_list = [
            (rk_it, v)
            for rk_it, v in cart.items()
            if round(clean_float(v.get("qty", 0.0)), 2) > 0.0
        ]
        wo_no_clean = str(wo_number or "").strip()

        existing_other_nos = {
            k.strip().lower()
            for k in agr_wos.keys()
            if (not editing_wo_no) or (k.strip().lower() != str(editing_wo_no).strip().lower())
        }

        if not selected_list:
            st.error("⚠️ يرجى تحديد بند واحد على الأقل وإدخال كمية (Req. Quantity) أكبر من الصفر قبل الحفظ.")
        elif not wo_no_clean:
            st.error("⚠️ يرجى إدخال رقم أمر شغل صحيح (W.O No.).")
        elif wo_no_clean.lower() in existing_other_nos:
            st.error(f"⚠️ رقم أمر الشغل '{wo_no_clean}' موجود بالفعل في الاتفاقية '{agr_name}'. يرجى اختيار رقم فريد.")
        else:
            summary_rows = []
            grand_total = 0.0
            for rk_it, it in selected_list:
                q_v = round(clean_float(it["qty"]), 2)
                p_v = round(clean_float(it["Unit_Price"]), 2)
                t_v = round(q_v * p_v, 2)
                grand_total += t_v
                summary_rows.append({
                    "row_key": rk_it,
                    "Item_Code": it["Item_Code"],
                    "Description": it["Description"],
                    "Unit": it["Unit"],
                    "Rate_Type": clean_cell_str(it.get("selected_price_col", "")) or "—",
                    "W.O Qty": q_v,
                    "Unit_Price": p_v,
                    "Total_Price": t_v,
                })

            wo_payload = {
                "wo_number": wo_no_clean,
                "issue_date": str(issue_date),
                "project_site": str(project_site or "").strip(),
                "contractor": str(contractor_name or "").strip(),
                "duration": str(exec_duration or "").strip(),
                "work_description": str(work_description or "").strip(),
                "notes": str(wo_notes or "").strip(),
                "items_count": len(summary_rows),
                "grand_total": round(grand_total, 2),
                "items": summary_rows,
            }

            updated_state = upsert_work_order(
                state=state,
                agreement_id=active_agr_id,
                wo_record=wo_payload,
                original_wo_number=editing_wo_no,
            )
            st.session_state["app_state"] = updated_state
            saved_wo = updated_state["agreements"][active_agr_id]["work_orders"][wo_no_clean]
            _load_wo_into_workspace(
                active_agr_id,
                updated_state["agreements"][active_agr_id],
                saved_wo,
                row_lookup,
                price_cols,
            )
            queue_local_storage_save()
            action_word = "تحديث" if editing_wo_no else "إنشاء وحفظ"
            st.session_state["agr_wo_success_msg"] = (
                f"✅ تم {action_word} أمر الشغل '{wo_no_clean}' في الاتفاقية '{agr_name}' وحفظه تلقائياً في LocalStorage!"
            )
            st.rerun()

    # ── Stage G: Unified 3-Level Save, Export & Import Section ──
    _render_unified_storage_hub(
        state=state,
        active_agr_id=active_agr_id,
        active_agr=active_agr,
        loaded_wo=loaded_wo,
    )

    # ── Stage H: Flush any queued LocalStorage writes at the end of settled render ──
    flush_local_storage_if_needed(local_s)


# Backward-compatible alias
render_m15_agreement_wo_section = render_agreement_wo_section
