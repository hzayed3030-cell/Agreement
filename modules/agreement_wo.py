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
    load_wo_history,
    resolve_column_roles,
    save_upload_meta,
    save_wo_history,
    suggest_next_wo_number,
    sync_agreement_excel,
    validate_uploaded_excel_headers,
)
from utils.iframe_helper import render_html_iframe
from utils.sound_alert import play_warning_sound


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
    """Return 'rtl' if the first strong directional letter in text is Arabic, else 'ltr'."""
    for ch in str(text or ""):
        if ("\u0600" <= ch <= "\u06FF") or ("\u0750" <= ch <= "\u077F") or ("\u08A0" <= ch <= "\u08FF") or ("\uFB50" <= ch <= "\uFDFF") or ("\uFE70" <= ch <= "\uFEFF"):
            return "rtl"
        if ("A" <= ch <= "Z") or ("a" <= ch <= "z"):
            return "ltr"
    return "ltr"


def _bind_work_desc_auto_bidi(current_value: str) -> None:
    """
    Dynamically switch Work Description textarea direction between RTL (Arabic)
    and LTR (English) in real time on every keystroke and after programmatic updates.
    """
    init_dir = _detect_text_dir(current_value)
    init_align = "right" if init_dir == "rtl" else "left"
    st.markdown(
        f"""
        <style>
        .st-key-agr_wo_work_desc textarea {{
            direction: {init_dir};
            text-align: {init_align};
            unicode-bidi: plaintext;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )
    js_code = """<!DOCTYPE html><html><head><meta charset="utf-8"></head>
    <body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <script>
    (function() {
      try {
        var pDoc = (window.parent && window.parent.document) ? window.parent.document : document;
        var AR_RE = /[\\u0600-\\u06FF\\u0750-\\u077F\\u08A0-\\u08FF\\uFB50-\\uFDFF\\uFE70-\\uFEFF]/;
        var EN_RE = /[A-Za-z]/;

        function detectDir(val) {
          var s = String(val || '');
          for (var i = 0; i < s.length; i++) {
            var ch = s.charAt(i);
            if (AR_RE.test(ch)) return 'rtl';
            if (EN_RE.test(ch)) return 'ltr';
          }
          return 'ltr';
        }

        function applyDir(ta) {
          if (!ta) return;
          var d = detectDir(ta.value);
          ta.setAttribute('dir', d);
          ta.style.direction = d;
          ta.style.textAlign = (d === 'rtl') ? 'right' : 'left';
          ta.style.unicodeBidi = 'plaintext';
        }

        function findTextarea() {
          var ta = pDoc.querySelector('.st-key-agr_wo_work_desc textarea');
          if (ta) return ta;
          var all = pDoc.querySelectorAll('textarea');
          for (var i = 0; i < all.length; i++) {
            var lbl = (all[i].getAttribute('aria-label') || '');
            if (lbl.indexOf('Work Description / Scope of Work') !== -1) return all[i];
          }
          return null;
        }

        function attach() {
          var ta = findTextarea();
          if (!ta) return false;
          applyDir(ta);
          if (ta.dataset.agrAutoBidiBound !== '1') {
            ta.dataset.agrAutoBidiBound = '1';
            var handler = function() { applyDir(ta); };
            ta.addEventListener('input', handler, true);
            ta.addEventListener('keyup', handler, true);
            ta.addEventListener('paste', function() { setTimeout(handler, 0); }, true);
            ta.addEventListener('change', handler, true);
          }
          return true;
        }

        if (!attach()) {
          var tries = 0;
          var timer = setInterval(function() {
            tries++;
            if (attach() || tries > 25) clearInterval(timer);
          }, 120);
        }
      } catch (e) {}
    })();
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
# Work Order Items Table Builder (Directly Below Agreement Items Table)
# ═════════════════════════════════════════════════════════════════════════════

def _build_work_order_items_table_html(cart: Dict[str, Dict[str, Any]]) -> str:
    """
    Build the styled 'Work Order Items' table rendered directly below Agreement Items Table.
    Displays all validated items added via the 'إضافة' (✓) button with live totals and per-row Remove buttons.
    """
    rows_html: List[str] = []
    grand_total = 0.0
    valid_entries = [
        (rk, it) for rk, it in cart.items()
        if isinstance(it, dict) and round(clean_float(it.get("qty", 0.0), 0.0), 2) > 0
    ]

    if not valid_entries:
        rows_html.append(
            '<tr><td colspan="9" class="woi-empty-td">'
            'No items added yet. Select a rate type (<strong>Supply &amp; Apply</strong> or <strong>Manpower</strong>), '
            'enter a valid <strong>Quantity (&gt; 0)</strong>, and click the <strong>✓</strong> button in the <strong>إضافة</strong> column above.'
            '</td></tr>'
        )
    else:
        for idx, (rk, it) in enumerate(valid_entries, start=1):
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
            grand_total += tot

            zebra_cls = "woi-even-row" if (idx % 2 == 1) else "woi-odd-row"
            rows_html.append(
                f'<tr class="woi-row {zebra_cls}" data-rk="{rk_esc}">'
                f'<td class="woi-td woi-td-idx">{idx}</td>'
                f'<td class="woi-td woi-td-code">{code_val}</td>'
                f'<td class="woi-td woi-td-desc"><div class="woi-desc-wrap" dir="auto">{desc_val}</div></td>'
                f'<td class="woi-td woi-td-unit">{unit_val}</td>'
                f'<td class="woi-td woi-td-rate-type"><span class="{badge_cls}">{rate_type_esc}</span></td>'
                f'<td class="woi-td woi-td-price">{u_price:,.2f}</td>'
                f'<td class="woi-td woi-td-qty">{qty:,.2f}</td>'
                f'<td class="woi-td woi-td-total">{tot:,.2f}</td>'
                f'<td class="woi-td woi-td-rm">'
                f'<button type="button" class="woi-rm-btn" data-rk="{rk_esc}" title="Remove item from Work Order Items (reverts إضافة button to red)">✕</button>'
                f'</td>'
                f'</tr>'
            )

    tfoot_html = ""
    if valid_entries:
        tfoot_html = (
            '<tfoot><tr class="woi-total-row">'
            '<td colspan="7" class="woi-total-lbl">Grand Total Amount (EGP)</td>'
            f'<td class="woi-total-val">{grand_total:,.2f}</td>'
            '<td class="woi-total-spacer"></td>'
            '</tr></tfoot>'
        )

    tbody_joined = "".join(rows_html)
    count_items = len(valid_entries)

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
    font-size: 0.90rem;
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
    gap: 8px;
    flex-wrap: wrap;
  }}
  .woi-pill {{
    padding: 4px 10px;
    border-radius: 7px;
    background: rgba(16, 185, 129, 0.18);
    border: 1px solid rgba(52, 211, 153, 0.55);
    color: #a7f3d0;
    font-size: 0.76rem;
    font-weight: 800;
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
    max-height: 360px;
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
    padding: 7px 6px;
    font-size: 0.73rem;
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
  tr.woi-row:hover {{ background: rgba(51, 65, 85, 0.65); }}
  td.woi-td {{
    padding: 6px 6px;
    vertical-align: middle;
    text-align: center;
    font-size: 0.76rem;
    border-bottom: 1px solid rgba(148, 163, 184, 0.20);
    border-right: 1px solid rgba(148, 163, 184, 0.18);
    word-wrap: break-word;
  }}
  td.woi-td:last-child {{ border-right: none; }}
  td.woi-td-idx {{ font-weight: 800; color: #94a3b8; }}
  td.woi-td-code {{ font-weight: 900; color: #fbbf24; }}
  td.woi-td-desc {{ text-align: left; background: rgba(2, 132, 199, 0.04); }}
  .woi-desc-wrap {{
    font-size: 0.75rem;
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
    padding: 2px 8px;
    border-radius: 6px;
    font-size: 0.71rem;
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
      <span class="woi-main-title">📦 Work Order Items</span>
      <span class="woi-sub-badge">Validated items added from Agreement Items Table • Removing an item reverts its إضافة (✓) button to red</span>
    </div>
    <div class="woi-actions-group">
      <span class="woi-pill">Items: {count_items}</span>
      <span class="woi-pill">Total: {grand_total:,.2f} EGP</span>
      <button type="button" id="woi-clear-all-btn" class="woi-clear-btn" title="Remove all items from Work Order Items"{' disabled' if count_items == 0 else ''}>
        🗑️ Clear All
      </button>
    </div>
  </div>

  <div class="woi-table-wrapper">
    <table id="woi-items-table" dir="ltr">
      <colgroup>
        <col style="width: 4.5%;" />
        <col style="width: 9%;" />
        <col style="width: 34.5%;" />
        <col style="width: 6.5%;" />
        <col style="width: 12.5%;" />
        <col style="width: 10%;" />
        <col style="width: 8.5%;" />
        <col style="width: 10%;" />
        <col style="width: 4.5%;" />
      </colgroup>
      <thead class="woi-thead">
        <tr>
          <th class="woi-th woi-th-orange">#</th>
          <th class="woi-th woi-th-orange">Item</th>
          <th class="woi-th woi-th-blue">Description</th>
          <th class="woi-th woi-th-orange">Unit</th>
          <th class="woi-th woi-th-orange">Rate Type</th>
          <th class="woi-th woi-th-orange">Unit Rate</th>
          <th class="woi-th woi-th-orange">Quantity</th>
          <th class="woi-th woi-th-green">Total Amount</th>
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
      const rk = btn.getAttribute('data-rk');
      if (!rk) return;
      btn.disabled = true;
      dispatchCartPayload({{
        ts: Date.now(),
        action: 'remove_item',
        rk: rk,
        reset_draft: true,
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
    st.session_state["play_delete_cost_plus_beep"] = True


def _dismiss_delete_cost_plus_modal() -> None:
    """Cancel and close the Cost Plus deletion confirmation modal."""
    st.session_state["pending_delete_cost_plus_idx"] = None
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
    position="center",
    dismissible=True,
    on_dismiss=_dismiss_delete_cost_plus_modal,
)
def _show_delete_cost_plus_dialog() -> None:
    """Centered red confirmation dialog asking the user to confirm deleting a Cost Plus row."""
    del_idx = st.session_state.get("pending_delete_cost_plus_idx")
    if del_idx is None:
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
            st.session_state["_agr_commit_delete_cost_plus_idx"] = int(del_idx)
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["play_delete_cost_plus_beep"] = False
            st.rerun()
    with c_cancel:
        if st.button("إلغاء", key="cp_del_cancel_btn", **_BTN_STRETCH_KWARGS):
            st.session_state["pending_delete_cost_plus_idx"] = None
            st.session_state["play_delete_cost_plus_beep"] = False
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

    # Apply confirmed Cost Plus row deletion BEFORE instantiating any Cost Plus widgets
    _commit_del_cp_idx = st.session_state.pop("_agr_commit_delete_cost_plus_idx", None)
    if _commit_del_cp_idx is not None:
        _execute_delete_cost_plus_row(int(_commit_del_cp_idx))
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

    # ── 4. Smart Search & Resizable Interactive Table ──
    c_srch, c_flt, c_cart_info = st.columns([2.4, 1.6, 1.0], gap="small")

    with c_srch:
        st.text_input(
            "🔎 Search (Item, Description, Unit...) and create W.O",
            value="",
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

    st.markdown(
        """<style>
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

    cart: Dict[str, Dict[str, Any]] = st.session_state["agr_cart"]
    draft: Dict[str, Dict[str, Any]] = st.session_state["agr_draft"]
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
                Work Order Items: {len(cart)}
            </div>""",
            unsafe_allow_html=True,
        )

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
    )
    est_height = min(610, 120 + max(1, len(filtered_df)) * 42)
    render_html_iframe(table_html, height=est_height, scrolling=False)

    # ── 4b. Dedicated Target Table: Work Order Items (Directly Below Agreement Items Table) ──
    woi_html = _build_work_order_items_table_html(cart)
    woi_est_height = min(460, 130 + max(1, len(cart)) * 38)
    render_html_iframe(woi_html, height=woi_est_height, scrolling=False)

    # ── 4c. Compact Divider & Cost Plus Items Section ──
    COST_PLUS_UNIT_OPTIONS: List[str] = [
        "square meter",
        "cubic meter",
        "L. M",
        "NO",
        "Lot",
        "KG",
    ]

    st.markdown(
        """<style>
        div[data-testid="stTextInput"]:has(input[aria-label^="CP_DESC_"]) input {
            unicode-bidi: plaintext !important;
            direction: auto !important;
        }
        div[class*="st-key-delete_cost_plus_"] button {
            background: rgba(220, 53, 69, 0.22) !important;
            color: #fecaca !important;
            border: 1.5px solid rgba(239, 68, 68, 0.72) !important;
            font-weight: 900 !important;
            font-size: 0.92rem !important;
            border-radius: 7px !important;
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
        .st-key-cp_del_confirm_btn button {
            background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #86efac !important;
            font-weight: 900 !important;
            font-size: 1.02rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.30) !important;
        }
        .st-key-cp_del_confirm_btn button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-cp_del_cancel_btn button {
            background: rgba(15, 23, 42, 0.78) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255, 255, 255, 0.55) !important;
            font-weight: 800 !important;
            font-size: 1.02rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
        }
        .st-key-cp_del_cancel_btn button:hover {
            background: rgba(15, 23, 42, 0.96) !important;
            border-color: #ffffff !important;
        }
        .cp-compact-header-wrap {
            margin-top: -10px;
            margin-bottom: -6px;
        }
</style>
<div class="cp-compact-header-wrap">
<hr style="margin-top: 6px; margin-bottom: 10px; border: none; border-top: 1.5px solid rgba(251, 146, 60, 0.40);" />
<div dir="ltr" style="direction:ltr; text-align:left; font-size:1.05rem; font-weight:900; color:#fb923c; margin:2px 0 4px 0;">➕ Cost Plus Items</div>
</div>""",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        cp_top_c1, cp_top_c2 = st.columns([1.4, 2.2], vertical_alignment="bottom")
        with cp_top_c1:
            cost_plus_count = int(
                st.number_input(
                    "Cost Plus Items",
                    min_value=0,
                    max_value=50,
                    step=1,
                    key="agr_cost_plus_count",
                    help="Enter the number of Cost Plus items (0, 1, 2, 3...) to dynamically generate input rows below.",
                )
            )

        cp_items_live: List[Dict[str, Any]] = []
        cp_grand_total = 0.0

        if cost_plus_count > 0:
            st.markdown(
                """<div dir="ltr" style="margin:12px 0 8px 0; padding:7px 10px; border-radius:8px;
                    background:linear-gradient(135deg, rgba(234,88,12,0.28) 0%, rgba(2,132,199,0.24) 100%);
                    border:1px solid rgba(251,146,60,0.45); display:grid;
                    grid-template-columns: 0.42fr 2.85fr 1.22fr 0.96fr 1.15fr 1.05fr 0.48fr;
                    gap:8px; align-items:center; text-align:center; font-size:0.78rem; font-weight:900;">
                    <span style="color:#fb923c;">#</span>
                    <span style="color:#00f5ff; text-align:left; padding-left:4px;">Item Description</span>
                    <span style="color:#fb923c;">Unit</span>
                    <span style="color:#fb923c;">Quantity</span>
                    <span style="color:#fb923c;">Unit Cost / Rate</span>
                    <span style="color:#4ade80;">Total (EGP)</span>
                    <span style="color:#fca5a5;">✕</span>
                </div>""",
                unsafe_allow_html=True,
            )

            for cp_i in range(1, cost_plus_count + 1):
                r_c1, r_c2, r_c3, r_c4, r_c5, r_c6, r_c7 = st.columns(
                    [0.42, 2.85, 1.22, 0.96, 1.15, 1.05, 0.48],
                    gap="small",
                    vertical_alignment="center",
                )
                with r_c1:
                    st.markdown(
                        f"""<div style="text-align:center; font-weight:900; color:#fbbf24; font-size:0.88rem; padding-top:4px;">
                            {cp_i}
                        </div>""",
                        unsafe_allow_html=True,
                    )
                with r_c2:
                    cp_desc = st.text_input(
                        f"CP_DESC_{cp_i}",
                        key=f"agr_cp_desc_{cp_i}",
                        label_visibility="collapsed",
                        placeholder=f"Cost Plus Item #{cp_i} description (Arabic / English)...",
                    )
                with r_c3:
                    cp_unit = st.selectbox(
                        f"CP_UNIT_{cp_i}",
                        options=COST_PLUS_UNIT_OPTIONS,
                        key=f"cost_plus_unit_{cp_i}",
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
                        f"""<div dir="ltr" style="text-align:center; padding:7px 6px; border-radius:7px;
                            background:rgba(16,185,129,0.14); border:1px solid rgba(52,211,153,0.45);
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

        st.session_state["agr_cost_plus_items"] = cp_items_live

        with cp_top_c2:
            st.markdown(
                f"""<div dir="ltr" style="direction:ltr; padding:8px 12px; border-radius:8px;
                    background:rgba(16,185,129,0.14); border:1.5px solid rgba(52,211,153,0.55);
                    color:#a7f3d0; font-weight:800; font-size:0.85rem; text-align:center;">
                    Cost Plus Total ({cost_plus_count} item{'s' if cost_plus_count != 1 else ''}): {cp_grand_total:,.2f} EGP
                </div>""",
                unsafe_allow_html=True,
            )

    # Trigger audio beep once & open centered red confirmation modal when a row delete is pending
    if st.session_state.get("pending_delete_cost_plus_idx") is not None:
        if st.session_state.get("play_delete_cost_plus_beep", False):
            st.session_state["play_delete_cost_plus_beep"] = False
            play_warning_sound(force=True)
        _show_delete_cost_plus_dialog()

    # ── 5. Work Order Generation Form (with AI Translation & Proofreading Assistant) ──
    history = load_wo_history()
    suggested_wo_no = suggest_next_wo_number(history)

    if "_agr_pending_wo_number" in st.session_state:
        st.session_state["agr_wo_number_input"] = str(st.session_state.pop("_agr_pending_wo_number") or suggested_wo_no)
    elif "agr_wo_number_input" not in st.session_state:
        st.session_state["agr_wo_number_input"] = suggested_wo_no
    if "agr_wo_project_site_input" not in st.session_state:
        st.session_state["agr_wo_project_site_input"] = ""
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
        """<div dir="ltr" style="direction:ltr; text-align:left; font-size:1.05rem; font-weight:900; color:#fbbf24; margin:14px 0 6px 0;">
            📝 Work Order Generation Form
        </div>""",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        f_r1_c1, f_r1_c2, f_r1_c3 = st.columns([1.2, 1.0, 1.4])
        with f_r1_c1:
            wo_number = st.text_input(
                "🔢 Work Order No. (W.O No.):",
                key="agr_wo_number_input",
            )
        with f_r1_c2:
            issue_date = st.date_input(
                "📅 Issue Date:",
                value=datetime.date.today(),
                key="agr_wo_issue_date_input",
            )
        with f_r1_c3:
            project_site = st.text_input(
                "🏗️ Project / Site:",
                placeholder="Enter project or site name...",
                key="agr_wo_project_site_input",
            )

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
            placeholder="Write scope of work in Arabic (for engineering English translation) or English (for proofreading & refinement)... e.g., أعمال مباني طوب أسمنتي وطرطشة وبؤج وأوتار وبياض محارة...",
            key="agr_wo_work_desc",
        )
        _bind_work_desc_auto_bidi(work_description)

        ai_btn_c1, ai_btn_c2 = st.columns(2)
        with ai_btn_c1:
            btn_translate_en = st.button(
                "🌐 Translate to English",
                key="agr_wo_ai_translate_btn",
                help="Translate Arabic work description into 3 professional civil/masonry/plastering English proposals.",
                **_BTN_STRETCH_KWARGS,
            )
        with ai_btn_c2:
            btn_correct_refine = st.button(
                "✨ Correct & Refine",
                key="agr_wo_ai_refine_btn",
                help="Proofread & refine English work description into 3 engineering proposals (Concise, Standard, Detailed).",
                **_BTN_STRETCH_KWARGS,
            )

        if btn_translate_en or btn_correct_refine:
            ai_mode = "translate" if btn_translate_en else "refine"
            st.session_state["agr_wo_ai_applied_notice"] = ""
            st.session_state["agr_wo_ai_error"] = ""
            spinner_msg = (
                "🌐 Translating Arabic scope into 3 engineering English proposals..."
                if ai_mode == "translate"
                else "✨ Proofreading & refining English scope into 3 engineering proposals..."
            )
            with st.spinner(spinner_msg):
                proposals_res, err_res = call_wo_ai_assistant(
                    text=work_description,
                    mode=ai_mode,
                    model_name=st.session_state.get("agr_wo_gemini_model", GEMINI_WO_MODELS[0]),
                )
            if proposals_res:
                st.session_state["agr_wo_ai_proposals"] = proposals_res
                st.session_state["agr_wo_ai_mode"] = ai_mode
            if err_res:
                st.session_state["agr_wo_ai_error"] = err_res

        if st.session_state.get("agr_wo_ai_error"):
            st.warning(f"⚠️ {st.session_state['agr_wo_ai_error']}")

        if st.session_state.get("agr_wo_ai_applied_notice"):
            st.success(st.session_state["agr_wo_ai_applied_notice"])

        ai_proposals = st.session_state.get("agr_wo_ai_proposals") or []
        if ai_proposals:
            p_mode = st.session_state.get("agr_wo_ai_mode", "")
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
                    key="agr_wo_ai_clear_btn",
                    on_click=_clear_wo_ai_proposals,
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
                            key=f"agr_wo_ai_use_btn_{p_idx}",
                            on_click=_apply_wo_ai_proposal,
                            args=(p_text,),
                            **_BTN_STRETCH_KWARGS,
                        )
                    st.code(p_text, language=None, wrap_lines=True)

        submitted_wo = st.button(
            "Generate & Review Work Order",
            type="primary",
            key="agr_wo_generate_submit_btn",
            **_BTN_STRETCH_KWARGS,
        )

    auto_expand_output = bool(st.session_state.pop("agr_wo_just_generated", False))
    wo_success_msg = st.session_state.pop("agr_wo_success_msg", "")
    if wo_success_msg:
        st.success(wo_success_msg)

    if submitted_wo:
        selected_list = [
            v for v in st.session_state["agr_cart"].values()
            if round(clean_float(v.get("qty", 0.0)), 2) > 0.0
        ]
        wo_no_clean = str(wo_number or "").strip()
        existing_wo_nos = {
            str(h.get("wo_number", "")).strip().lower()
            for h in history
            if isinstance(h, dict) and str(h.get("wo_number", "")).strip()
        }
        if not selected_list:
            st.error("⚠️ Please add at least one item to 'Work Order Items' (select a rate type, enter a Quantity > 0, and click ✓ in the إضافة column) before generating the Work Order.")
        elif not wo_no_clean:
            st.error("⚠️ Please enter a valid Work Order No. (W.O No.).")
        elif wo_no_clean.lower() in existing_wo_nos:
            st.error(f"⚠️ Work Order No. '{wo_no_clean}' already exists in the W.O History Log. Please use a unique W.O No.")
        else:
            summary_rows = []
            grand_total = 0.0
            for it in selected_list:
                q_v = round(clean_float(it["qty"]), 2)
                p_v = round(clean_float(it["Unit_Price"]), 2)
                t_v = round(q_v * p_v, 2)
                grand_total += t_v
                summary_rows.append({
                    "Item_Code": it["Item_Code"],
                    "Description": it["Description"],
                    "Unit": it["Unit"],
                    "Rate_Type": clean_cell_str(it.get("selected_price_col", "")) or "—",
                    "W.O Qty": q_v,
                    "Unit_Price": p_v,
                    "Total_Price": t_v,
                })

            wo_meta = {
                "wo_number": wo_no_clean,
                "issue_date": str(issue_date),
                "project_site": str(project_site or "").strip(),
                "contractor": str(contractor_name or "").strip(),
                "duration": str(exec_duration or "").strip(),
                "work_description": str(work_description or "").strip(),
                "notes": "",
                "items_count": len(summary_rows),
                "grand_total": round(grand_total, 2),
                "created_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "items": summary_rows,
            }

            history.append(wo_meta)
            save_wo_history(history)
            st.session_state["agr_last_wo"] = wo_meta

            _clear_wo_ai_proposals()
            st.session_state["_agr_pending_wo_number"] = suggest_next_wo_number(history)
            st.session_state["agr_wo_just_generated"] = True
            st.session_state["agr_wo_success_msg"] = f"✅ Work Order '{wo_meta['wo_number']}' generated and saved to W.O History Log!"
            st.rerun()

    # ── 6. Output & Export Section ──
    last_wo = st.session_state.get("agr_last_wo")
    with st.expander(
        "📦 Work Order Output & Export",
        expanded=auto_expand_output,
    ):
        if not last_wo or not last_wo.get("items"):
            st.info("ℹ️ No Work Order generated in this session yet — select items and click 'Generate & Review Work Order'.")
        else:
            out_df = pd.DataFrame(last_wo["items"])
            m_c1, m_c2, m_c3 = st.columns(3)
            with m_c1:
                st.metric("🔢 Work Order No.", last_wo["wo_number"])
            with m_c2:
                st.metric("📦 Selected Items", f"{len(out_df)} item(s)")
            with m_c3:
                st.metric("💰 Grand Total (EGP)", f"{float(last_wo['grand_total']):,.2f}")

            if str(last_wo.get("work_description") or "").strip():
                _wd_raw = str(last_wo.get("work_description", ""))
                _wd_dir = _detect_text_dir(_wd_raw)
                _wd_align = "right" if _wd_dir == "rtl" else "left"
                st.markdown(
                    f"""<div dir="{_wd_dir}" style="direction:{_wd_dir}; text-align:{_wd_align}; unicode-bidi:plaintext; padding:8px 12px; margin:6px 0 10px 0;
                        border-radius:8px; background:rgba(30,58,138,0.22); border:1px solid rgba(59,130,246,0.45);
                        color:#e2e8f0; font-size:0.9rem;">
                        <div dir="ltr" style="direction:ltr; text-align:left; margin-bottom:4px;"><strong>📋 Work Description / Scope of Work:</strong></div>
                        {html.escape(_wd_raw).replace(chr(10), "<br/>")}
                    </div>""",
                    unsafe_allow_html=True,
                )

            st.dataframe(
                out_df,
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

            xlsx_bytes = export_wo_to_excel(last_wo, out_df)
            safe_fname = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(last_wo["wo_number"]))
            st.download_button(
                label="📥 Download Work Order (.xlsx)",
                data=xlsx_bytes,
                file_name=f"{safe_fname}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key=f"agr_dl_xlsx_{safe_fname}",
                **_BTN_STRETCH_KWARGS,
            )

    # ── 7. Secondary Collapsed Expander: Work Order History & Cumulative Quantities ──
    hist_exp_kwargs: Dict[str, Any] = {"expanded": False}
    if _EXPANDER_SUPPORTS_ON_CHANGE:
        hist_exp_kwargs["key"] = "agr_hist_exp"
        hist_exp_kwargs["on_change"] = "rerun"
    with st.expander(
        f"📚 Work Order History Log & Cumulative Quantities ({len(history)})",
        **hist_exp_kwargs,
    ):
        if _EXPANDER_SUPPORTS_ON_CHANGE and not st.session_state.get("agr_hist_exp", False):
            st.caption("💡 Click to expand the Work Order History Log and cumulative consumed quantities.")
        elif not history:
            st.info("ℹ️ No previous Work Orders recorded in `data/wo_history.json`.")
        else:
            hist_summary = []
            cum_map: Dict[tuple, Dict[str, Any]] = {}
            for h_rec in reversed(history):
                hist_summary.append({
                    "W.O No.": h_rec.get("wo_number", ""),
                    "Issue Date": h_rec.get("issue_date", ""),
                    "Project / Site": h_rec.get("project_site", ""),
                    "Contractor": h_rec.get("contractor", ""),
                    "Items Count": h_rec.get("items_count", len(h_rec.get("items", []))),
                    "Grand Total (EGP)": round(clean_float(h_rec.get("grand_total", 0.0)), 2),
                })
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

            st.markdown("**📋 Issued Work Orders:**")
            st.dataframe(pd.DataFrame(hist_summary), hide_index=True, **_DF_STRETCH_KWARGS)

            if cum_map:
                st.markdown("**📊 Cumulative Consumed Quantities per Item:**")
                st.dataframe(pd.DataFrame(list(cum_map.values())), hide_index=True, **_DF_STRETCH_KWARGS)


# Backward-compatible alias
render_m15_agreement_wo_section = render_agreement_wo_section
