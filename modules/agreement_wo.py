"""
modules/agreement_wo.py
Agreement & Work Order (W.O) — Masonry & Plastering Works
==========================================================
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
    get_excel_sheet_info,
    is_uploaded_file_synced,
    load_upload_meta,
    load_wo_history,
    read_excel_sheet_exact,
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
    """Process incoming JSON cart updates dispatched from the resizable Agreement table iframe."""
    raw = str(st.session_state.get("agr_cart_sync_payload", "") or "").strip()
    if not raw:
        return
    try:
        payload = json.loads(raw)
        if isinstance(payload, dict) and payload.get("action") == "clear_all_selection":
            st.session_state["agr_cart"] = {}
            st.session_state["agr_cart_ver"] = int(st.session_state.get("agr_cart_ver", 0)) + 1
            return
        updates = payload.get("updates") if isinstance(payload, dict) else None
        if isinstance(updates, dict):
            cart: Dict[str, Dict[str, Any]] = dict(st.session_state.get("agr_cart", {}))
            lookup: Dict[str, Dict[str, Any]] = st.session_state.get("agr_row_lookup", {})
            for rk, info in updates.items():
                if not isinstance(info, dict):
                    continue
                sel_price_col = str(info.get("selected_price_col") or "").strip()
                qty_val = round(clean_float(info.get("qty", 0.0), 0.0), 2)
                if sel_price_col:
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
    full_df: Optional[pd.DataFrame] = None,
) -> str:
    """
    Build an LTR, non-sortable HTML table inside iframe with:
    - BOQ-style orange & blue headers
    - Mouse-drag column width resizing (⟷) persisted in localStorage
    - Mouse-drag row height resizing (↕) persisted in localStorage
    - Dedicated mutually-exclusive 'Select' column right next to each price column
    - 'Req. Quantity' displayed ONLY in the W.O table ("حصر وتكلفة البنود الخاصة بالمقايسة")
    - 'Estimated cost' column with live calculation and bidirectional sync
    """
    # Table 1 (Agreement Items Table): displays Excel columns + Select + Estimated cost (NO Req. Quantity)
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

    # Table 2 (Active W.O Table: حصر وتكلفة البنود الخاصة بالمقايسة):
    # Includes Req. Quantity for user entry, NO Select columns, and displays ONLY the selected price column value (others show "—")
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

    # ── Build Active Work Order (W.O) Selected Items Table rows from full_df ──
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
    col_storage_key = f"agr_col_widths_v4_{sheet_sig}_{agr_n_cols}"
    row_storage_key = f"agr_row_heights_v2_{sheet_sig}"
    wo_col_storage_key = f"wo_col_widths_v3_{sheet_sig}_{wo_n_cols}"
    wo_row_storage_key = f"wo_row_heights_v1_{sheet_sig}"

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

  <!-- ══ Active Work Order (W.O) Selected Items Table ══ -->
  <div id="wo-section-container" dir="ltr">
    <div class="agr-top-banner">
      <div class="agr-top-flex">
        <div class="agr-title-group">
          <span class="agr-main-title wo-ar-title" dir="rtl">📋 حصر وتكلفة البنود الخاصة بالمقايسة</span>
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

  // ── Shared Resizable Table Controller (used by both Agreement & W.O tables) ──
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
      applySavedRowHeights: function() {{
        initRowHeights(false);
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

  // ── Live Estimated cost calculation + Bidirectional Agreement <-> W.O Table Sync ──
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

      // Remove Select checkbox columns (Table 2 never shows Select columns)
      woTr.querySelectorAll('td.cell-sel-ml').forEach(td => td.remove());

      // Inject the Req. Quantity cell at WO_QTY_COL_IDX
      if (!woTr.querySelector('.agr-qty-input') && WO_QTY_COL_IDX >= 0) {{
        const qtyTd = createWoQtyTd(rk, qtyValStr);
        if (WO_QTY_COL_IDX < woTr.children.length) {{
          woTr.insertBefore(qtyTd, woTr.children[WO_QTY_COL_IDX]);
        }} else {{
          woTr.appendChild(qtyTd);
        }}
      }}

      // Append the red "X" delete button cell as the last column
      if (!woTr.querySelector('.wo-del-btn')) {{
        woTr.appendChild(createWoDeleteTd(rk));
      }}

      // Normalize amber price-group dividers to match server-rendered Table 2 cells
      const divSet = new Set(WO_DIVIDER_INDICES);
      Array.from(woTr.children).forEach((td, idx) => {{
        td.classList.toggle('price-group-divider-r', divSet.has(idx));
      }});

      // Insert in ascending Excel sheet order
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
      if (!st || (Date.now() - st.ts) > 6000) return;

      if (agrWrapper && typeof st.agrTop === 'number') {{
        agrWrapper.scrollTop = st.agrTop;
      }}
      if (woWrapper && typeof st.woTop === 'number') {{
        woWrapper.scrollTop = st.woTop;
      }}
      if (Array.isArray(st.tops)) {{
        st.tops.forEach(item => {{
          try {{
            if (item && item.el && item.el.isConnected) {{
              item.el.scrollTop = item.top;
            }}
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
      if (exp && Date.now() >= exp) {{
        el.remove();
      }}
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

      // Schedule DOM removal in the PARENT window realm so it survives iframe reload on Streamlit rerun
      try {{
        const parentCleanup = new pWin.Function("var el=document.getElementById('agr-item-added-ok-toast');if(el)el.remove();");
        pWin.__agrAddToastRemoveTimer = pWin.setTimeout(parentCleanup, 1300);
      }} catch (e) {{}}
    }} catch (e) {{}}
  }}

  // ── Table 1 (Agreement Items Table) Delegated Events ──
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

  // ── Table 2 (Active W.O Table: حصر وتكلفة البنود الخاصة بالمقايسة) Delegated Events ──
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

  // ── Instant Live Search (scoped strictly to Agreement Items Table #agr-tbody) ──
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
# Uploaded File Review Dialog
# ═════════════════════════════════════════════════════════════════════════════

def _render_uploaded_file_review_body(
    excel_path: str,
    upload_meta: Optional[Dict[str, Any]],
    active_sheet_hint: str = "",
) -> None:
    """Render full read-only review of the uploaded Agreement Excel file."""
    if not excel_path or not os.path.exists(excel_path):
        st.warning("⚠️ No uploaded Agreement Excel file found to review.")
        return

    meta = upload_meta if isinstance(upload_meta, dict) else {}
    fname = str(meta.get("filename") or os.path.basename(excel_path) or "agreement.xlsx")
    uploaded_at = str(meta.get("uploaded_at") or "")
    try:
        kb_size = os.path.getsize(excel_path) / 1024.0
        size_txt = f"{kb_size:.1f} KB"
    except Exception:
        size_txt = "—"

    sheets_info, wb_active_sheet = get_excel_sheet_info(excel_path)
    sheet_names = [s[0] for s in sheets_info] if sheets_info else []
    sheet_labels = {s[0]: s[1] for s in sheets_info}

    default_sheet = active_sheet_hint or str(meta.get("sheet_name") or "") or wb_active_sheet
    if sheet_names and default_sheet not in sheet_names:
        default_sheet = sheet_names[0]

    chosen_sheet = default_sheet
    if len(sheet_names) > 1:
        chosen_sheet = st.selectbox(
            "📑 Excel Sheet:",
            options=sheet_names,
            index=sheet_names.index(default_sheet) if default_sheet in sheet_names else 0,
            format_func=lambda s: sheet_labels.get(s, s),
            key="agr_review_sheet_select",
        )

    try:
        raw_df, used_sheet = read_excel_sheet_exact(excel_path, sheet_name=chosen_sheet or None)
    except Exception as exc:
        st.error(f"⚠️ Could not read uploaded Excel file: {exc}")
        return

    st.markdown(
        f"""<div dir="ltr" style="direction:ltr; display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; gap:8px;
            padding:10px 14px; border-radius:9px; margin-bottom:10px;
            background:linear-gradient(135deg, rgba(15,23,42,0.95) 0%, rgba(30,41,59,0.92) 100%);
            border:1.5px solid rgba(56,189,248,0.55); color:#e2e8f0; font-size:0.86rem; font-weight:700;">
            <span>📄 <strong style="color:#ffffff;">{html.escape(fname)}</strong>
                &nbsp;•&nbsp; Sheet: <strong style="color:#38bdf8;">{html.escape(used_sheet or chosen_sheet or '—')}</strong>
                &nbsp;•&nbsp; Size: <strong style="color:#cbd5e1;">{html.escape(size_txt)}</strong>
            </span>
            <span>
                Rows: <strong style="color:#34d399;">{len(raw_df)}</strong>
                &nbsp;•&nbsp; Columns: <strong style="color:#fbbf24;">{len(raw_df.columns)}</strong>
                {f' &nbsp;•&nbsp; <span style="color:#94a3b8;">{html.escape(uploaded_at)}</span>' if uploaded_at else ''}
            </span>
        </div>""",
        unsafe_allow_html=True,
    )

    if raw_df.empty:
        st.info("ℹ️ The selected sheet has no data rows.")
    else:
        review_q = st.text_input(
            "🔎 Search inside uploaded file:",
            value="",
            placeholder="Type code, description, unit, or price to filter preview...",
            key="agr_review_search_input",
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
        st.caption(f"Showing **{len(disp_df)}** of **{len(raw_df)}** row(s) — exact uploaded Excel content (read-only).")
        st.dataframe(disp_df, height=420, **_DF_STRETCH_KWARGS)

    try:
        with open(excel_path, "rb") as f_xlsx:
            xlsx_raw_bytes = f_xlsx.read()
        st.download_button(
            label=f"📥 Download Original Excel ({fname})",
            data=xlsx_raw_bytes,
            file_name=fname if fname.lower().endswith(".xlsx") else f"{fname}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="agr_review_download_orig_btn",
            **_BTN_STRETCH_KWARGS,
        )
    except Exception:
        pass


if hasattr(st, "dialog"):
    @st.dialog("📄 Uploaded file review", width="large")
    def _open_uploaded_file_review_dialog(
        excel_path: str,
        upload_meta: Optional[Dict[str, Any]],
        active_sheet_hint: str = "",
    ) -> None:
        _render_uploaded_file_review_body(excel_path, upload_meta, active_sheet_hint)
else:
    def _open_uploaded_file_review_dialog(
        excel_path: str,
        upload_meta: Optional[Dict[str, Any]],
        active_sheet_hint: str = "",
    ) -> None:
        with st.expander("📄 Uploaded file review", expanded=True):
            _render_uploaded_file_review_body(excel_path, upload_meta, active_sheet_hint)


# ═════════════════════════════════════════════════════════════════════════════
# Main UI Renderer
# ═════════════════════════════════════════════════════════════════════════════

def render_agreement_wo_section() -> None:
    """
    Render the standalone 'Agreement & W.O (Masonry & Plastering Works)' interface.
    """
    # ── Session state initialization (strictly standalone keys) ──
    if "agr_excel_path" not in st.session_state:
        st.session_state["agr_excel_path"] = DEFAULT_EXCEL_PATH
    if "agr_sheet_name" not in st.session_state:
        st.session_state["agr_sheet_name"] = ""
    if "agr_cart" not in st.session_state:
        st.session_state["agr_cart"] = {}
    if "agr_cart_ver" not in st.session_state:
        st.session_state["agr_cart_ver"] = 0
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

    # ── 3. Direct Excel Upload Control + Uploaded File Review Button ──
    st.markdown(
        """<style>
        .st-key-agr_uploaded_file_review_btn button {
            background: linear-gradient(135deg, #0369a1 0%, #0284c7 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(56, 189, 248, 0.78) !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
            min-height: 54px !important;
            box-shadow: 0 4px 14px rgba(2, 132, 199, 0.32) !important;
            transition: transform 0.12s ease, box-shadow 0.15s ease, filter 0.15s ease !important;
        }
        .st-key-agr_uploaded_file_review_btn button:hover:not(:disabled) {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 18px rgba(56, 189, 248, 0.45) !important;
        }
        .st-key-agr_uploaded_file_review_btn button:disabled {
            opacity: 0.48 !important;
            cursor: not-allowed !important;
        }
        </style>""",
        unsafe_allow_html=True,
    )
    _up_col_kwargs: Dict[str, Any] = {"gap": "small"}
    if _COLS_SUPPORTS_VALIGN:
        _up_col_kwargs["vertical_alignment"] = "bottom"
    c_up_ctrl, c_up_review = st.columns([4.3, 1.3], **_up_col_kwargs)
    with c_up_ctrl:
        uploaded_xlsx = st.file_uploader(
            "📤 Upload Agreement Excel File (.xlsx):",
            type=["xlsx"],
            key="agr_file_uploader",
        )
    _has_review_synced, _review_meta_now, _ = is_uploaded_file_synced(
        st.session_state["agr_excel_path"]
    )
    _can_review_uploaded = bool(
        _has_review_synced
        and st.session_state.get("agr_excel_path")
        and os.path.exists(st.session_state["agr_excel_path"])
    )
    with c_up_review:
        _review_clicked = st.button(
            "📄 Uploaded file review",
            key="agr_uploaded_file_review_btn",
            disabled=not _can_review_uploaded,
            help=(
                "Review the uploaded Agreement Excel file content & sheets"
                if _can_review_uploaded
                else "Upload a valid Agreement Excel file (.xlsx) first to review it"
            ),
            **_BTN_STRETCH_KWARGS,
        )
    if _review_clicked and _can_review_uploaded:
        _open_uploaded_file_review_dialog(
            excel_path=st.session_state["agr_excel_path"],
            upload_meta=_review_meta_now,
            active_sheet_hint=str(st.session_state.get("agr_sheet_name") or ""),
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
        full_df=full_df,
    )
    est_height_agr = min(610, 120 + max(1, len(filtered_df)) * 42)
    est_height_wo = min(560, 150 + max(1, len(cart)) * 44)
    est_height = est_height_agr + est_height_wo + 28
    render_html_iframe(table_html, height=est_height, scrolling=False)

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
            st.error("⚠️ Please select at least one item and enter a 'Req. Quantity' greater than zero before generating the Work Order.")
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
