"""
Isolated Draggable Traditional Keypad Calculator for Petromaint Agreement & Work Orders {CSA}
=============================================================================================
- Standalone, draggable floating window with a distinct Green Panel Frame (`#22C55E` / `#16A34A`)
  using the exact same pointer-drag architecture as `Work Order List`.
- Traditional tactile keypad (0-9, ., +, −, ×, ÷, √, C, ⌫, =) with a single digital display.
- Zero-lag pure client-side execution (NO `eval`, NO `Function`, zero Streamlit reruns on clicks).
- Resets open state (`calc_state["open"]`) and drag position cleanly on close (`✕` / `Escape`).
- Zero auto-transfer to Agreement Items or Cost Plus.
"""

from __future__ import annotations

import ast
import math
import operator
import time
from typing import Any, Dict, Tuple

import streamlit as st

from utils.iframe_helper import render_html_iframe

_CALC_STATE_KEY = "calc_state"

_ARABIC_DIGIT_TRANS = str.maketrans(
    {
        "٠": "0",
        "١": "1",
        "٢": "2",
        "٣": "3",
        "٤": "4",
        "٥": "5",
        "٦": "6",
        "٧": "7",
        "٨": "8",
        "٩": "9",
        "۰": "0",
        "۱": "1",
        "۲": "2",
        "۳": "3",
        "۴": "4",
        "۵": "5",
        "۶": "6",
        "۷": "7",
        "۸": "8",
        "۹": "9",
        "٫": ".",
        "×": "*",
        "÷": "/",
        "−": "-",
        "–": "-",
        "—": "-",
    }
)

_BIN_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}

_UNARY_OPS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}


def _eval_ast_node(node: ast.AST) -> float:
    """Strictly evaluate basic arithmetic AST nodes without calling eval()."""
    if isinstance(node, ast.Expression):
        return _eval_ast_node(node.body)
    if isinstance(node, ast.Constant):
        if isinstance(node.value, bool) or not isinstance(node.value, (int, float)):
            raise ValueError("Invalid numeric constant.")
        val = float(node.value)
        if not math.isfinite(val):
            raise ValueError("Numeric overflow.")
        return val
    if isinstance(node, ast.UnaryOp):
        op_fn = _UNARY_OPS.get(type(node.op))
        if op_fn is None:
            raise ValueError("Unsupported unary operator.")
        return float(op_fn(_eval_ast_node(node.operand)))
    if isinstance(node, ast.BinOp):
        op_fn = _BIN_OPS.get(type(node.op))
        if op_fn is None:
            raise ValueError("Unsupported binary operator.")
        left = _eval_ast_node(node.left)
        right = _eval_ast_node(node.right)
        if isinstance(node.op, ast.Div) and right == 0.0:
            raise ZeroDivisionError("لا يمكن القسمة على صفر.")
        res = float(op_fn(left, right))
        if not math.isfinite(res):
            raise ValueError("Numeric overflow.")
        return res
    raise ValueError("Unsupported expression.")


def safe_evaluate_expression(raw_expr: str) -> Tuple[bool, str, str]:
    """Safe Python-side basic arithmetic helper (no eval) kept for automated verification."""
    cleaned = str(raw_expr or "").strip()
    if not cleaned:
        return False, "", "أدخل عملية حسابية."
    normalized = cleaned.translate(_ARABIC_DIGIT_TRANS).replace(",", "").replace("،", "")
    try:
        tree = ast.parse(normalized, mode="eval")
        val = _eval_ast_node(tree)
    except ZeroDivisionError as exc:
        return False, "", str(exc)
    except Exception:
        return False, "", "عملية حسابية غير صالحة."
    if abs(val) < 1e-12:
        val = 0.0
    if float(val).is_integer():
        raw_str = f"{int(round(val))}"
        disp_str = f"{int(round(val)):,}"
    else:
        rounded = round(val, 6)
        raw_str = f"{rounded:.6f}".rstrip("0").rstrip(".")
        parts = raw_str.split(".")
        int_part = f"{int(parts[0]):,}"
        disp_str = f"{int_part}.{parts[1]}" if len(parts) == 2 else int_part
    return True, disp_str, raw_str


def _ensure_calc_state() -> Dict[str, Any]:
    """Initialize isolated `calc_state` container in st.session_state."""
    state = st.session_state.get(_CALC_STATE_KEY)
    if not isinstance(state, dict):
        state = {"open": False}
        st.session_state[_CALC_STATE_KEY] = state
    else:
        state.setdefault("open", False)
    return state


def is_mini_calc_open() -> bool:
    """Return True if the isolated Quick Calculator floating panel is queued to open."""
    state = st.session_state.get(_CALC_STATE_KEY)
    return bool(isinstance(state, dict) and state.get("open", False))


def open_mini_calc_modal() -> None:
    """Queue opening the isolated draggable Green-Framed Quick Calculator panel."""
    state = _ensure_calc_state()
    state["open"] = True


def close_mini_calc_modal() -> None:
    """Reset the isolated Quick Calculator open flag cleanly."""
    state = _ensure_calc_state()
    state["open"] = False


def consume_mini_calc_open() -> bool:
    """Pop `calc_state['open']` so the floating panel mounts once and resets cleanly."""
    state = _ensure_calc_state()
    should_open = bool(state.get("open", False))
    state["open"] = False
    return should_open


def render_mini_calc_floating_panel() -> None:
    """
    Inject a standalone, zero-lag, pointer-draggable Traditional Keypad Calculator directly
    into `window.parent.document.body` with a Green Panel Frame (`#22C55E` / `#16A34A`),
    matching the exact drag & viewport-clamping mechanism of `Work Order List`.
    Closing via `✕` or `Escape` removes the panel and resets its drag position cleanly.
    """
    nonce_ns = time.time_ns()
    render_html_iframe(
        f"""<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><!-- mini-calc-float:{nonce_ns} --><script>
        (function() {{
          try {{
            var pWin = window.parent || window;
            var pDoc = (pWin && pWin.document) ? pWin.document : document;

            // Remove any existing calculator panel first
            var oldEl = pDoc.getElementById('agr-mini-calc-panel');
            if (oldEl) oldEl.remove();

            // Inject scoped stylesheet once in parent document
            if (!pDoc.getElementById('agr-mini-calc-styles')) {{
              var stEl = pDoc.createElement('style');
              stEl.id = 'agr-mini-calc-styles';
              stEl.textContent = `
                #agr-mini-calc-panel * {{
                  box-sizing: border-box;
                  user-select: none;
                  -webkit-user-select: none;
                }}
                #agr-mini-calc-panel {{
                  position: fixed;
                  z-index: 999995;
                  width: 344px;
                  max-width: calc(100vw - 24px);
                  background: linear-gradient(160deg, #0f172a 0%, #1e293b 100%);
                  color: #f8fafc;
                  border: 2.5px solid #22C55E;
                  border-radius: 15px;
                  box-shadow: 0 22px 56px rgba(0, 0, 0, 0.65), 0 0 0 2px rgba(34, 197, 94, 0.24);
                  overflow: hidden;
                  font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;
                  direction: ltr;
                }}
                #agr-mini-calc-hdr {{
                  display: flex;
                  align-items: center;
                  justify-content: space-between;
                  gap: 10px;
                  padding: 10px 14px;
                  background: linear-gradient(135deg, #064e3b 0%, #0f172a 100%);
                  border-bottom: 2px solid #16A34A;
                  cursor: grab;
                }}
                #agr-mini-calc-hdr-title {{
                  font-size: 14.5px;
                  font-weight: 900;
                  color: #dcfce7;
                  display: flex;
                  align-items: center;
                  gap: 7px;
                  pointer-events: none;
                }}
                #agr-mini-calc-close-x {{
                  background: rgba(220, 38, 38, 0.28);
                  border: 1.5px solid #f87171;
                  color: #fee2e2;
                  border-radius: 7px;
                  width: 30px;
                  height: 30px;
                  font-size: 15px;
                  font-weight: 900;
                  cursor: pointer;
                  line-height: 1;
                  display: flex;
                  align-items: center;
                  justify-content: center;
                }}
                #agr-mini-calc-close-x:hover {{
                  background: #dc2626;
                  border-color: #fca5a5;
                  color: #ffffff;
                }}
                .agr-mc-body {{
                  padding: 12px;
                }}
                .agr-mc-sub {{
                  font-size: 11.5px;
                  color: #bbf7d0;
                  font-weight: 700;
                  text-align: center;
                  margin-bottom: 8px;
                }}
                .agr-mc-display {{
                  background: #020617;
                  border: 1.5px solid #16A34A;
                  border-radius: 11px;
                  padding: 10px 12px 9px 12px;
                  margin-bottom: 11px;
                  direction: ltr;
                  text-align: right;
                  box-shadow: inset 0 3px 10px rgba(0, 0, 0, 0.65);
                }}
                .agr-mc-display-top {{
                  display: flex;
                  align-items: center;
                  justify-content: space-between;
                  gap: 8px;
                  min-height: 19px;
                  margin-bottom: 4px;
                }}
                .agr-mc-copy-btn {{
                  border: 1px solid rgba(74, 222, 128, 0.50);
                  background: rgba(6, 78, 59, 0.55);
                  color: #dcfce7;
                  font-size: 11px;
                  font-weight: 700;
                  border-radius: 6px;
                  padding: 2px 8px;
                  cursor: pointer;
                }}
                .agr-mc-copy-btn:hover {{
                  background: #16A34A;
                  color: #ffffff;
                }}
                .agr-mc-expr {{
                  flex: 1 1 auto;
                  font-size: 12.5px;
                  font-weight: 700;
                  color: #94a3b8;
                  font-family: Consolas, "Courier New", monospace;
                  overflow: hidden;
                  text-overflow: ellipsis;
                  white-space: nowrap;
                }}
                .agr-mc-val {{
                  font-size: 28px;
                  font-weight: 900;
                  color: #4ade80;
                  font-family: Consolas, "Courier New", monospace;
                  line-height: 1.18;
                  overflow: hidden;
                  text-overflow: ellipsis;
                  white-space: nowrap;
                }}
                .agr-mc-val.is-error {{
                  color: #fbbf24;
                  font-size: 17px;
                }}
                .agr-mc-grid {{
                  display: grid;
                  grid-template-columns: repeat(4, 1fr);
                  gap: 8px;
                  direction: ltr;
                }}
                .agr-mc-key {{
                  height: 48px;
                  border-radius: 10px;
                  border: 1.5px solid rgba(148, 163, 184, 0.35);
                  background: linear-gradient(145deg, #1e293b 0%, #0f172a 100%);
                  color: #f8fafc;
                  font-size: 19px;
                  font-weight: 800;
                  cursor: pointer;
                  display: flex;
                  align-items: center;
                  justify-content: center;
                  box-shadow: 0 3px 8px rgba(0, 0, 0, 0.30);
                  transition: transform 0.08s ease, filter 0.12s ease, border-color 0.12s ease;
                }}
                .agr-mc-key:hover {{
                  filter: brightness(1.16);
                  border-color: #22C55E;
                }}
                .agr-mc-key:active {{
                  transform: scale(0.96);
                }}
                .agr-mc-key.op {{
                  background: linear-gradient(145deg, rgba(180, 83, 9, 0.88) 0%, rgba(146, 64, 14, 0.92) 100%);
                  border-color: rgba(251, 191, 36, 0.70);
                  color: #fef3c7;
                  font-size: 21px;
                }}
                .agr-mc-key.fn {{
                  background: linear-gradient(145deg, rgba(30, 64, 175, 0.85) 0%, rgba(30, 58, 138, 0.92) 100%);
                  border-color: rgba(96, 165, 250, 0.72);
                  color: #eff6ff;
                }}
                .agr-mc-key.clr {{
                  background: linear-gradient(145deg, rgba(185, 28, 28, 0.88) 0%, rgba(127, 29, 29, 0.94) 100%);
                  border-color: rgba(248, 113, 113, 0.78);
                  color: #fee2e2;
                }}
                .agr-mc-key.eq {{
                  background: linear-gradient(145deg, #16A34A 0%, #15803D 100%);
                  border-color: #86efac;
                  color: #ffffff;
                  font-size: 22px;
                }}
                .agr-mc-key.span-2 {{
                  grid-column: span 2;
                }}
              `;
              (pDoc.head || pDoc.documentElement).appendChild(stEl);
            }}

            var vw = pWin.innerWidth || 1280;
            var vh = pWin.innerHeight || 800;
            var panelW = Math.min(344, Math.max(290, vw - 24));
            var initLeft = Math.round((vw - panelW) / 2);
            var initTop = Math.round(Math.max(72, (vh - 440) / 2));
            initLeft = Math.min(Math.max(12, initLeft), Math.max(12, vw - panelW - 12));
            initTop = Math.min(Math.max(12, initTop), Math.max(12, vh - 90));

            var panel = pDoc.createElement('div');
            panel.id = 'agr-mini-calc-panel';
            panel.style.left = initLeft + 'px';
            panel.style.top = initTop + 'px';
            panel.style.width = panelW + 'px';

            panel.innerHTML = `
              <div id="agr-mini-calc-hdr" title="اضغط واسحب بالماوس لتحريك الآلة الحاسبة">
                <div id="agr-mini-calc-hdr-title">⋮⋮ 🧮 Quick Calculator</div>
                <button type="button" id="agr-mini-calc-close-x" title="إغلاق الآلة الحاسبة">✕</button>
              </div>
              <div class="agr-mc-body">
                <div class="agr-mc-sub" dir="auto">✋ اسحب الشريط العلوي لتحريك الحاسبة • قراءة ونسخ فقط</div>
                <div class="agr-mc-display">
                  <div class="agr-mc-display-top">
                    <button type="button" class="agr-mc-copy-btn" id="agr-mc-copy-btn" title="نسخ النتيجة">📋 Copy</button>
                    <div class="agr-mc-expr" id="agr-mc-expr">&nbsp;</div>
                  </div>
                  <div class="agr-mc-val" id="agr-mc-val">0</div>
                </div>
                <div class="agr-mc-grid" id="agr-mc-grid">
                  <button type="button" class="agr-mc-key clr" data-action="clear" title="Clear (C)">C</button>
                  <button type="button" class="agr-mc-key fn" data-action="back" title="Backspace">⌫</button>
                  <button type="button" class="agr-mc-key fn" data-action="sqrt" title="Square Root (√)">√</button>
                  <button type="button" class="agr-mc-key op" data-op="/" title="Divide (÷)">÷</button>

                  <button type="button" class="agr-mc-key" data-digit="7">7</button>
                  <button type="button" class="agr-mc-key" data-digit="8">8</button>
                  <button type="button" class="agr-mc-key" data-digit="9">9</button>
                  <button type="button" class="agr-mc-key op" data-op="*" title="Multiply (×)">×</button>

                  <button type="button" class="agr-mc-key" data-digit="4">4</button>
                  <button type="button" class="agr-mc-key" data-digit="5">5</button>
                  <button type="button" class="agr-mc-key" data-digit="6">6</button>
                  <button type="button" class="agr-mc-key op" data-op="-" title="Subtract (−)">−</button>

                  <button type="button" class="agr-mc-key" data-digit="1">1</button>
                  <button type="button" class="agr-mc-key" data-digit="2">2</button>
                  <button type="button" class="agr-mc-key" data-digit="3">3</button>
                  <button type="button" class="agr-mc-key op" data-op="+" title="Add (+)">+</button>

                  <button type="button" class="agr-mc-key span-2" data-digit="0">0</button>
                  <button type="button" class="agr-mc-key" data-action="dot">.</button>
                  <button type="button" class="agr-mc-key eq" data-action="eq" title="Equals (= / Enter)">=</button>
                </div>
              </div>
            `;

            pDoc.body.appendChild(panel);

            // Reset calculator state on every fresh open
            pWin.__agrMiniCalcState = {{
              current: "0",
              previous: null,
              operator: null,
              overwrite: false,
              error: "",
              exprText: ""
            }};

            // Inject parent-realm controller once (drag + keypad logic + Escape/X close)
            if (!pDoc.getElementById('agr-mini-calc-controller-fn')) {{
              var sc = pDoc.createElement('script');
              sc.id = 'agr-mini-calc-controller-fn';
              sc.textContent = `
              (function() {{
                if (window.__agrMiniCalcControllerReady) return;
                window.__agrMiniCalcControllerReady = true;

                var OP_SYMBOLS = {{ "+": "+", "-": "−", "*": "×", "/": "÷" }};
                var drag = null;

                function getState() {{
                  if (!window.__agrMiniCalcState) {{
                    window.__agrMiniCalcState = {{
                      current: "0",
                      previous: null,
                      operator: null,
                      overwrite: false,
                      error: "",
                      exprText: ""
                    }};
                  }}
                  return window.__agrMiniCalcState;
                }}

                function formatNumber(rawStr) {{
                  if (rawStr === "" || rawStr === "-") return rawStr || "0";
                  var num = Number(rawStr);
                  if (!Number.isFinite(num)) return "Error";
                  if (rawStr.indexOf(".") !== -1) {{
                    var parts = rawStr.split(".");
                    return Number(parts[0]).toLocaleString("en-US") + "." + parts[1];
                  }}
                  return num.toLocaleString("en-US");
                }}

                function cleanNumericResult(val) {{
                  if (!Number.isFinite(val)) return null;
                  if (Math.abs(val) < 1e-12) val = 0;
                  return String(Math.round(val * 1e9) / 1e9);
                }}

                function computeBinary(a, b, op) {{
                  if (op === "+") return a + b;
                  if (op === "-") return a - b;
                  if (op === "*") return a * b;
                  if (op === "/") {{
                    if (b === 0) return {{ error: "Cannot divide by 0" }};
                    return a / b;
                  }}
                  return b;
                }}

                function renderCalc() {{
                  var exprEl = document.getElementById("agr-mc-expr");
                  var valEl = document.getElementById("agr-mc-val");
                  if (!exprEl || !valEl) return;
                  var st = getState();
                  exprEl.textContent = st.exprText || "\\u00A0";
                  if (st.error) {{
                    valEl.textContent = st.error;
                    valEl.classList.add("is-error");
                  }} else {{
                    valEl.textContent = formatNumber(st.current);
                    valEl.classList.remove("is-error");
                  }}
                }}

                function resetCalc() {{
                  window.__agrMiniCalcState = {{
                    current: "0",
                    previous: null,
                    operator: null,
                    overwrite: false,
                    error: "",
                    exprText: ""
                  }};
                  renderCalc();
                }}

                function closeCalcPanel() {{
                  var pnl = document.getElementById("agr-mini-calc-panel");
                  if (pnl) pnl.remove();
                  drag = null;
                  window.__agrMiniCalcPos = null;
                  window.__agrMiniCalcState = null;
                }}

                function inputDigit(d) {{
                  var st = getState();
                  if (st.error) {{ resetCalc(); st = getState(); }}
                  if (st.overwrite || st.current === "0") {{
                    st.current = d;
                    st.overwrite = false;
                  }} else if (st.current.replace("-", "").replace(".", "").length < 15) {{
                    st.current += d;
                  }}
                  renderCalc();
                }}

                function inputDot() {{
                  var st = getState();
                  if (st.error) {{ resetCalc(); st = getState(); }}
                  if (st.overwrite) {{
                    st.current = "0.";
                    st.overwrite = false;
                  }} else if (st.current.indexOf(".") === -1) {{
                    st.current += ".";
                  }}
                  renderCalc();
                }}

                function inputBackspace() {{
                  var st = getState();
                  if (st.error) {{ resetCalc(); return; }}
                  if (st.overwrite) return;
                  if (st.current.length <= 1 || (st.current.length === 2 && st.current[0] === "-")) {{
                    st.current = "0";
                  }} else {{
                    st.current = st.current.slice(0, -1);
                  }}
                  renderCalc();
                }}

                function inputOperator(nextOp) {{
                  var st = getState();
                  if (st.error) {{ resetCalc(); st = getState(); }}
                  var curNum = Number(st.current);
                  if (!Number.isFinite(curNum)) return;
                  if (st.previous !== null && st.operator && !st.overwrite) {{
                    var res = computeBinary(st.previous, curNum, st.operator);
                    if (typeof res === "object" && res.error) {{
                      st.error = res.error;
                      st.previous = null;
                      st.operator = null;
                      renderCalc();
                      return;
                    }}
                    var clean = cleanNumericResult(res);
                    if (clean === null) {{
                      st.error = "Overflow";
                      renderCalc();
                      return;
                    }}
                    st.current = clean;
                    st.previous = Number(clean);
                  }} else {{
                    st.previous = curNum;
                  }}
                  st.operator = nextOp;
                  st.overwrite = true;
                  st.exprText = formatNumber(String(st.previous)) + " " + OP_SYMBOLS[nextOp];
                  renderCalc();
                }}

                function inputEquals() {{
                  var st = getState();
                  if (st.error) {{ resetCalc(); return; }}
                  if (st.previous === null || !st.operator) return;
                  var curNum = Number(st.current);
                  var res = computeBinary(st.previous, curNum, st.operator);
                  if (typeof res === "object" && res.error) {{
                    st.error = res.error;
                    st.previous = null;
                    st.operator = null;
                    renderCalc();
                    return;
                  }}
                  var clean = cleanNumericResult(res);
                  if (clean === null) {{
                    st.error = "Overflow";
                    renderCalc();
                    return;
                  }}
                  st.exprText = formatNumber(String(st.previous)) + " " + OP_SYMBOLS[st.operator] + " " + formatNumber(st.current) + " =";
                  st.current = clean;
                  st.previous = null;
                  st.operator = null;
                  st.overwrite = true;
                  renderCalc();
                }}

                function inputSqrt() {{
                  var st = getState();
                  if (st.error) {{ resetCalc(); st = getState(); }}
                  var curNum = Number(st.current);
                  if (!Number.isFinite(curNum)) return;
                  if (curNum < 0) {{
                    st.error = "Invalid √ input";
                    renderCalc();
                    return;
                  }}
                  var clean = cleanNumericResult(Math.sqrt(curNum));
                  if (clean === null) {{
                    st.error = "Overflow";
                    renderCalc();
                    return;
                  }}
                  st.exprText = "√(" + formatNumber(st.current) + ") =";
                  st.current = clean;
                  st.overwrite = true;
                  renderCalc();
                }}

                // Pointer Drag (exact parity with Work Order List)
                window.addEventListener("mousedown", function(ev) {{
                  if (ev.button !== 0) return;
                  var hdr = ev.target && ev.target.closest ? ev.target.closest("#agr-mini-calc-hdr") : null;
                  if (!hdr) return;
                  if (ev.target.closest("button")) return;
                  var pnl = document.getElementById("agr-mini-calc-panel");
                  if (!pnl) return;
                  var r = pnl.getBoundingClientRect();
                  drag = {{ pnl: pnl, hdr: hdr, sx: ev.clientX, sy: ev.clientY, ol: r.left, ot: r.top, w: r.width }};
                  hdr.style.cursor = "grabbing";
                  ev.preventDefault();
                }}, true);

                window.addEventListener("mousemove", function(ev) {{
                  if (!drag) return;
                  var vw = window.innerWidth || 1280;
                  var vh = window.innerHeight || 800;
                  var nl = drag.ol + (ev.clientX - drag.sx);
                  var nt = drag.ot + (ev.clientY - drag.sy);
                  nl = Math.min(Math.max(8, nl), Math.max(8, vw - drag.w - 8));
                  nt = Math.min(Math.max(8, nt), Math.max(8, vh - 60));
                  drag.pnl.style.left = Math.round(nl) + "px";
                  drag.pnl.style.top = Math.round(nt) + "px";
                  ev.preventDefault();
                }}, true);

                window.addEventListener("mouseup", function() {{
                  if (!drag) return;
                  drag.hdr.style.cursor = "grab";
                  var r = drag.pnl.getBoundingClientRect();
                  window.__agrMiniCalcPos = {{ left: Math.round(r.left), top: Math.round(r.top) }};
                  drag = null;
                }}, true);

                // Keypad & Close clicks
                window.addEventListener("click", function(ev) {{
                  var pnl = document.getElementById("agr-mini-calc-panel");
                  if (!pnl || !pnl.contains(ev.target)) return;
                  if (ev.target.closest("#agr-mini-calc-close-x")) {{
                    closeCalcPanel();
                    return;
                  }}
                  if (ev.target.closest("#agr-mc-copy-btn")) {{
                    var st = getState();
                    if (st.error) return;
                    var copyBtn = document.getElementById("agr-mc-copy-btn");
                    try {{
                      if (navigator.clipboard && navigator.clipboard.writeText) {{
                        navigator.clipboard.writeText(st.current);
                      }}
                      if (copyBtn) {{
                        copyBtn.textContent = "✅ Copied";
                        setTimeout(function() {{
                          var cb = document.getElementById("agr-mc-copy-btn");
                          if (cb) cb.textContent = "📋 Copy";
                        }}, 1200);
                      }}
                    }} catch (e) {{}}
                    return;
                  }}
                  var btn = ev.target.closest("#agr-mc-grid button");
                  if (!btn) return;
                  if (btn.dataset.digit) {{
                    inputDigit(btn.dataset.digit);
                  }} else if (btn.dataset.op) {{
                    inputOperator(btn.dataset.op);
                  }} else if (btn.dataset.action === "dot") {{
                    inputDot();
                  }} else if (btn.dataset.action === "clear") {{
                    resetCalc();
                  }} else if (btn.dataset.action === "back") {{
                    inputBackspace();
                  }} else if (btn.dataset.action === "sqrt") {{
                    inputSqrt();
                  }} else if (btn.dataset.action === "eq") {{
                    inputEquals();
                  }}
                }}, true);

                // Keyboard support when calculator is open (only when not typing in an app input/textarea)
                window.addEventListener("keydown", function(ev) {{
                  var pnl = document.getElementById("agr-mini-calc-panel");
                  if (!pnl) return;
                  var tag = (ev.target && ev.target.tagName) ? ev.target.tagName.toUpperCase() : "";
                  if (ev.key === "Escape") {{
                    closeCalcPanel();
                    return;
                  }}
                  if (tag === "INPUT" || tag === "TEXTAREA" || (ev.target && ev.target.isContentEditable)) {{
                    return;
                  }}
                  if (ev.key >= "0" && ev.key <= "9") {{
                    inputDigit(ev.key);
                  }} else if (ev.key === ".") {{
                    inputDot();
                  }} else if (ev.key === "+" || ev.key === "-" || ev.key === "*" || ev.key === "/") {{
                    inputOperator(ev.key);
                  }} else if (ev.key === "Enter" || ev.key === "=") {{
                    ev.preventDefault();
                    inputEquals();
                  }} else if (ev.key === "Backspace") {{
                    inputBackspace();
                  }} else if (ev.key === "c" || ev.key === "C") {{
                    resetCalc();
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
