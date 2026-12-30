"""
Side Floating Toolbar & Safe Exit Screen for Petromaint Agreement & Work Orders {CSA}
======================================================================================
- Modular, lightweight floating vertical rail spanning top-to-bottom (`flexbox` with
  `justify-content: space-between`), large crisp icons, compact labels, and hover tooltips.
- Ordered top-to-bottom (6 approved controls):
  1. Work Order List    (native draggable Amber/Orange WO List panel; Edit Mode lock)
  2. New Work Order     (native Create New Work Order flow)
  3. Work Order Manager (native Work Orders Manager focus)
  4. Filter             (native Work Orders Filter & Sort focus)
  5. Calculator         (centered high-contrast isolated Quick Calculator dialog with × close)
  6. Exit               (separated by visual divider; Dirty-State Guard -> Safe to Close Tab)
- Isolated `ui_exited` session state and local-only `IS_LOCAL_DEV` server stop control.
"""

from __future__ import annotations

import importlib
import inspect
import os
from typing import Any, Dict

import streamlit as st

import modules.agreement_wo as _agr_mod
import utils.mini_calc as _calc_mod

_REQUIRED_AGR_ATTRS = (
    "get_wo_workflow_state",
    "trigger_create_new_wo_action",
    "trigger_exit_blocked_rule03_action",
    "trigger_focus_wo_filter_action",
    "trigger_focus_wo_manager_action",
    "trigger_open_wo_list_preview_action",
)
_REQUIRED_CALC_ATTRS = (
    "close_mini_calc_modal",
    "consume_mini_calc_open",
    "open_mini_calc_modal",
    "render_mini_calc_floating_panel",
)


def _get_agr_mod():
    """Return `modules.agreement_wo`, auto-reloading if Streamlit Cloud kept a stale cached submodule."""
    global _agr_mod
    if any(not hasattr(_agr_mod, name) for name in _REQUIRED_AGR_ATTRS):
        _agr_mod = importlib.reload(_agr_mod)
    return _agr_mod


def _get_calc_mod():
    """Return `utils.mini_calc`, auto-reloading if Streamlit Cloud kept a stale cached submodule."""
    global _calc_mod
    if any(not hasattr(_calc_mod, name) for name in _REQUIRED_CALC_ATTRS):
        _calc_mod = importlib.reload(_calc_mod)
    return _calc_mod

UI_EXITED_KEY = "ui_exited"
_LOCAL_STOP_CONFIRM_KEY = "_sft_local_stop_confirm"

_BTN_STRETCH_KWARGS: Dict[str, Any] = (
    {"width": "stretch"}
    if "width" in inspect.signature(st.button).parameters
    else {"use_container_width": True}
)


def _inject_side_floating_toolbar_styles() -> None:
    """Inject CSS for the full-height Side Floating Toolbar, large icons, disabled state, and high-contrast modals."""
    st.markdown(
        """
        <style>
        @media (min-width: 960px) {
            .block-container {
                padding-right: 112px !important;
            }
        }
        .st-key-agr_side_floating_toolbar {
            position: fixed !important;
            right: 10px !important;
            top: 68px !important;
            bottom: 66px !important;
            height: calc(100vh - 134px) !important;
            max-height: calc(100vh - 134px) !important;
            transform: none !important;
            z-index: 999800 !important;
            width: 88px !important;
            display: flex !important;
            flex-direction: column !important;
            justify-content: space-between !important;
            align-items: stretch !important;
            overflow-y: auto !important;
            overflow-x: hidden !important;
            background: linear-gradient(165deg, rgba(15, 23, 42, 0.97) 0%, rgba(30, 41, 59, 0.95) 100%) !important;
            border: 1.5px solid rgba(251, 146, 60, 0.52) !important;
            border-radius: 15px !important;
            padding: 10px 6px !important;
            margin: 0 !important;
            gap: 0.28rem !important;
            box-shadow: 0 14px 36px rgba(0, 0, 0, 0.56), inset 0 1px 0 rgba(251, 191, 36, 0.20) !important;
            backdrop-filter: blur(10px) !important;
            direction: ltr !important;
        }
        .st-key-agr_side_floating_toolbar > [data-testid="stVerticalBlock"],
        .st-key-agr_side_floating_toolbar > div[data-testid="stVerticalBlockBorderWrapper"] > div > [data-testid="stVerticalBlock"] {
            display: flex !important;
            flex-direction: column !important;
            justify-content: space-between !important;
            align-items: stretch !important;
            flex: 1 1 auto !important;
            height: 100% !important;
            min-height: 100% !important;
            gap: 0.28rem !important;
        }
        .st-key-agr_side_floating_toolbar [data-testid="stElementContainer"] {
            flex: 0 0 auto !important;
            width: 100% !important;
            margin: 0 !important;
        }
        .st-key-sft_exit_group {
            display: flex !important;
            flex-direction: column !important;
            gap: 0.34rem !important;
            margin: 0 !important;
            padding: 0 !important;
            width: 100% !important;
        }
        .st-key-agr_side_floating_toolbar::-webkit-scrollbar {
            width: 4px;
        }
        .st-key-agr_side_floating_toolbar::-webkit-scrollbar-thumb {
            background: rgba(148, 163, 184, 0.40);
            border-radius: 999px;
        }
        .sft-rail-hdr {
            text-align: center;
            font-size: 0.62rem;
            font-weight: 900;
            letter-spacing: 0.06em;
            text-transform: uppercase;
            color: #fbbf24;
            padding: 0 0 4px 0;
            border-bottom: 1px solid rgba(148, 163, 184, 0.24);
            margin-bottom: 0;
            user-select: none;
        }
        .st-key-agr_side_floating_toolbar button {
            min-height: 52px !important;
            height: auto !important;
            padding: 0.30rem 0.22rem !important;
            border-radius: 11px !important;
            background: linear-gradient(145deg, rgba(30, 41, 59, 0.96) 0%, rgba(15, 23, 42, 0.96) 100%) !important;
            color: #f8fafc !important;
            border: 1px solid rgba(148, 163, 184, 0.45) !important;
            display: flex !important;
            flex-direction: column !important;
            align-items: center !important;
            justify-content: center !important;
            gap: 3px !important;
            line-height: 1.12 !important;
            white-space: nowrap !important;
            direction: ltr !important;
            unicode-bidi: plaintext !important;
            transition: transform 0.12s ease, border-color 0.15s ease, box-shadow 0.15s ease, filter 0.15s ease !important;
        }
        .st-key-agr_side_floating_toolbar button > div {
            display: flex !important;
            flex-direction: column !important;
            align-items: center !important;
            justify-content: center !important;
            gap: 3px !important;
        }
        .st-key-agr_side_floating_toolbar button [data-testid="stIconEmoji"] {
            font-size: 1.44rem !important;
            line-height: 1.05 !important;
            margin: 0 !important;
        }
        .st-key-agr_side_floating_toolbar button p {
            font-size: 0.65rem !important;
            font-weight: 800 !important;
            color: #e2e8f0 !important;
            white-space: nowrap !important;
            margin: 0 !important;
            letter-spacing: 0.01em !important;
        }
        .st-key-agr_side_floating_toolbar button:hover:not(:disabled) {
            border-color: rgba(251, 146, 60, 0.92) !important;
            filter: brightness(1.14) !important;
            transform: translateX(-2px) !important;
            box-shadow: 0 5px 14px rgba(251, 146, 60, 0.28) !important;
        }
        .st-key-agr_side_floating_toolbar button:disabled,
        .st-key-agr_side_floating_toolbar button[disabled] {
            background: rgba(51, 65, 85, 0.45) !important;
            color: #94a3b8 !important;
            border: 1px solid rgba(100, 116, 139, 0.35) !important;
            opacity: 0.54 !important;
            cursor: not-allowed !important;
            box-shadow: none !important;
            transform: none !important;
            filter: grayscale(0.65) !important;
        }
        @media (max-height: 620px) {
            .st-key-agr_side_floating_toolbar {
                padding: 6px 5px !important;
                gap: 0.16rem !important;
            }
            .st-key-agr_side_floating_toolbar button {
                min-height: 40px !important;
                padding: 0.20rem 0.18rem !important;
            }
            .st-key-agr_side_floating_toolbar button [data-testid="stIconEmoji"] {
                font-size: 1.20rem !important;
            }
            .st-key-agr_side_floating_toolbar button p {
                font-size: 0.60rem !important;
            }
        }
        .sft-divider {
            height: 1px;
            width: 100%;
            background: linear-gradient(90deg, transparent 0%, rgba(248, 113, 113, 0.72) 50%, transparent 100%);
            margin: 2px 0;
        }
        .st-key-sft_btn_exit button {
            background: linear-gradient(145deg, rgba(153, 27, 27, 0.90) 0%, rgba(127, 29, 29, 0.94) 100%) !important;
            border: 1px solid rgba(248, 113, 113, 0.78) !important;
            color: #fee2e2 !important;
        }
        .st-key-sft_btn_exit button p {
            color: #fee2e2 !important;
        }
        .st-key-sft_btn_exit button:hover:not(:disabled) {
            background: linear-gradient(145deg, #dc2626 0%, #b91c1c 100%) !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
            box-shadow: 0 5px 15px rgba(220, 38, 38, 0.45) !important;
        }
        /* High-Contrast Centered Modals (Quick Calculator) */
        div[data-testid="stDialog"] div[role="dialog"]:has(.sft-centered-modal-marker) {
            background: linear-gradient(155deg, #0f172a 0%, #1e293b 100%) !important;
            border: 2px solid #fbbf24 !important;
            border-radius: 16px !important;
            box-shadow: 0 24px 64px rgba(0, 0, 0, 0.72), 0 0 0 2px rgba(251, 191, 36, 0.22) !important;
            color: #f8fafc !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.sft-centered-modal-marker) [data-testid="stDialogHeader"],
        div[data-testid="stDialog"] div[role="dialog"]:has(.sft-centered-modal-marker) h1,
        div[data-testid="stDialog"] div[role="dialog"]:has(.sft-centered-modal-marker) h2,
        div[data-testid="stDialog"] div[role="dialog"]:has(.sft-centered-modal-marker) h3 {
            color: #fbbf24 !important;
            font-weight: 900 !important;
        }
        .st-key-mini_calc_close_x button {
            min-height: 34px !important;
            height: 34px !important;
            padding: 0 8px !important;
            border-radius: 9px !important;
            background: rgba(220, 38, 38, 0.24) !important;
            border: 1.5px solid #f87171 !important;
            color: #fecaca !important;
            font-weight: 900 !important;
            font-size: 0.96rem !important;
        }
        .st-key-mini_calc_close_x button:hover {
            background: #dc2626 !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_side_floating_toolbar(is_local_dev: bool = False) -> None:
    """
    Render the modular full-height Side Floating Toolbar in the approved 6-button vertical order:
      1. Work Order List
      2. New Work Order
      3. Work Order Manager
      4. Filter
      5. Calculator
      6. Exit (separated by visual divider)
    Never modifies already-instantiated widget keys (avoids StreamlitAPIException).
    """
    _ = is_local_dev
    _inject_side_floating_toolbar_styles()

    agr = _get_agr_mod()
    calc = _get_calc_mod()

    wf = agr.get_wo_workflow_state()
    is_creating = bool(wf["is_creating_wo"])
    is_editing = bool(wf["is_editing_wo"])
    lock_msg = str(wf["lock_rule03_msg"])

    with st.container(key="agr_side_floating_toolbar"):
        st.markdown('<div class="sft-rail-hdr">Tools</div>', unsafe_allow_html=True)

        # 1. 📑 Work Order List (native draggable Preview the created work orders window; respects Edit Mode lock)
        wo_list_help = (
            "مقفل مؤقتاً أثناء وضع تعديل أمر الشغل (Edit Mode) — أنهِ التعديل أولاً"
            if bool(wf["wo_list_disabled"])
            else "View Work Order List — عرض نافذة أوامر الشغل المنشأة الأصلية"
        )
        if st.button(
            "WO List",
            icon="📑",
            key="sft_btn_wo_list",
            disabled=bool(wf["wo_list_disabled"]),
            help=wo_list_help,
            **_BTN_STRETCH_KWARGS,
        ):
            agr.trigger_open_wo_list_preview_action()

        # 2. ➕ New Work Order
        new_wo_help = (
            "التعديل نشط حالياً في Work Orders Manager — أنهِ التعديل أولاً"
            if is_editing
            else (
                "يوجد أمر شغل مفتوح حالياً — قم بإنشائه أو إلغائه أولاً لفتح أمر شغل جديد"
                if is_creating
                else "New Work Order — إنشاء أمر شغل جديد وتفعيل الفحص الإرشادي للشهر والسنة"
            )
        )
        if st.button(
            "New WO",
            icon="➕",
            key="sft_btn_new_wo",
            disabled=bool(wf["new_wo_disabled"]),
            help=new_wo_help,
            **_BTN_STRETCH_KWARGS,
        ):
            agr.trigger_create_new_wo_action()

        # 3. 📂 Work Order Manager
        wo_mgr_help = (
            lock_msg
            if bool(wf["wo_mgr_disabled"])
            else "Work Order Manager — الانتقال إلى أعلى إدارة أوامر الشغل مع الإبقاء على Selected Work Order Detail"
        )
        if st.button(
            "WO Mgr",
            icon="📂",
            key="sft_btn_wo_mgr",
            disabled=bool(wf["wo_mgr_disabled"]),
            help=wo_mgr_help,
            **_BTN_STRETCH_KWARGS,
        ):
            agr.trigger_focus_wo_manager_action()

        # 4. 🔍 Filter
        if is_creating or is_editing:
            filter_help = lock_msg
        elif bool(wf["has_active_mgr_wo_open"]):
            filter_help = "أغلق أو أنهِ تعديل أمر الشغل المفتوح في Work Orders Manager أولاً لفتح الفرز والتصفية"
        else:
            filter_help = "Filter — الانتقال وتفعيل Work Orders Filter & Sort دون تصفير الفلاتر النشطة"
        if st.button(
            "Filter",
            icon="🔍",
            key="sft_btn_filter",
            disabled=bool(wf["filter_disabled"]),
            help=filter_help,
            **_BTN_STRETCH_KWARGS,
        ):
            agr.trigger_focus_wo_filter_action()

        # 5. 🧮 Calculator (standalone centered high-contrast modal, isolated in mini_calc.py)
        if st.button(
            "Calc",
            icon="🧮",
            key="sft_btn_calc",
            help="Calculator — فتح الآلة الحاسبة السريعة المعزولة (بدون eval وبدون ترحيل تلقائي)",
            **_BTN_STRETCH_KWARGS,
        ):
            calc.open_mini_calc_modal()
            st.rerun()

        # Visual divider + 6. 🚪 Exit grouped cleanly at the bottom base of the rail
        with st.container(key="sft_exit_group"):
            st.markdown('<div class="sft-divider"></div>', unsafe_allow_html=True)

            exit_help = (
                "أغلق أو احفظ أمر الشغل النشط قبل المغادرة"
                if (is_creating or is_editing)
                else "Safe Exit — إقفال الجلسة بأمان (Safe to Close Tab) دون مسح أي بيانات"
            )
            if st.button(
                "Exit",
                icon="🚪",
                key="sft_btn_exit",
                help=exit_help,
                **_BTN_STRETCH_KWARGS,
            ):
                if is_creating or is_editing:
                    agr.trigger_exit_blocked_rule03_action()
                else:
                    calc.close_mini_calc_modal()
                    st.session_state[UI_EXITED_KEY] = True
                    st.session_state[_LOCAL_STOP_CONFIRM_KEY] = False
                    st.rerun()

    # Render standalone draggable Green-Framed Quick Calculator floating panel (exact drag parity with WO List)
    if calc.consume_mini_calc_open():
        calc.render_mini_calc_floating_panel()


def render_safe_exit_screen(is_local_dev: bool = False) -> None:
    """
    Render the Safe Exit screen (`Safe to Close Tab`) without clearing any Work Orders,
    Projects Name, AFE, Agreement Items, or Cost Plus data, and without stopping the server
    for end users. Developer-only local server shutdown is strictly gated behind `is_local_dev`.
    """
    st.markdown(
        """
        <style>
        .sft-exit-card {
            max-width: 620px;
            margin: 4.5rem auto 1.5rem auto;
            padding: 32px 28px;
            border-radius: 18px;
            background: linear-gradient(145deg, rgba(15, 23, 42, 0.96) 0%, rgba(6, 78, 59, 0.42) 100%);
            border: 2px solid #34d399;
            box-shadow: 0 20px 52px rgba(0, 0, 0, 0.55), inset 0 1px 0 rgba(167, 243, 208, 0.22);
            text-align: center;
        }
        .sft-exit-badge {
            display: inline-block;
            padding: 4px 14px;
            border-radius: 999px;
            background: rgba(16, 185, 129, 0.20);
            border: 1px solid rgba(52, 211, 153, 0.65);
            color: #6ee7b7;
            font-size: 0.82rem;
            font-weight: 800;
            margin-bottom: 12px;
        }
        .sft-exit-title {
            margin: 0 0 10px 0;
            font-size: 1.7rem;
            font-weight: 900;
            color: #f8fafc;
        }
        .sft-exit-sub {
            margin: 0;
            font-size: 0.96rem;
            font-weight: 600;
            color: #cbd5e1;
            line-height: 1.75;
        }
        .st-key-sft_reopen_session_btn button {
            background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #86efac !important;
            font-weight: 900 !important;
            font-size: 1.05rem !important;
            border-radius: 11px !important;
            min-height: 46px !important;
            box-shadow: 0 8px 22px rgba(16, 185, 129, 0.36) !important;
        }
        .st-key-sft_reopen_session_btn button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
        }
        </style>
        <div class="sft-exit-card" dir="auto">
            <div class="sft-exit-badge">✅ Safe to Close Tab</div>
            <h2 class="sft-exit-title">تم إقفال الجلسة بأمان</h2>
            <p class="sft-exit-sub">
                يمكنك الآن إغلاق تبويب المتصفح بأمان، أو إعادة فتح الجلسة في أي وقت.<br/>
                جميع بيانات <strong>Work Orders</strong> و<strong>Projects Name</strong> و<strong>AFE</strong>
                و<strong>Agreement Items</strong> و<strong>Cost Plus</strong> محفوظة بالكامل دون أي مسح.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, mid_col, _ = st.columns([1.4, 2.0, 1.4])
    with mid_col:
        if st.button(
            "🔄 Reopen Session",
            key="sft_reopen_session_btn",
            help="إعادة فتح الجلسة والعودة إلى التطبيق مع الحفاظ على جميع البيانات",
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state[UI_EXITED_KEY] = False
            st.session_state[_LOCAL_STOP_CONFIRM_KEY] = False
            st.rerun()

        if is_local_dev:
            st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)
            with st.expander("🛠️ Local Developer Control (IS_LOCAL_DEV Only)", expanded=False):
                st.caption("مرئي للمطور المحلي فقط — لا يظهر إطلاقاً للمستخدمين الخارجيين.")
                if not st.session_state.get(_LOCAL_STOP_CONFIRM_KEY, False):
                    if st.button(
                        "⏹️ Stop Local Streamlit Server",
                        key="sft_local_stop_ask_btn",
                        **_BTN_STRETCH_KWARGS,
                    ):
                        st.session_state[_LOCAL_STOP_CONFIRM_KEY] = True
                        st.rerun()
                else:
                    st.warning("هل تريد إيقاف خادم Streamlit المحلي فعلياً؟")
                    c_yes, c_no = st.columns(2, gap="small")
                    with c_yes:
                        if st.button(
                            "تأكيد الإيقاف",
                            key="sft_local_stop_confirm_btn",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            os._exit(0)
                    with c_no:
                        if st.button(
                            "إلغاء",
                            key="sft_local_stop_cancel_btn",
                            **_BTN_STRETCH_KWARGS,
                        ):
                            st.session_state[_LOCAL_STOP_CONFIRM_KEY] = False
                            st.rerun()
