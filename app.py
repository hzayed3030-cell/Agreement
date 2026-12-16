"""
Petromaint Agreement and Work Orders {CSA}
==========================================
Standalone Streamlit Application
Run with:
    streamlit run app.py
"""

from __future__ import annotations

import inspect
import os
import sys
from typing import Any, Dict

# Ensure project root is always first in sys.path regardless of working directory
APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

import streamlit as st

st.set_page_config(
    page_title="Petromaint Agreement and Work Orders {CSA}",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

from modules.agreement_wo import render_agreement_wo_section
from utils.github_sync import (
    GitResult,
    check_remote_updates,
    get_repo_info,
    pull_from_github,
    push_to_github,
)
from utils.sound_alert import play_github_update_beep

_BTN_STRETCH_KWARGS: Dict[str, Any] = (
    {"width": "stretch"}
    if "width" in inspect.signature(st.button).parameters
    else {"use_container_width": True}
)
_LINK_STRETCH_KWARGS: Dict[str, Any] = (
    {"width": "stretch"}
    if "width" in inspect.signature(st.link_button).parameters
    else {"use_container_width": True}
)


def _inject_global_styles() -> None:
    """Apply clean dark-mode dashboard styling matching the Agreement & W.O interface."""
    st.markdown(
        """
        <style>
        html, body, [class*="css"] {
            font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;
        }
        .block-container {
            padding-top: 4.25rem;
            padding-bottom: 2rem;
            max-width: 1500px;
        }
        /* Keep Streamlit Native Header, Developer Toolbar & Rerun / Always Rerun Controls Visible & Elevated */
        header[data-testid="stHeader"] {
            visibility: visible !important;
            opacity: 1 !important;
            z-index: 999999 !important;
            background: rgba(15, 23, 42, 0.92) !important;
            backdrop-filter: blur(8px) !important;
            border-bottom: 1px solid rgba(148, 163, 184, 0.22) !important;
            overflow: visible !important;
        }
        [data-testid="stToolbar"],
        [data-testid="stStatusWidget"] {
            visibility: visible !important;
            opacity: 1 !important;
            z-index: 1000000 !important;
            overflow: visible !important;
        }
        [data-testid="stStatusWidget"] button,
        [data-testid="stToolbar"] button[kind="header"],
        [data-testid="stToolbar"] button[kind="headerNoPadding"] {
            visibility: visible !important;
            cursor: pointer !important;
            font-weight: 800 !important;
            border-radius: 8px !important;
            transition: transform 0.12s ease, filter 0.15s ease, box-shadow 0.15s ease !important;
        }
        [data-testid="stStatusWidget"] button {
            background: linear-gradient(135deg, #ea580c 0%, #f97316 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fdba74 !important;
            padding: 4px 12px !important;
            box-shadow: 0 3px 10px rgba(234, 88, 12, 0.45) !important;
        }
        [data-testid="stStatusWidget"] button:hover {
            filter: brightness(1.12) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 5px 14px rgba(249, 115, 22, 0.60) !important;
        }
        /* Top GitHub Action Bar Buttons */
        .st-key-gh_btn_push button {
            background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
            color: #ffffff !important;
            border: 1px solid rgba(52, 211, 153, 0.75) !important;
            font-weight: 700 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
            padding: 0.35rem 0.75rem !important;
            direction: rtl !important;
            white-space: nowrap !important;
            box-shadow: 0 4px 14px rgba(16, 185, 129, 0.28) !important;
            transition: transform 0.12s ease, box-shadow 0.15s ease, filter 0.15s ease !important;
        }
        .st-key-gh_btn_push button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 18px rgba(16, 185, 129, 0.42) !important;
        }
        .st-key-gh_btn_explore a {
            background: linear-gradient(135deg, #1e293b 0%, #334155 100%) !important;
            color: #f8fafc !important;
            border: 1px solid rgba(148, 163, 184, 0.55) !important;
            font-weight: 700 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.35) !important;
            transition: transform 0.12s ease, box-shadow 0.15s ease, border-color 0.15s ease !important;
        }
        .st-key-gh_btn_explore a:hover {
            border-color: rgba(251, 146, 60, 0.8) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 18px rgba(251, 146, 60, 0.22) !important;
        }
        .st-key-gh_btn_pull button {
            background: linear-gradient(135deg, #0369a1 0%, #0284c7 100%) !important;
            color: #ffffff !important;
            border: 1px solid rgba(56, 189, 248, 0.7) !important;
            font-weight: 700 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
            padding: 0.35rem 0.75rem !important;
            direction: rtl !important;
            white-space: nowrap !important;
            box-shadow: 0 4px 14px rgba(2, 132, 199, 0.30) !important;
            transition: transform 0.12s ease, box-shadow 0.15s ease, filter 0.15s ease !important;
        }
        .st-key-gh_btn_pull button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 18px rgba(56, 189, 248, 0.42) !important;
        }
        .st-key-gh_btn_push button p,
        .st-key-gh_btn_pull button p {
            direction: rtl !important;
            unicode-bidi: plaintext !important;
            white-space: nowrap !important;
        }
        .gh-status-pill {
            display: flex;
            align-items: center;
            justify-content: flex-end;
            gap: 8px;
            min-height: 40px;
            padding: 0 12px;
            border-radius: 10px;
            background: rgba(15, 23, 42, 0.78);
            border: 1px solid rgba(148, 163, 184, 0.28);
            color: #cbd5e1;
            font-size: 0.80rem;
            font-weight: 600;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }
        .gh-badge-clean {
            color: #34d399;
            font-weight: 700;
        }
        .gh-badge-dirty {
            color: #fbbf24;
            font-weight: 700;
        }
        .gh-branch-tag {
            background: rgba(51, 65, 85, 0.85);
            color: #f8fafc;
            padding: 2px 8px;
            border-radius: 6px;
            font-family: Consolas, monospace;
            font-size: 0.76rem;
        }
        .agr-app-header {
            background: linear-gradient(135deg, rgba(15, 23, 42, 0.96) 0%, rgba(30, 58, 138, 0.42) 55%, rgba(234, 88, 12, 0.22) 100%);
            border: 1.5px solid rgba(251, 146, 60, 0.55);
            border-radius: 12px;
            padding: 14px 20px;
            margin-top: 0;
            margin-bottom: 12px;
            box-shadow: 0 8px 24px rgba(0, 0, 0, 0.35);
            direction: ltr;
            text-align: left;
        }
        .agr-app-header h1 {
            margin: 0;
            font-size: 1.45rem;
            font-weight: 900;
            color: #fb923c;
            letter-spacing: 0.01em;
        }
        .agr-app-header p {
            margin: 4px 0 0 0;
            font-size: 0.88rem;
            font-weight: 600;
            color: #cbd5e1;
        }
        /* Centered Red GitHub Startup Update Modal */
        div[data-testid="stDialog"] div[role="dialog"]:has(.gh-update-dialog-marker) {
            background: linear-gradient(145deg, #dc3545 0%, #b91c1c 100%) !important;
            border: 2.5px solid #fca5a5 !important;
            border-radius: 16px !important;
            box-shadow: 0 24px 64px rgba(220, 53, 69, 0.58), 0 0 0 1px rgba(254, 202, 202, 0.30) !important;
            color: #ffffff !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.gh-update-dialog-marker) h1,
        div[data-testid="stDialog"] div[role="dialog"]:has(.gh-update-dialog-marker) h2,
        div[data-testid="stDialog"] div[role="dialog"]:has(.gh-update-dialog-marker) h3,
        div[data-testid="stDialog"] div[role="dialog"]:has(.gh-update-dialog-marker) [data-testid="stDialogHeader"] {
            color: #ffffff !important;
            font-weight: 900 !important;
        }
        div[data-testid="stDialog"] div[role="dialog"]:has(.gh-update-dialog-marker) button[aria-label="Close"] {
            color: #ffffff !important;
        }
        .st-key-gh_upd_confirm button {
            background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #86efac !important;
            font-weight: 900 !important;
            font-size: 1.02rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
            box-shadow: 0 6px 16px rgba(0, 0, 0, 0.30) !important;
        }
        .st-key-gh_upd_confirm button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-gh_upd_cancel button {
            background: rgba(15, 23, 42, 0.78) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(255, 255, 255, 0.55) !important;
            font-weight: 800 !important;
            font-size: 1.02rem !important;
            border-radius: 10px !important;
            min-height: 44px !important;
        }
        .st-key-gh_upd_cancel button:hover {
            background: rgba(15, 23, 42, 0.96) !important;
            border-color: #ffffff !important;
        }
        /* In-App Live Code-Change Watcher Bar (Rerun & Auto Rerun) */
        .code-watch-banner {
            background: linear-gradient(135deg, rgba(234, 88, 12, 0.24) 0%, rgba(185, 28, 28, 0.28) 100%);
            border: 2px solid #fb923c;
            border-radius: 12px;
            padding: 10px 16px;
            margin-bottom: 6px;
            color: #fff7ed;
            font-size: 0.96rem;
            font-weight: 800;
            box-shadow: 0 8px 24px rgba(234, 88, 12, 0.30);
        }
        .st-key-live_code_rerun_btn button {
            background: linear-gradient(135deg, #ea580c 0%, #f97316 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #fdba74 !important;
            font-weight: 900 !important;
            font-size: 0.94rem !important;
            border-radius: 9px !important;
            min-height: 40px !important;
            box-shadow: 0 4px 14px rgba(234, 88, 12, 0.42) !important;
        }
        .st-key-live_code_rerun_btn button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-live_code_auto_btn button {
            background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid #86efac !important;
            font-weight: 900 !important;
            font-size: 0.94rem !important;
            border-radius: 9px !important;
            min-height: 40px !important;
            box-shadow: 0 4px 14px rgba(22, 163, 74, 0.42) !important;
        }
        .st-key-live_code_auto_btn button:hover {
            filter: brightness(1.10) !important;
            transform: translateY(-1px) !important;
        }
        .auto-rerun-status-badge {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            padding: 5px 12px;
            border-radius: 999px;
            background: rgba(22, 163, 74, 0.18);
            border: 1.5px solid rgba(74, 222, 128, 0.65);
            color: #86efac;
            font-size: 0.80rem;
            font-weight: 800;
        }
        .st-key-live_code_auto_off_btn button {
            background: rgba(30, 41, 59, 0.85) !important;
            color: #fca5a5 !important;
            border: 1px solid rgba(248, 113, 113, 0.55) !important;
            font-weight: 800 !important;
            font-size: 0.78rem !important;
            border-radius: 999px !important;
            min-height: 30px !important;
            padding: 0 10px !important;
        }
        .st-key-live_code_auto_off_btn button:hover {
            background: rgba(220, 38, 38, 0.35) !important;
            color: #ffffff !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _execute_pull_from_github() -> GitResult:
    """Shared 'السحب من منصة GitHub' workflow used by both the toolbar button and startup update modal."""
    with st.spinner("جارٍ سحب التعديلات من GitHub..."):
        res = pull_from_github(APP_DIR)
    st.session_state["gh_sync_feedback"] = {
        "ok": res.ok,
        "status": res.status,
        "title": res.title,
        "message": res.message,
        "details": res.details,
        "commit_hash": res.commit_hash,
        "commit_url": res.commit_url,
        "changed_files": res.changed_files,
    }
    if res.ok and res.status == "success":
        st.cache_data.clear()
        for _k in (
            "agr_synced_once",
            "agr_last_file_sig",
            "agr_df",
            "agr_sheet_name",
            "agr_wo_number_input",
        ):
            st.session_state.pop(_k, None)
    return res


def _dismiss_github_update_modal() -> None:
    """Dismiss the startup GitHub update modal for the remainder of the session."""
    st.session_state["show_github_update_modal"] = False


def _run_startup_github_check() -> None:
    """Run a one-time-per-session remote comparison against GitHub on app startup."""
    if st.session_state.get("github_startup_checked", False):
        return
    st.session_state["github_startup_checked"] = True
    try:
        res = check_remote_updates(APP_DIR, timeout=8)
        checked = bool(res.get("checked"))
        behind = int(res.get("behind_count") or 0)
        if checked and res.get("update_available") and behind > 0:
            st.session_state["github_update_available"] = True
            st.session_state["github_behind_count"] = behind
            st.session_state["show_github_update_modal"] = True
            st.session_state["github_update_beep_played"] = False
            st.session_state["show_no_updates_banner"] = False
        elif checked and behind == 0:
            st.session_state["github_update_available"] = False
            st.session_state["github_behind_count"] = 0
            st.session_state["show_github_update_modal"] = False
            st.session_state["show_no_updates_banner"] = True
        else:
            # Offline / fetch failed / not a git repo -> fail silently
            st.session_state["github_update_available"] = False
            st.session_state["github_behind_count"] = 0
            st.session_state["show_github_update_modal"] = False
            st.session_state["show_no_updates_banner"] = False
    except Exception:
        # Fail silently offline / no-git / timeout
        st.session_state["github_update_available"] = False
        st.session_state["github_behind_count"] = 0
        st.session_state["show_github_update_modal"] = False
        st.session_state["show_no_updates_banner"] = False


def _render_no_updates_banner() -> None:
    """Render a centered green 'لا يوجد تحديثات' overlay banner that auto-dismisses after 2 seconds."""
    st.markdown(
        """
        <style>
        @keyframes ghNoUpdatesFadeOut {
            0%   { opacity: 0; transform: translate(-50%, -50%) scale(0.96); visibility: visible; }
            10%  { opacity: 1; transform: translate(-50%, -50%) scale(1); visibility: visible; }
            80%  { opacity: 1; transform: translate(-50%, -50%) scale(1); visibility: visible; }
            100% { opacity: 0; transform: translate(-50%, -50%) scale(0.96); visibility: hidden; pointer-events: none; }
        }
        .gh-no-updates-overlay {
            position: fixed;
            top: 50%;
            left: 50%;
            transform: translate(-50%, -50%);
            z-index: 999999;
            background: linear-gradient(135deg, #28a745 0%, #16a34a 100%);
            color: #ffffff;
            border: 3px solid #86efac;
            border-radius: 22px;
            padding: 36px 72px;
            min-width: 480px;
            max-width: 90vw;
            text-align: center;
            font-size: 38px;
            font-weight: 800;
            line-height: 1.45;
            box-shadow: 0 24px 64px rgba(22, 163, 74, 0.55), 0 0 0 2px rgba(187, 247, 208, 0.35);
            pointer-events: none;
            animation: ghNoUpdatesFadeOut 2s ease forwards;
        }
</style>
<div class="gh-no-updates-overlay" dir="auto" role="status" aria-live="polite">لا يوجد تحديثات</div>""",
        unsafe_allow_html=True,
    )


@st.dialog(
    "🔔 تنبيه تحديث من GitHub",
    width="small",
    dismissible=True,
    on_dismiss=_dismiss_github_update_modal,
)
def _show_github_update_dialog() -> None:
    """Centered red alert modal prompting the user to pull newer GitHub commits."""
    behind_count = int(st.session_state.get("github_behind_count") or 0)
    commits_badge = (
        f'<div dir="auto" style="text-align:center; margin-bottom:10px;">'
        f'<span style="display:inline-block; padding:3px 12px; border-radius:999px; '
        f'background:rgba(255,255,255,0.18); border:1px solid rgba(255,255,255,0.45); '
        f'color:#ffffff; font-size:0.86rem; font-weight:800;">'
        f'عدد التحديثات الجديدة المتاحة: {behind_count}</span></div>'
        if behind_count > 0
        else ""
    )
    st.markdown(
        f"""
        <div class="gh-update-dialog-marker" style="display:none;"></div>
        {commits_badge}
        <div dir="auto" style="text-align:center; font-size:1.14rem; font-weight:800;
            color:#ffffff; line-height:1.8; padding:8px 6px 18px 6px;
            text-shadow:0 1px 3px rgba(0,0,0,0.35);">
            يوجد تحديثات في منصة الـ GitHub، هل أقوم بسحبها وتحديث الكود الحالي؟
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_ok, c_cancel = st.columns(2, gap="medium")
    with c_ok:
        if st.button("موافق", key="gh_upd_confirm", **_BTN_STRETCH_KWARGS):
            _execute_pull_from_github()
            st.session_state["show_github_update_modal"] = False
            st.session_state["github_update_available"] = False
            st.rerun()
    with c_cancel:
        if st.button("إلغاء", key="gh_upd_cancel", **_BTN_STRETCH_KWARGS):
            st.session_state["show_github_update_modal"] = False
            st.rerun()


def _render_github_toolbar() -> None:
    """Render top-of-screen GitHub quick action buttons: Push, Explore, and Pull."""
    repo_info = get_repo_info(APP_DIR)
    explore_url = repo_info.get("remote_url") or "https://github.com"

    col_push, col_explore, col_pull, col_status = st.columns(
        [1.25, 1.25, 1.25, 1.25],
        gap="small",
        vertical_alignment="center",
    )

    with col_push:
        push_clicked = st.button(
            "رفع إلى منصة GitHub",
            key="gh_btn_push",
            icon="⬆️",
            help="رفع فوري لجميع التعديلات إلى منصة GitHub (git add / commit / push)",
            **_BTN_STRETCH_KWARGS,
        )

    with col_explore:
        st.link_button(
            "تصفح Explore Git Hub",
            url=explore_url,
            key="gh_btn_explore",
            icon="🌐",
            help=f"فتح المستودع على منصة GitHub لمشاهدة التعديلات: {explore_url}",
            **_LINK_STRETCH_KWARGS,
        )

    with col_pull:
        pull_clicked = st.button(
            "السحب من منصة GitHub",
            key="gh_btn_pull",
            icon="⬇️",
            help="سحب أحدث التعديلات من منصة GitHub إلى النسخة المحلية (git pull)",
            **_BTN_STRETCH_KWARGS,
        )

    with col_status:
        branch = repo_info.get("branch") or "main"
        short_hash = repo_info.get("short_hash") or "—"
        pending = int(repo_info.get("pending_count") or 0)
        unpushed = int(repo_info.get("unpushed_count") or 0)
        if not repo_info.get("is_repo"):
            status_html = '<span class="gh-badge-dirty">● Git غير متصل</span>'
        elif pending > 0 or unpushed > 0:
            parts = []
            if pending > 0:
                parts.append(f"{pending} تعديل محلي")
            if unpushed > 0:
                parts.append(f"{unpushed} بانتظار الرفع")
            status_html = f'<span class="gh-badge-dirty">● {" • ".join(parts)}</span>'
        else:
            status_html = '<span class="gh-badge-clean">● متزامن</span>'

        st.markdown(
            f"""
            <div class="gh-status-pill" title="Branch: {branch} | Commit: {short_hash}">
                {status_html}
                <span class="gh-branch-tag">⎇ {branch} • {short_hash}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

    if push_clicked:
        with st.spinner("جارٍ رفع التعديلات إلى GitHub..."):
            res = push_to_github(APP_DIR)
        st.session_state["gh_sync_feedback"] = {
            "ok": res.ok,
            "status": res.status,
            "title": res.title,
            "message": res.message,
            "details": res.details,
            "commit_hash": res.commit_hash,
            "commit_url": res.commit_url,
            "changed_files": res.changed_files,
        }
        if res.ok and res.status == "success":
            st.session_state["gh_show_push_balloons"] = True
        st.rerun()

    if pull_clicked:
        _execute_pull_from_github()
        st.session_state["show_github_update_modal"] = False
        st.session_state["github_update_available"] = False
        st.rerun()

    if st.session_state.pop("gh_show_push_balloons", False):
        st.balloons()

    feedback = st.session_state.get("gh_sync_feedback")
    if isinstance(feedback, dict) and feedback.get("title"):
        fb_col, close_col = st.columns([11, 1], vertical_alignment="top")
        with fb_col:
            status = feedback.get("status", "info")
            body = f"**{feedback['title']}** — {feedback.get('message', '')}"
            commit_url = feedback.get("commit_url", "")
            if commit_url:
                body += f" &nbsp; [مشاهدة على GitHub ↗]({commit_url})"

            if status == "success":
                st.success(body, icon="✅")
            elif status == "warning":
                st.warning(body, icon="⚠️")
            elif status == "error":
                st.error(body, icon="❌")
            else:
                st.info(body, icon="ℹ️")

            changed_files = feedback.get("changed_files") or []
            details = str(feedback.get("details") or "").strip()
            if changed_files or details:
                with st.expander("تفاصيل عملية GitHub (Details)", expanded=False):
                    if changed_files:
                        st.markdown("**الملفات المتأثرة:**")
                        st.code("\n".join(changed_files), language="text")
                    if details:
                        st.markdown("**سجل Git:**")
                        st.code(details, language="text")

        with close_col:
            if st.button("✕", key="gh_dismiss_feedback", help="إغلاق الإشعار", **_BTN_STRETCH_KWARGS):
                st.session_state.pop("gh_sync_feedback", None)
                st.rerun()


_WATCH_IGNORE_DIRS = {"venv", ".venv", "__pycache__", ".git", "data", "node_modules"}
_WATCH_EXTENSIONS = {".py", ".css", ".toml", ".html", ".js", ".json"}


def _get_project_code_mtime(base_dir: str) -> float:
    """Return the latest modification timestamp across project source/config files."""
    latest = 0.0
    try:
        for root, dirs, files in os.walk(base_dir):
            dirs[:] = [d for d in dirs if d not in _WATCH_IGNORE_DIRS]
            for fname in files:
                _, ext = os.path.splitext(fname)
                if ext.lower() not in _WATCH_EXTENSIONS:
                    continue
                fpath = os.path.join(root, fname)
                try:
                    mt = os.path.getmtime(fpath)
                    if mt > latest:
                        latest = mt
                except OSError:
                    continue
    except Exception:
        pass
    return latest


@st.fragment(run_every="2s")
def _render_live_code_watcher() -> None:
    """
    Periodic non-blocking watcher that detects disk modifications to project files
    and surfaces prominent on-screen 'Rerun' and 'Auto Rerun' buttons (or reloads automatically).
    """
    loaded_mtime = float(st.session_state.get("loaded_code_mtime", 0.0))
    current_mtime = _get_project_code_mtime(APP_DIR)
    auto_enabled = bool(st.session_state.get("auto_rerun_enabled", False))

    if loaded_mtime > 0.0 and current_mtime > loaded_mtime + 1e-6:
        if auto_enabled:
            st.session_state["loaded_code_mtime"] = current_mtime
            st.rerun(scope="app")
            return

        with st.container():
            st.markdown(
                """<div class="code-watch-banner" dir="auto">🔄 تم تحديث الكود — اضغط لتفعيل التعديلات على الشاشة &nbsp;|&nbsp; Code updated — click to apply changes</div>""",
                unsafe_allow_html=True,
            )
            wc1, wc2, _ = st.columns([1.15, 1.35, 3.5], gap="small", vertical_alignment="center")
            with wc1:
                if st.button("🔄 Rerun", key="live_code_rerun_btn", **_BTN_STRETCH_KWARGS):
                    st.session_state["loaded_code_mtime"] = _get_project_code_mtime(APP_DIR)
                    st.rerun(scope="app")
            with wc2:
                if st.button("⚡ Auto Rerun", key="live_code_auto_btn", **_BTN_STRETCH_KWARGS):
                    st.session_state["auto_rerun_enabled"] = True
                    st.session_state["loaded_code_mtime"] = _get_project_code_mtime(APP_DIR)
                    st.rerun(scope="app")
    elif auto_enabled:
        bc1, bc2, _ = st.columns([1.3, 0.7, 4.0], gap="small", vertical_alignment="center")
        with bc1:
            st.markdown(
                """<div class="auto-rerun-status-badge" dir="ltr">⚡ Auto Rerun: ON</div>""",
                unsafe_allow_html=True,
            )
        with bc2:
            if st.button("إيقاف", key="live_code_auto_off_btn", help="Turn off Auto Rerun", **_BTN_STRETCH_KWARGS):
                st.session_state["auto_rerun_enabled"] = False
                st.rerun(scope="fragment")


def main() -> None:
    if "loaded_code_mtime" not in st.session_state:
        st.session_state["loaded_code_mtime"] = _get_project_code_mtime(APP_DIR)
    if "auto_rerun_enabled" not in st.session_state:
        st.session_state["auto_rerun_enabled"] = False

    _inject_global_styles()
    _run_startup_github_check()

    if st.session_state.get("show_github_update_modal", False):
        if not st.session_state.get("github_update_beep_played", False):
            st.session_state["github_update_beep_played"] = True
            play_github_update_beep()
        _show_github_update_dialog()
    elif st.session_state.get("show_no_updates_banner", False):
        st.session_state["show_no_updates_banner"] = False
        _render_no_updates_banner()

    st.markdown(
        """
        <div class="agr-app-header">
            <h1>📋 Petromaint Agreement and Work Orders {CSA}</h1>
            <p>Upload Agreement Excel (.xlsx) • Live Search &amp; Interactive Selection • AI Work Description Assistant • Professional RTL Excel Export &amp; W.O History</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _render_live_code_watcher()
    _render_github_toolbar()
    st.markdown('<div style="height: 8px;"></div>', unsafe_allow_html=True)

    render_agreement_wo_section()


if __name__ == "__main__":
    main()
