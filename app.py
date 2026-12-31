"""
Petromaint Agreement and Work Orders {CSA}
==========================================
Standalone Streamlit Application
Run with:
    streamlit run app.py
"""

from __future__ import annotations

import inspect
import math
import os
import sys
import threading
import time
from typing import Any, Dict

# Ensure project root is always first in sys.path regardless of working directory
APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)


def _sync_fresh_submodules_on_disk_change() -> None:
    """
    Guarantee that both Local and Streamlit Cloud (Deploy) always execute the
    latest `modules/` and `utils/` code after any edit or `git pull`, without
    serving stale cached functions from `sys.modules` and without thread races.
    """
    lock = getattr(sys, "_agr_submodule_reload_lock", None)
    if lock is None:
        lock = threading.Lock()
        setattr(sys, "_agr_submodule_reload_lock", lock)

    latest_mtime = 0.0
    for sub in ("modules", "utils"):
        sub_dir = os.path.join(APP_DIR, sub)
        if not os.path.isdir(sub_dir):
            continue
        try:
            for entry in os.scandir(sub_dir):
                if entry.is_file() and entry.name.endswith(".py"):
                    try:
                        mt = entry.stat().st_mtime
                        if mt > latest_mtime:
                            latest_mtime = mt
                    except OSError:
                        continue
        except OSError:
            continue

    if latest_mtime <= 0.0:
        return

    with lock:
        prev_mtime = float(getattr(sys, "_agr_submodules_mtime", 0.0) or 0.0)
        if prev_mtime <= 0.0:
            setattr(sys, "_agr_submodules_mtime", latest_mtime)
            return
        if latest_mtime > prev_mtime + 1e-6:
            app_root = os.path.normcase(os.path.realpath(APP_DIR))
            for mod_name, mod in list(sys.modules.items()):
                if not (mod_name == "modules" or mod_name.startswith("modules.") or mod_name == "utils" or mod_name.startswith("utils.")):
                    continue
                mod_file = getattr(mod, "__file__", None) if mod is not None else None
                if mod_file:
                    try:
                        if not os.path.normcase(os.path.realpath(mod_file)).startswith(app_root + os.sep):
                            continue
                    except OSError:
                        continue
                sys.modules.pop(mod_name, None)
            setattr(sys, "_agr_submodules_mtime", latest_mtime)


_sync_fresh_submodules_on_disk_change()

import streamlit as st

st.set_page_config(
    page_title="Petromaint Agreement and Work Orders {CSA}",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

from modules.agreement_wo import render_agreement_wo_section, show_success_banner
from utils.github_sync import (
    GitResult,
    check_remote_updates,
    get_repo_info,
    pull_from_github,
    push_to_github,
)
from utils.sound_alert import play_github_update_beep
from utils.toolbar_helpers import (
    UI_EXITED_KEY,
    render_safe_exit_screen,
    render_side_floating_toolbar,
)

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
        /* Keep Streamlit Header & Toolbar Clean, Hide Native Top-Right Rerun Corner Flash (Use Centered Overlay Only) */
        header[data-testid="stHeader"] {
            visibility: visible !important;
            opacity: 1 !important;
            z-index: 999999 !important;
            background: rgba(15, 23, 42, 0.92) !important;
            backdrop-filter: blur(8px) !important;
            border-bottom: 1px solid rgba(148, 163, 184, 0.22) !important;
            overflow: visible !important;
        }
        [data-testid="stToolbar"] {
            visibility: visible !important;
            opacity: 1 !important;
            z-index: 1000000 !important;
            overflow: visible !important;
        }
        [data-testid="stStatusWidget"] {
            display: none !important;
            visibility: hidden !important;
            opacity: 0 !important;
            pointer-events: none !important;
        }
        [data-testid="stToolbar"] button[kind="header"],
        [data-testid="stToolbar"] button[kind="headerNoPadding"] {
            visibility: visible !important;
            cursor: pointer !important;
            font-weight: 800 !important;
            border-radius: 8px !important;
            transition: transform 0.12s ease, filter 0.15s ease, box-shadow 0.15s ease !important;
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
        @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:ital,wght@1,600;1,700&display=swap');
        .agr-app-header {
            position: relative;
            scroll-margin-top: 72px;
            background: linear-gradient(135deg, #131c2e 0%, #1a263b 60%, #162032 100%);
            border: 1px solid rgba(148, 163, 184, 0.30);
            border-radius: 12px;
            padding: 16px 20px;
            margin-top: 0;
            margin-bottom: 12px;
            box-shadow: 0 6px 18px rgba(0, 0, 0, 0.28);
            direction: ltr;
            text-align: center;
        }
        .agr-app-header .agr-designer-sig {
            position: absolute;
            top: 12px;
            right: 18px;
            font-family: 'Playfair Display', 'Segoe Script', 'Palatino Linotype', 'Book Antiqua', Georgia, serif;
            font-style: italic;
            font-weight: 700;
            font-size: 0.784rem;
            letter-spacing: 0.03em;
            color: #cbd5e1;
            background: rgba(15, 23, 42, 0.58);
            border: 1px solid rgba(148, 163, 184, 0.35);
            border-radius: 999px;
            padding: 3px 11px;
            box-shadow: 0 3px 10px rgba(0, 0, 0, 0.24);
            text-shadow: none;
            white-space: nowrap;
        }
        @media (max-width: 1120px) {
            .agr-app-header .agr-designer-sig {
                position: static;
                display: inline-block;
                margin-top: 8px;
            }
        }
        .agr-app-header h1 {
            margin: 0;
            font-size: 1.665rem;
            font-weight: 900;
            color: #7dd3fc;
            letter-spacing: 0.015em;
            text-align: center;
            transform: translateX(-2cm);
        }
        .agr-app-header p {
            margin: 6px 0 0 0;
            font-size: 0.92rem;
            font-weight: 600;
            color: #94a3b8;
            text-align: center;
        }
        /* Eye Preview Button on Right Side of Main App Header */
        .st-key-agr_header_preview_btn button {
            background: linear-gradient(135deg, #0284c7 0%, #1d4ed8 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(125, 211, 252, 0.85) !important;
            font-weight: 900 !important;
            font-size: 0.90rem !important;
            border-radius: 12px !important;
            min-height: 54px !important;
            box-shadow: 0 6px 18px rgba(2, 132, 199, 0.38), inset 0 1px 0 rgba(255, 255, 255, 0.28) !important;
            transition: transform 0.14s ease, filter 0.14s ease, box-shadow 0.14s ease !important;
        }
        .st-key-agr_header_preview_btn button:hover:not(:disabled) {
            filter: brightness(1.12) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 8px 22px rgba(56, 189, 248, 0.52) !important;
        }
        /* Polished Compact Card for "📤 Upload Agreement Excel File (.xlsx):" */
        .st-key-agr_upload_panel {
            background: linear-gradient(135deg, rgba(15, 23, 42, 0.94) 0%, rgba(6, 78, 59, 0.28) 100%) !important;
            border: 1.5px solid rgba(16, 185, 129, 0.45) !important;
            border-radius: 12px !important;
            padding: 10px 16px !important;
            margin: -4px 0 0 0 !important;
            box-shadow: 0 6px 18px rgba(0, 0, 0, 0.26), inset 0 1px 0 rgba(110, 231, 183, 0.14) !important;
            gap: 0.35rem !important;
        }
        .agr-up-panel-hdr {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 8px;
            direction: ltr;
            margin-bottom: 2px;
        }
        .agr-up-panel-title {
            font-size: 0.90rem;
            font-weight: 800;
            color: #7dd3fc;
            letter-spacing: 0.01em;
        }
        .agr-up-status-pill {
            display: inline-flex;
            align-items: center;
            gap: 5px;
            padding: 2px 10px;
            border-radius: 999px;
            background: rgba(16, 185, 129, 0.16);
            border: 1px solid rgba(52, 211, 153, 0.50);
            color: #6ee7b7;
            font-size: 0.78rem;
            font-weight: 700;
            white-space: nowrap;
        }
        .st-key-agr_upload_chip_row {
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: wrap !important;
            align-items: center !important;
            justify-content: flex-start !important;
            gap: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
        }
        .st-key-agr_upload_chip_row > div {
            width: auto !important;
            flex: 0 0 auto !important;
        }
        .agr-up-file-pill {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            padding: 6px 14px;
            border-radius: 9px;
            background: rgba(15, 23, 42, 0.78);
            border: 1.5px solid rgba(52, 211, 153, 0.55);
            color: #d1fae5;
            font-size: 0.88rem;
            font-weight: 700;
            direction: ltr;
            white-space: nowrap;
            box-shadow: 0 2px 8px rgba(0, 0, 0, 0.22);
        }
        .st-key-agr_remove_uploaded_file_btn {
            margin-left: 1cm !important;
            width: auto !important;
            flex: 0 0 auto !important;
        }
        .st-key-agr_remove_uploaded_file_btn button {
            min-height: 34px !important;
            height: 34px !important;
            min-width: 36px !important;
            padding: 0 11px !important;
            border-radius: 9px !important;
            background: rgba(220, 38, 38, 0.20) !important;
            border: 1.5px solid #ef4444 !important;
            color: #fca5a5 !important;
            font-weight: 900 !important;
            font-size: 0.92rem !important;
            box-shadow: 0 2px 8px rgba(220, 38, 38, 0.22) !important;
            transition: background 0.15s ease, color 0.15s ease, transform 0.12s ease !important;
        }
        .st-key-agr_remove_uploaded_file_btn button:hover {
            background: #dc2626 !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
            transform: translateY(-1px) !important;
        }
        /* Compact vertical spacing for Agreement Excel Uploader + hide '+' Add files button, keeping only 'X' */
        .st-key-agr_file_uploader {
            margin-top: 0 !important;
            margin-bottom: 0 !important;
            padding-top: 0 !important;
            padding-bottom: 0 !important;
        }
        .st-key-agr_file_uploader [data-testid="stWidgetLabel"] {
            margin-bottom: 0.20rem !important;
            min-height: 0 !important;
        }
        .st-key-agr_file_uploader [data-testid="stWidgetLabel"] p {
            color: #fde047 !important;
            font-weight: 800 !important;
            font-size: 0.90rem !important;
        }
        /* Global Yellow Labels for All Input / Select / Textarea Controls */
        [data-testid="stTextInput"] [data-testid="stWidgetLabel"],
        [data-testid="stTextInput"] [data-testid="stWidgetLabel"] p,
        [data-testid="stTextInput"] > label,
        [data-testid="stNumberInput"] [data-testid="stWidgetLabel"],
        [data-testid="stNumberInput"] [data-testid="stWidgetLabel"] p,
        [data-testid="stNumberInput"] > label,
        [data-testid="stTextArea"] [data-testid="stWidgetLabel"],
        [data-testid="stTextArea"] [data-testid="stWidgetLabel"] p,
        [data-testid="stTextArea"] > label,
        [data-testid="stSelectbox"] [data-testid="stWidgetLabel"],
        [data-testid="stSelectbox"] [data-testid="stWidgetLabel"] p,
        [data-testid="stSelectbox"] > label,
        [data-testid="stMultiSelect"] [data-testid="stWidgetLabel"],
        [data-testid="stMultiSelect"] [data-testid="stWidgetLabel"] p,
        [data-testid="stMultiSelect"] > label,
        [data-testid="stDateInput"] [data-testid="stWidgetLabel"],
        [data-testid="stDateInput"] [data-testid="stWidgetLabel"] p,
        [data-testid="stDateInput"] > label,
        [data-testid="stTimeInput"] [data-testid="stWidgetLabel"],
        [data-testid="stTimeInput"] [data-testid="stWidgetLabel"] p,
        [data-testid="stTimeInput"] > label,
        [data-testid="stFileUploader"] [data-testid="stWidgetLabel"],
        [data-testid="stFileUploader"] [data-testid="stWidgetLabel"] p,
        [data-testid="stFileUploader"] > label {
            color: #fde047 !important;
            font-weight: 800 !important;
        }
        /* Global Red Background + White Text/Icon for All Pure Close Buttons (Excluding Compound Save/Apply & Close) */
        [role="dialog"] button[aria-label="Close"],
        .st-key-gh_dismiss_feedback button {
            background: #dc2626 !important;
            background-color: #dc2626 !important;
            color: #ffffff !important;
            border: 1.5px solid #f87171 !important;
        }
        [role="dialog"] button[aria-label="Close"] svg,
        .st-key-gh_dismiss_feedback button p,
        .st-key-gh_dismiss_feedback button span {
            color: #ffffff !important;
            fill: #ffffff !important;
        }
        [role="dialog"] button[aria-label="Close"]:hover,
        .st-key-gh_dismiss_feedback button:hover {
            background: #b91c1c !important;
            background-color: #b91c1c !important;
            border-color: #fca5a5 !important;
            color: #ffffff !important;
        }
        .st-key-agr_file_uploader [data-testid="stFileUploaderDropzone"] {
            padding: 0.35rem 0.85rem !important;
            min-height: 40px !important;
            border-radius: 10px !important;
            background: rgba(15, 23, 42, 0.65) !important;
            border: 1.5px dashed rgba(52, 211, 153, 0.60) !important;
        }
        .st-key-agr_file_uploader [data-testid="stFileUploaderDropzoneInstructions"] {
            margin: 0 !important;
            padding: 0 !important;
        }
        .st-key-agr_file_uploader [data-testid="stFileUploaderFile"] {
            padding-top: 0.15rem !important;
            padding-bottom: 0.15rem !important;
            margin-top: 0 !important;
            margin-bottom: 0 !important;
            justify-content: flex-start !important;
            gap: 1cm !important;
        }
        .st-key-agr_file_uploader [data-testid="stFileUploaderDeleteBtn"] {
            margin-left: 1cm !important;
        }
        .st-key-agr_file_uploader button[aria-label="Add files"],
        .st-key-agr_file_uploader:has(button[aria-label="Add files"]) [data-testid="stFileUploaderDropzoneInstructions"],
        .st-key-agr_file_uploader:has([data-testid="stFileUploaderFile"]) [data-testid="stFileUploaderDropzone"] {
            display: none !important;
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
        /* Floating Temporary Live Code-Change Overlay (Centered on Screen — Rerun & Always Rerun) */
        .st-key-live_code_watcher_bar {
            position: fixed !important;
            top: 50% !important;
            left: 50% !important;
            transform: translate(-50%, -50%) !important;
            z-index: 2147483647 !important;
            width: min(560px, calc(100vw - 32px)) !important;
            background: linear-gradient(145deg, rgba(15, 23, 42, 0.98) 0%, rgba(124, 45, 18, 0.97) 55%, rgba(153, 27, 27, 0.97) 100%) !important;
            border: 2.5px solid #fb923c !important;
            border-radius: 18px !important;
            padding: 20px 24px 18px 24px !important;
            margin: 0 !important;
            box-shadow: 0 24px 68px rgba(0, 0, 0, 0.78), 0 0 0 4px rgba(251, 146, 60, 0.25) !important;
            backdrop-filter: blur(14px) !important;
        }
        .code-watch-banner {
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            text-align: center;
            gap: 8px;
            margin-bottom: 14px;
            color: #ffffff;
            font-size: 1.15rem;
            font-weight: 900;
            line-height: 1.5;
            text-shadow: 0 2px 6px rgba(0, 0, 0, 0.45);
        }
        .code-watch-file-tag {
            display: inline-block;
            padding: 3px 12px;
            border-radius: 999px;
            background: rgba(15, 23, 42, 0.85);
            border: 1.5px solid rgba(253, 186, 116, 0.65);
            color: #fed7aa;
            font-family: Consolas, monospace;
            font-size: 0.86rem;
            font-weight: 800;
        }
        .st-key-live_code_rerun_btn button {
            background: linear-gradient(135deg, #ea580c 0%, #f97316 100%) !important;
            color: #ffffff !important;
            border: 2px solid #fdba74 !important;
            font-weight: 900 !important;
            font-size: 1.08rem !important;
            letter-spacing: 0.01em !important;
            border-radius: 11px !important;
            min-height: 48px !important;
            box-shadow: 0 6px 18px rgba(234, 88, 12, 0.50) !important;
        }
        .st-key-live_code_rerun_btn button:hover {
            filter: brightness(1.12) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-live_code_auto_btn button {
            background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
            color: #ffffff !important;
            border: 2px solid #86efac !important;
            font-weight: 900 !important;
            font-size: 1.08rem !important;
            letter-spacing: 0.01em !important;
            border-radius: 11px !important;
            min-height: 48px !important;
            box-shadow: 0 6px 18px rgba(22, 163, 74, 0.50) !important;
        }
        .st-key-live_code_auto_btn button:hover {
            filter: brightness(1.12) !important;
            transform: translateY(-1px) !important;
        }
        .st-key-live_code_auto_pill {
            position: fixed !important;
            bottom: 14px !important;
            right: 18px !important;
            z-index: 2147483640 !important;
            width: 215px !important;
            background: rgba(15, 23, 42, 0.92) !important;
            border: 1.5px solid rgba(74, 222, 128, 0.65) !important;
            border-radius: 999px !important;
            padding: 4px 10px !important;
            margin: 0 !important;
            box-shadow: 0 8px 24px rgba(0, 0, 0, 0.45) !important;
            backdrop-filter: blur(8px) !important;
        }
        .auto-rerun-status-badge {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            color: #86efac;
            font-size: 0.78rem;
            font-weight: 800;
            white-space: nowrap;
            padding-top: 3px;
        }
        .st-key-live_code_auto_off_btn button {
            background: rgba(30, 41, 59, 0.85) !important;
            color: #fca5a5 !important;
            border: 1px solid rgba(248, 113, 113, 0.55) !important;
            font-weight: 800 !important;
            font-size: 0.74rem !important;
            border-radius: 999px !important;
            min-height: 26px !important;
            padding: 0 8px !important;
        }
        .st-key-live_code_auto_off_btn button:hover {
            background: rgba(220, 38, 38, 0.40) !important;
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
        st.session_state["loaded_code_mtime"] = _get_project_code_mtime(APP_DIR)
        _evict_local_project_modules()
        st.session_state["toast_banner"] = {
            "text": "تم سحب أحدث التعديلات من GitHub بنجاح",
            "scope": "screen",
            "expires_at": time.time() + 2.5,
            "nonce": time.time_ns(),
        }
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
            st.session_state["toast_banner"] = {
                "text": "تم رفع التعديلات إلى GitHub بنجاح",
                "scope": "screen",
                "expires_at": time.time() + 2.5,
                "nonce": time.time_ns(),
            }
        st.rerun()

    if pull_clicked:
        _execute_pull_from_github()
        st.session_state["show_github_update_modal"] = False
        st.session_state["github_update_available"] = False
        st.rerun()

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
                if not feedback.get("_rule01_shown"):
                    feedback["_rule01_shown"] = True
                    show_success_banner(str(feedback.get("title") or "تمت العملية بنجاح"), scope="screen")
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


def _get_project_code_snapshot(base_dir: str) -> tuple[float, str]:
    """Return (latest_mtime, relative_filepath) across project source/config files."""
    latest = 0.0
    latest_rel = ""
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
                        latest_rel = os.path.relpath(fpath, base_dir).replace("\\", "/")
                except OSError:
                    continue
    except Exception:
        pass
    return latest, latest_rel


def _get_project_code_mtime(base_dir: str) -> float:
    """Return the latest modification timestamp across project source/config files."""
    latest, _ = _get_project_code_snapshot(base_dir)
    return latest


def _evict_local_project_modules() -> None:
    """
    Evict imported local project submodules (under APP_DIR) from sys.modules so that
    an immediate st.rerun(scope='app') always loads freshly saved code without racing
    Streamlit's background file watcher. Never touches st.session_state.
    """
    app_root = os.path.normcase(os.path.realpath(APP_DIR))
    app_entry = os.path.normcase(os.path.realpath(os.path.abspath(__file__)))
    venv_prefixes = (
        os.path.normcase(os.path.join(app_root, "venv")) + os.sep,
        os.path.normcase(os.path.join(app_root, ".venv")) + os.sep,
    )
    to_evict = []
    for mod_name, mod in list(sys.modules.items()):
        if mod_name in ("__main__", "app") or mod is None:
            continue
        mod_file = getattr(mod, "__file__", None)
        if not mod_file:
            continue
        try:
            norm_file = os.path.normcase(os.path.realpath(mod_file))
        except OSError:
            continue
        if norm_file == app_entry:
            continue
        if norm_file.startswith(app_root + os.sep) and not norm_file.startswith(venv_prefixes):
            to_evict.append(mod_name)
    lock = getattr(sys, "_agr_submodule_reload_lock", None)
    if lock is not None:
        with lock:
            for mod_name in to_evict:
                sys.modules.pop(mod_name, None)
    else:
        for mod_name in to_evict:
            sys.modules.pop(mod_name, None)


_CODE_WATCH_AUTO_APPLY_SECONDS = 4.0


@st.fragment(run_every="1s")
def _render_live_code_watcher() -> None:
    """
    Periodic non-blocking disk watcher that pops up a temporary floating overlay
    ('Rerun' & 'Always Rerun') for a few seconds when project files change on disk,
    then automatically dismisses and applies the new code even if no button is clicked.
    """
    loaded_mtime = float(st.session_state.get("loaded_code_mtime", 0.0))
    current_mtime, latest_file = _get_project_code_snapshot(APP_DIR)
    auto_enabled = bool(st.session_state.get("auto_rerun_enabled", False))

    if loaded_mtime > 0.0 and current_mtime > loaded_mtime + 1e-6:
        if auto_enabled:
            st.session_state.pop("_code_watch_detected_at", None)
            st.session_state.pop("_code_watch_seen_mtime", None)
            st.session_state["loaded_code_mtime"] = current_mtime
            _evict_local_project_modules()
            st.rerun(scope="app")
            return

        now_ts = time.time()
        seen_mtime = float(st.session_state.get("_code_watch_seen_mtime", 0.0))
        if abs(current_mtime - seen_mtime) > 1e-6 or "_code_watch_detected_at" not in st.session_state:
            st.session_state["_code_watch_seen_mtime"] = current_mtime
            st.session_state["_code_watch_detected_at"] = now_ts

        elapsed = now_ts - float(st.session_state.get("_code_watch_detected_at", now_ts))
        if elapsed >= _CODE_WATCH_AUTO_APPLY_SECONDS:
            st.session_state.pop("_code_watch_detected_at", None)
            st.session_state.pop("_code_watch_seen_mtime", None)
            st.session_state["loaded_code_mtime"] = current_mtime
            _evict_local_project_modules()
            st.rerun(scope="app")
            return

        remaining_sec = max(1, int(math.ceil(_CODE_WATCH_AUTO_APPLY_SECONDS - elapsed)))
        file_pill = (
            f'<span class="code-watch-file-tag" dir="ltr">📄 {latest_file}</span>'
            if latest_file
            else ""
        )
        with st.container(key="live_code_watcher_bar"):
            st.markdown(
                f"""<div class="code-watch-banner" dir="auto">
                    <span>🔄 تم تعديل الكود &nbsp;|&nbsp; Source file changed</span>
                    {file_pill}
                    <span style="font-size:0.84rem; font-weight:700; color:#fed7aa; opacity:0.95;">
                        سيتم تطبيق التعديلات تلقائياً خلال {remaining_sec} ثوانٍ...
                    </span>
                </div>""",
                unsafe_allow_html=True,
            )
            wc1, wc2 = st.columns(2, gap="medium", vertical_alignment="center")
            with wc1:
                if st.button("🔄 Rerun", key="live_code_rerun_btn", **_BTN_STRETCH_KWARGS):
                    st.session_state.pop("_code_watch_detected_at", None)
                    st.session_state.pop("_code_watch_seen_mtime", None)
                    st.session_state["loaded_code_mtime"] = _get_project_code_mtime(APP_DIR)
                    _evict_local_project_modules()
                    st.rerun(scope="app")
            with wc2:
                if st.button("⚡ Always Rerun", key="live_code_auto_btn", **_BTN_STRETCH_KWARGS):
                    st.session_state.pop("_code_watch_detected_at", None)
                    st.session_state.pop("_code_watch_seen_mtime", None)
                    st.session_state["auto_rerun_enabled"] = True
                    st.session_state["loaded_code_mtime"] = _get_project_code_mtime(APP_DIR)
                    _evict_local_project_modules()
                    st.rerun(scope="app")
    else:
        st.session_state.pop("_code_watch_detected_at", None)
        st.session_state.pop("_code_watch_seen_mtime", None)
        if auto_enabled:
            with st.container(key="live_code_auto_pill"):
                bc1, bc2 = st.columns([2.2, 1.0], gap="small", vertical_alignment="center")
                with bc1:
                    st.markdown(
                        """<div class="auto-rerun-status-badge" dir="ltr">⚡ Always Rerun: ON</div>""",
                        unsafe_allow_html=True,
                    )
                with bc2:
                    if st.button("✕", key="live_code_auto_off_btn", help="Turn off Always Rerun", **_BTN_STRETCH_KWARGS):
                        st.session_state["auto_rerun_enabled"] = False
                        st.rerun(scope="fragment")


def _is_local_dev_environment() -> bool:
    """
    Detect whether the app is running strictly on the developer's local machine
    (localhost / 127.0.0.1 with a local .git checkout) vs. any deployed web link
    (Streamlit Community Cloud, Render, Railway, HuggingFace, Docker, tunnel, or server).
    When accessed via any deploy link, ALL GitHub toolbar buttons (Push / Explore / Pull /
    Status), startup GitHub update checks, and the live code watcher are completely hidden.
    """
    override = str(os.environ.get("PETROMAINT_DEV_MODE", "") or "").strip().lower()
    if override in ("1", "true", "yes", "on"):
        return True
    if override in ("0", "false", "no", "off"):
        return False

    # 1. Check request Host header: hide GitHub bar for any non-localhost deploy URL
    try:
        ctx_headers = getattr(getattr(st, "context", None), "headers", None)
        if ctx_headers:
            host_raw = str(
                ctx_headers.get("Host")
                or ctx_headers.get("host")
                or ctx_headers.get("X-Forwarded-Host")
                or ctx_headers.get("x-forwarded-host")
                or ""
            ).strip().lower()
            if host_raw:
                host_only = host_raw.split(",")[0].strip().split(":")[0].strip("[]")
                if host_only not in ("localhost", "127.0.0.1", "::1"):
                    return False
    except Exception:
        pass

    # 2. Common Streamlit Community Cloud & hosted PaaS/container indicators
    if os.path.exists("/mount/src"):
        return False
    for _cloud_env in (
        "STREAMLIT_SHARING_MODE",
        "IS_STREAMLIT_CLOUD",
        "STREAMLIT_CLOUD",
        "RENDER",
        "RAILWAY_ENVIRONMENT",
        "SPACE_ID",
        "FLY_APP_NAME",
        "DYNO",
        "K_SERVICE",
    ):
        if os.environ.get(_cloud_env):
            return False
    if str(os.environ.get("HOME", "")).strip() == "/home/appuser":
        return False

    # 3. Local dev checkout must have a .git directory
    return os.path.isdir(os.path.join(APP_DIR, ".git"))


def main() -> None:
    is_local_dev = _is_local_dev_environment()

    if is_local_dev:
        if "loaded_code_mtime" not in st.session_state:
            st.session_state["loaded_code_mtime"] = _get_project_code_mtime(APP_DIR)
        if "auto_rerun_enabled" not in st.session_state:
            st.session_state["auto_rerun_enabled"] = False

    _inject_global_styles()

    if st.session_state.get(UI_EXITED_KEY, False):
        render_safe_exit_screen(is_local_dev=is_local_dev)
        return

    if is_local_dev:
        _run_startup_github_check()

        if st.session_state.get("show_github_update_modal", False):
            if not st.session_state.get("github_update_beep_played", False):
                st.session_state["github_update_beep_played"] = True
                play_github_update_beep()
            _show_github_update_dialog()
        elif st.session_state.get("show_no_updates_banner", False):
            st.session_state["show_no_updates_banner"] = False
            _render_no_updates_banner()

    hdr_main_col, hdr_prev_col = st.columns([5.8, 1.2], gap="small", vertical_alignment="center")
    with hdr_main_col:
        st.markdown(
            """
            <div id="agr-root-header" class="agr-app-header">
                <span class="agr-designer-sig">Designer / Eng. Hesham Zayed.</span>
                <h1>📋 Petromaint Agreement and Work Orders {CSA}</h1>
                <p>Upload Agreement Excel (.xlsx) • Live Search &amp; Interactive Selection • AI Work Description Assistant • Professional RTL Excel Export &amp; Local W.O Manager</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with hdr_prev_col:
        _prev_open_now = bool(
            st.session_state.get("show_agr_excel_preview", False)
            and not st.session_state.get("agr_popup_select_mode", False)
        )
        if st.button(
            "👁️ Close Preview" if _prev_open_now else "👁️ Preview Agreement",
            key="agr_header_preview_btn",
            help="معاينة بنود ملف الإكسيل (Agreement) بنفس التنسيق والبحث والفلتر — للعرض فقط بدون اختيار",
            **_BTN_STRETCH_KWARGS,
        ):
            st.session_state["show_cost_plus_modal"] = False
            st.session_state["agr_popup_select_mode"] = False
            st.session_state["show_agr_excel_preview"] = not _prev_open_now
            st.rerun()

    if is_local_dev:
        _render_github_toolbar()

    render_agreement_wo_section()

    render_side_floating_toolbar(is_local_dev=is_local_dev)

    if is_local_dev and st.session_state.pop("gh_show_push_balloons", False):
        st.balloons()

    if is_local_dev:
        _render_live_code_watcher()


if __name__ == "__main__":
    main()
