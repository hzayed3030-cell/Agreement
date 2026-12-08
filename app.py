"""
Agreement & Work Order — Masonry & Plastering Works
====================================================
Standalone Multi-Agreement Streamlit Application
Run with:
    streamlit run app.py
"""

from __future__ import annotations

import html
import inspect
import math
import os
import sys
import time
from typing import Any, Dict

# Ensure project root is always first in sys.path regardless of working directory
APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

import streamlit as st

st.set_page_config(
    page_title="Agreements & Work Orders",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

from modules.agreement_wo import render_agreement_wo_section
from utils.github_sync import check_remote_updates, get_repo_info, pull_from_github, push_to_github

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
    """Apply clean dark-mode dashboard styling for Multi-Agreement, Work Order, and GitHub Code Updates."""
    st.markdown(
        """
        <style>
        html, body, [class*="css"] {
            font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;
        }
        .block-container {
            padding-top: 3.25rem;
            padding-bottom: 2.5rem;
            max-width: 1500px;
        }
        /* Collapse zero-height streamlit-local-storage helper iframes */
        div[data-testid="stElementContainer"]:has(iframe[title*="st_local_storage"]),
        div[data-testid="element-container"]:has(iframe[title*="st_local_storage"]) {
            position: absolute !important;
            width: 0 !important;
            height: 0 !important;
            min-height: 0 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: hidden !important;
            opacity: 0 !important;
            pointer-events: none !important;
        }
        /* Top GitHub Code Action Bar Buttons */
        .st-key-gh_btn_push button {
            background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
            color: #ffffff !important;
            border: 1px solid rgba(52, 211, 153, 0.75) !important;
            font-weight: 700 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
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
            box-shadow: 0 4px 14px rgba(2, 132, 199, 0.30) !important;
            transition: transform 0.12s ease, box-shadow 0.15s ease, filter 0.15s ease !important;
        }
        .st-key-gh_btn_pull button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 18px rgba(56, 189, 248, 0.42) !important;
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
        /* App Header */
        .agr-app-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            flex-wrap: wrap;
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
        .agr-app-header-main {
            flex: 1 1 560px;
            min-width: 0;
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
        .agr-app-credit {
            flex: 0 0 auto;
            margin-left: auto;
            padding: 8px 16px;
            border-radius: 10px;
            background: rgba(15, 23, 42, 0.62);
            border: 1px solid rgba(226, 232, 240, 0.55);
            box-shadow: 0 4px 14px rgba(248, 250, 252, 0.10);
            text-align: right;
            white-space: nowrap;
            font-family: "Georgia", "Palatino Linotype", "Book Antiqua", "Times New Roman", serif;
            font-style: italic;
            letter-spacing: 0.03em;
        }
        .agr-credit-prefix {
            color: #cbd5e1;
            font-size: 0.92rem;
            font-weight: 400;
        }
        .agr-credit-name {
            color: #ffffff;
            font-size: 1.05rem;
            font-weight: 700;
            margin-left: 4px;
            text-shadow: 0 1px 8px rgba(255, 255, 255, 0.28);
        }
        /* Startup GitHub Verification Screen */
        .gh-startup-wrap {
            min-height: 54vh;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            padding: 16px;
        }
        .gh-startup-wrap.is-prompt {
            min-height: 36vh;
            justify-content: flex-end;
            padding-bottom: 18px;
        }
        .gh-startup-card {
            width: min(840px, 94%);
            padding: 36px 42px;
            border-radius: 18px;
            text-align: center;
            direction: rtl;
            box-shadow: 0 18px 46px rgba(0, 0, 0, 0.48);
            position: relative;
            z-index: 10;
        }
        .gh-startup-card.is-green {
            background: linear-gradient(135deg, #065f46 0%, #059669 55%, #10b981 100%);
            border: 1.5px solid rgba(110, 231, 183, 0.85);
            box-shadow: 0 18px 46px rgba(16, 185, 129, 0.34);
        }
        .gh-startup-card.is-red {
            background: linear-gradient(135deg, #7f1d1d 0%, #b91c1c 55%, #dc2626 100%);
            border: 1.5px solid rgba(252, 165, 165, 0.85);
            box-shadow: 0 18px 46px rgba(220, 38, 38, 0.36);
        }
        .gh-startup-card.is-checking {
            background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
            border: 1.5px solid rgba(147, 197, 253, 0.55);
        }
        .gh-startup-card .gh-startup-title {
            margin: 0 !important;
            font-size: 2.05rem !important;
            font-weight: 800 !important;
            color: #ffffff !important;
            line-height: 1.45 !important;
            letter-spacing: 0.01em !important;
        }
        .gh-startup-card .gh-startup-sub {
            margin: 12px 0 0 0 !important;
            font-size: 1.35rem !important;
            font-weight: 600 !important;
            color: rgba(255, 255, 255, 0.92) !important;
            line-height: 1.5 !important;
        }
        .st-key-startup_btn_pull button {
            background: linear-gradient(135deg, #059669 0%, #10b981 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(110, 231, 183, 0.85) !important;
            font-size: 1.05rem !important;
            font-weight: 800 !important;
            border-radius: 12px !important;
            min-height: 48px !important;
            box-shadow: 0 8px 22px rgba(16, 185, 129, 0.35) !important;
            transition: transform 0.14s ease, filter 0.15s ease !important;
        }
        .st-key-startup_btn_pull button:hover {
            filter: brightness(1.08) !important;
            transform: translateY(-2px) !important;
        }
        .st-key-startup_btn_ignore button {
            background: linear-gradient(135deg, #334155 0%, #475569 100%) !important;
            color: #f8fafc !important;
            border: 1.5px solid rgba(148, 163, 184, 0.65) !important;
            font-size: 1.05rem !important;
            font-weight: 800 !important;
            border-radius: 12px !important;
            min-height: 48px !important;
            box-shadow: 0 8px 20px rgba(15, 23, 42, 0.35) !important;
            transition: transform 0.14s ease, filter 0.15s ease !important;
        }
        .st-key-startup_btn_ignore button:hover {
            filter: brightness(1.1) !important;
            transform: translateY(-2px) !important;
        }
        .st-key-startup_btn_retry button {
            background: linear-gradient(135deg, #0369a1 0%, #0284c7 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(56, 189, 248, 0.75) !important;
            font-size: 1.05rem !important;
            font-weight: 800 !important;
            border-radius: 12px !important;
            min-height: 48px !important;
        }
        /* Rockets & Fireworks Celebration Overlay */
        .gh-rockets-stage {
            position: fixed;
            inset: 0;
            width: 100vw;
            height: 100vh;
            pointer-events: none;
            overflow: hidden;
            z-index: 99999;
        }
        .gh-rocket {
            position: absolute;
            bottom: -70px;
            display: flex;
            flex-direction: column;
            align-items: center;
            opacity: 0;
            animation: ghRocketLaunch 1.3s cubic-bezier(0.18, 0.75, 0.32, 1) var(--delay) 2 forwards;
        }
        .gh-rocket-body {
            font-size: 2.3rem;
            line-height: 1;
            transform: rotate(-45deg);
            filter: drop-shadow(0 0 12px rgba(251, 191, 36, 0.95));
        }
        .gh-rocket-flame {
            width: 8px;
            height: 54px;
            margin-top: -4px;
            border-radius: 999px;
            background: linear-gradient(to bottom, #fef08a 0%, #fb923c 45%, rgba(239, 68, 68, 0) 100%);
            filter: blur(1px);
            box-shadow: 0 0 14px rgba(251, 146, 60, 0.9);
        }
        @keyframes ghRocketLaunch {
            0% { transform: translateY(0) scale(0.9); opacity: 0; }
            10% { opacity: 1; }
            72% { opacity: 1; }
            88% { transform: translateY(var(--rise)) scale(1.08); opacity: 0; }
            100% { transform: translateY(var(--rise)) scale(0.6); opacity: 0; }
        }
        .gh-burst {
            position: absolute;
            width: 0;
            height: 0;
        }
        .gh-burst-ring {
            position: absolute;
            width: 18px;
            height: 18px;
            margin-left: -9px;
            margin-top: -9px;
            border-radius: 50%;
            border: 3px solid var(--burst-color);
            opacity: 0;
            animation: ghBurstRing 1.3s ease-out var(--delay) 2 forwards;
        }
        @keyframes ghBurstRing {
            0%, 68% { transform: scale(0.1); opacity: 0; }
            74% { opacity: 0.95; }
            100% { transform: scale(7.5); opacity: 0; }
        }
        .gh-spark {
            position: absolute;
            width: 8px;
            height: 8px;
            margin-left: -4px;
            margin-top: -4px;
            border-radius: 50%;
            background: var(--spark-color);
            box-shadow: 0 0 10px var(--spark-color), 0 0 18px var(--spark-color);
            opacity: 0;
            animation: ghFireworkSpark 1.3s ease-out var(--delay) 2 forwards;
        }
        @keyframes ghFireworkSpark {
            0%, 68% { transform: translate(0, 0) scale(0.3); opacity: 0; }
            74% { opacity: 1; }
            92% { opacity: 1; }
            100% { transform: translate(var(--tx), var(--ty)) scale(0.15); opacity: 0; }
        }
        /* Centered Green Success Panel for GitHub Push / Pull */
        .gh-center-toast {
            position: fixed;
            top: 50%;
            left: 50%;
            transform: translate(-50%, -50%);
            z-index: 100000;
            width: min(640px, 90vw);
            padding: 24px 32px;
            border-radius: 16px;
            text-align: center;
            direction: rtl;
            background: linear-gradient(135deg, #065f46 0%, #059669 55%, #10b981 100%);
            border: 2px solid rgba(110, 231, 183, 0.9);
            box-shadow: 0 20px 55px rgba(16, 185, 129, 0.45), 0 0 0 1px rgba(255, 255, 255, 0.12);
            pointer-events: none;
            animation: ghCenterToastLife 3.8s ease forwards;
        }
        .gh-center-toast-title {
            margin: 0;
            font-size: 1.45rem;
            font-weight: 800;
            color: #ffffff;
            line-height: 1.45;
        }
        .gh-center-toast-sub {
            margin: 8px 0 0 0;
            font-size: 1.02rem;
            font-weight: 600;
            color: rgba(236, 253, 245, 0.95);
            line-height: 1.5;
        }
        @keyframes ghCenterToastLife {
            0% { opacity: 0; transform: translate(-50%, -46%) scale(0.95); visibility: visible; }
            10% { opacity: 1; transform: translate(-50%, -50%) scale(1); visibility: visible; }
            82% { opacity: 1; transform: translate(-50%, -50%) scale(1); visibility: visible; }
            100% { opacity: 0; transform: translate(-50%, -54%) scale(0.97); visibility: hidden; }
        }
        /* Persistent LocalStorage Status Pill */
        .ls-status-bar {
            display: flex;
            align-items: center;
            justify-content: space-between;
            flex-wrap: wrap;
            gap: 10px;
            padding: 8px 14px;
            border-radius: 10px;
            background: rgba(15, 23, 42, 0.82);
            border: 1px solid rgba(148, 163, 184, 0.28);
            margin-bottom: 10px;
            direction: rtl;
        }
        .ls-status-pill {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            padding: 4px 12px;
            border-radius: 999px;
            font-size: 0.86rem;
            font-weight: 800;
        }
        .ls-status-saved {
            background: rgba(16, 185, 129, 0.16);
            border: 1px solid rgba(52, 211, 153, 0.65);
            color: #6ee7b7;
        }
        .ls-status-checking {
            background: rgba(56, 189, 248, 0.15);
            border: 1px solid rgba(56, 189, 248, 0.55);
            color: #7dd3fc;
        }
        .ls-status-empty {
            background: rgba(100, 116, 139, 0.22);
            border: 1px solid rgba(148, 163, 184, 0.45);
            color: #cbd5e1;
        }
        .ls-meta-counts {
            font-size: 0.84rem;
            font-weight: 700;
            color: #94a3b8;
        }
        /* Full-Width Active Agreement Banner */
        .active-agr-banner {
            width: 100%;
            box-sizing: border-box;
            text-align: center;
            direction: rtl;
            margin: 10px 0 14px 0;
            padding: 16px 24px;
            border-radius: 12px;
            border: 2px solid #f97316;
            background: linear-gradient(135deg, rgba(15, 23, 42, 0.97) 0%, rgba(30, 58, 138, 0.56) 50%, rgba(194, 65, 12, 0.28) 100%);
            box-shadow: 0 10px 28px rgba(0, 0, 0, 0.42), inset 0 1px 0 rgba(255, 255, 255, 0.08);
        }
        .active-agr-banner-title {
            font-size: 1.38rem;
            font-weight: 800;
            color: #ffffff;
            letter-spacing: 0.01em;
            text-align: center;
            margin: 0;
            text-shadow: 0 2px 10px rgba(249, 115, 22, 0.35);
        }
        .active-agr-banner-title span.agr-name-highlight {
            color: #fb923c;
            font-weight: 900;
        }
        .active-agr-banner-sub {
            margin-top: 6px;
            font-size: 0.88rem;
            font-weight: 600;
            color: #cbd5e1;
            text-align: center;
        }
        /* Section Titles & Storage Hub */
        .agr-section-heading {
            direction: rtl;
            text-align: right;
            font-size: 1.08rem;
            font-weight: 900;
            color: #fbbf24;
            margin: 14px 0 8px 0;
            padding-bottom: 5px;
            border-bottom: 1.5px solid rgba(251, 191, 36, 0.32);
        }
        .storage-hub-banner {
            width: 100%;
            box-sizing: border-box;
            direction: rtl;
            text-align: right;
            padding: 12px 18px;
            margin: 20px 0 10px 0;
            border-radius: 10px;
            background: linear-gradient(135deg, rgba(15, 23, 42, 0.95) 0%, rgba(30, 41, 59, 0.92) 100%);
            border: 1.5px solid rgba(56, 189, 248, 0.55);
            color: #f8fafc;
        }
        .storage-hub-banner h3 {
            margin: 0;
            font-size: 1.12rem;
            font-weight: 900;
            color: #38bdf8;
        }
        .storage-hub-banner p {
            margin: 4px 0 0 0;
            font-size: 0.84rem;
            font-weight: 600;
            color: #cbd5e1;
        }
        .storage-level-badge {
            display: inline-block;
            padding: 3px 10px;
            border-radius: 6px;
            font-size: 0.82rem;
            font-weight: 800;
            margin-bottom: 6px;
        }
        .lvl-1-badge {
            background: rgba(16, 185, 129, 0.16);
            border: 1px solid rgba(52, 211, 153, 0.65);
            color: #6ee7b7;
        }
        .lvl-2-badge {
            background: rgba(56, 189, 248, 0.16);
            border: 1px solid rgba(56, 189, 248, 0.65);
            color: #7dd3fc;
        }
        .lvl-3-badge {
            background: rgba(249, 115, 22, 0.16);
            border: 1px solid rgba(251, 146, 60, 0.65);
            color: #fdba74;
        }
        /* Prominent Button Accent Helpers */
        .st-key-agr_toggle_add_btn button {
            background: linear-gradient(135deg, #ea580c 0%, #f97316 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(253, 186, 116, 0.78) !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
        }
        .st-key-agr_review_active_btn button {
            background: linear-gradient(135deg, #0369a1 0%, #0284c7 100%) !important;
            color: #ffffff !important;
            border: 1.5px solid rgba(56, 189, 248, 0.78) !important;
            font-weight: 800 !important;
            border-radius: 10px !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _clear_app_caches_after_pull() -> None:
    """Clear Streamlit caches after pulling code updates from GitHub (leaves browser LocalStorage data intact)."""
    st.cache_data.clear()


def _render_github_toolbar() -> None:
    """Render top-of-screen GitHub quick action buttons for source code updates: Push, Explore, and Pull."""
    repo_info = get_repo_info(APP_DIR)
    explore_url = repo_info.get("remote_url") or "https://github.com"

    col_push, col_explore, col_pull, col_status = st.columns(
        [1.15, 1.3, 1.15, 1.4],
        gap="small",
        vertical_alignment="center",
    )

    with col_push:
        push_clicked = st.button(
            "Update Git Hub",
            key="gh_btn_push",
            icon="⬆️",
            help="رفع فوري لتعديلات الكود إلى منصة GitHub (git add / commit / push)",
            **_BTN_STRETCH_KWARGS,
        )

    with col_explore:
        st.link_button(
            "تصفح Explore Git Hub",
            url=explore_url,
            key="gh_btn_explore",
            icon="🌐",
            help=f"فتح المستودع على منصة GitHub لمشاهدة تعديلات الكود: {explore_url}",
            **_LINK_STRETCH_KWARGS,
        )

    with col_pull:
        pull_clicked = st.button(
            "Pull from Git Hub",
            key="gh_btn_pull",
            icon="⬇️",
            help="سحب أحدث تحديثات الكود من منصة GitHub إلى النسخة المحلية (git pull)",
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
        with st.spinner("جارٍ رفع تعديلات الكود إلى GitHub..."):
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
            st.session_state["gh_celebration"] = {
                "kind": "push",
                "title": "🎈 تم الرفع بنجاح إلى منصة Git Hub ✅",
                "message": res.message,
            }
        st.rerun()

    if pull_clicked:
        with st.spinner("جارٍ سحب تحديثات الكود من GitHub..."):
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
            _clear_app_caches_after_pull()
            st.session_state["gh_celebration"] = {
                "kind": "pull",
                "title": "🚀 تم السحب بنجاح من منصة Git Hub ✅",
                "message": res.message,
            }
        st.rerun()

    celebration = st.session_state.pop("gh_celebration", None)
    if isinstance(celebration, dict) and celebration.get("kind") in ("push", "pull"):
        c_title = html.escape(str(celebration.get("title") or ""))
        c_msg = html.escape(str(celebration.get("message") or ""))
        toast_html = (
            '<div class="gh-center-toast">'
            f'<div class="gh-center-toast-title">{c_title}</div>'
            f'<div class="gh-center-toast-sub">{c_msg}</div>'
            '</div>'
        )
        if celebration["kind"] == "push":
            st.balloons()
            st.markdown(toast_html, unsafe_allow_html=True)
        else:
            st.markdown(_build_rockets_fireworks_html() + toast_html, unsafe_allow_html=True)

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


def _build_rockets_fireworks_html() -> str:
    """Build a full-viewport animated rockets & fireworks celebration overlay."""
    launches = [
        (13, 24, -76, 0.00, "#fde047"),
        (28, 19, -82, 0.18, "#34d399"),
        (44, 22, -78, 0.36, "#38bdf8"),
        (58, 18, -83, 0.10, "#f472b6"),
        (74, 25, -75, 0.28, "#fb923c"),
        (87, 20, -80, 0.44, "#a78bfa"),
    ]
    spark_palette = ["#fde047", "#34d399", "#38bdf8", "#f472b6", "#fb923c", "#ffffff"]
    parts = ['<div class="gh-rockets-stage" aria-hidden="true">']

    for idx, (left_pct, top_pct, rise_vh, delay_s, burst_color) in enumerate(launches):
        parts.append(
            f'<div class="gh-rocket" style="left:{left_pct}%; --rise:{rise_vh}vh; --delay:{delay_s:.2f}s;">'
            f'<div class="gh-rocket-body">🚀</div>'
            f'<div class="gh-rocket-flame"></div>'
            f'</div>'
        )
        sparks_html = [
            f'<div class="gh-burst-ring" style="--burst-color:{burst_color}; --delay:{delay_s:.2f}s;"></div>'
        ]
        num_sparks = 14
        for s_i in range(num_sparks):
            angle_rad = (2.0 * math.pi * s_i) / num_sparks
            dist_px = 95 if (s_i % 2 == 0) else 64
            tx = int(round(math.cos(angle_rad) * dist_px))
            ty = int(round(math.sin(angle_rad) * dist_px))
            s_color = spark_palette[(idx + s_i) % len(spark_palette)]
            sparks_html.append(
                f'<div class="gh-spark" style="--tx:{tx}px; --ty:{ty}px; '
                f'--spark-color:{s_color}; --delay:{delay_s:.2f}s;"></div>'
            )
        parts.append(
            f'<div class="gh-burst" style="left:{left_pct}%; top:{top_pct}%;">'
            + "".join(sparks_html)
            + "</div>"
        )

    parts.append("</div>")
    return "".join(parts)


def _run_startup_github_gate() -> bool:
    """
    On app startup, verify whether the local codebase is up-to-date with GitHub:
    - Up-to-date: show centered green banner ("لا يوجد تحديث في منصة Git Hub") then start app.
    - Outdated: show centered red banner ("يوجد تحديث في منصة Git Hub") with "تجاهل" & "اسحب التعديلات".
    Returns True when ready to render the main application.
    """
    state = st.session_state.get("startup_gh_state")
    if state == "ready":
        return True

    if state is None:
        splash = st.empty()
        splash.markdown(
            """
            <div class="gh-startup-wrap">
                <div class="gh-startup-card is-checking">
                    <div class="gh-startup-title">🔄 جارٍ التحقق من التحديثات في منصة Git Hub...</div>
                    <div class="gh-startup-sub">يرجى الانتظار لحظات</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        check = check_remote_updates(APP_DIR)
        st.session_state["startup_gh_check"] = check

        if check.get("ok") and not check.get("has_updates"):
            splash.markdown(
                """
                <div class="gh-startup-wrap">
                    <div class="gh-startup-card is-green">
                        <div class="gh-startup-title">✅ لا يوجد تحديث في منصة Git Hub</div>
                        <div class="gh-startup-sub">جارٍ تشغيل البرنامج الآن...</div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            time.sleep(3.0)
            splash.empty()
            st.session_state["startup_gh_state"] = "ready"
            return True

        splash.empty()
        if check.get("ok") and check.get("has_updates"):
            st.session_state["startup_gh_state"] = "update_prompt"
            state = "update_prompt"
        else:
            st.session_state["startup_gh_state"] = "check_error"
            state = "check_error"

    if state == "update_prompt":
        check = st.session_state.get("startup_gh_check") or {}
        behind_count = int(check.get("behind_count") or 0)
        branch = html.escape(str(check.get("branch") or "main"))
        sub_txt = (
            f"توجد {behind_count} تحديثات جديدة متاحة على الفرع ({branch})"
            if behind_count > 1
            else f"يوجد تحديث جديد متاح على الفرع ({branch})"
        )

        st.markdown(
            f"""
            <div class="gh-startup-wrap is-prompt">
                <div class="gh-startup-card is-red">
                    <div class="gh-startup-title">⚠️ يوجد تحديث في منصة Git Hub</div>
                    <div class="gh-startup-sub">{sub_txt}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        pull_err = st.session_state.get("startup_gh_pull_error")
        if isinstance(pull_err, dict) and pull_err.get("title"):
            _, err_col, _ = st.columns([1.8, 3.4, 1.8])
            with err_col:
                st.error(f"**{pull_err['title']}** — {pull_err.get('message', '')}", icon="❌")

        _, col_pull, col_ignore, _ = st.columns([2.0, 1.5, 1.5, 2.0], gap="medium")
        with col_pull:
            pull_now = st.button(
                "اسحب التعديلات",
                key="startup_btn_pull",
                icon="⬇️",
                **_BTN_STRETCH_KWARGS,
            )
        with col_ignore:
            ignore_now = st.button(
                "تجاهل",
                key="startup_btn_ignore",
                icon="⏭️",
                **_BTN_STRETCH_KWARGS,
            )

        if ignore_now:
            st.session_state.pop("startup_gh_pull_error", None)
            st.session_state["startup_gh_state"] = "ready"
            st.rerun()

        if pull_now:
            with st.spinner("جارٍ سحب التعديلات من منصة Git Hub..."):
                res = pull_from_github(APP_DIR)
            if res.ok:
                _clear_app_caches_after_pull()
                st.session_state.pop("startup_gh_pull_error", None)
                st.session_state["startup_gh_pull_result"] = {
                    "title": res.title,
                    "message": res.message,
                    "commit_hash": res.commit_hash,
                }
                st.session_state["startup_gh_state"] = "pull_success"
                st.rerun()
            else:
                st.session_state["startup_gh_pull_error"] = {
                    "title": res.title,
                    "message": res.message,
                    "details": res.details,
                }
                st.rerun()

        return False

    if state == "pull_success":
        pull_info = st.session_state.get("startup_gh_pull_result") or {}
        detail_msg = html.escape(str(pull_info.get("message") or "تم تحديث النسخة المحلية بنجاح."))
        card_html = (
            '<div class="gh-startup-wrap">'
            '<div class="gh-startup-card is-green">'
            '<div class="gh-startup-title">🚀 تم سحب التعديلات بنجاح من منصة Git Hub 🎉</div>'
            f'<div class="gh-startup-sub">{detail_msg}</div>'
            '<div class="gh-startup-sub">جارٍ تشغيل البرنامج بأحدث نسخة...</div>'
            '</div>'
            '</div>'
        )
        splash = st.empty()
        splash.markdown(
            _build_rockets_fireworks_html() + card_html,
            unsafe_allow_html=True,
        )
        time.sleep(3.0)
        splash.empty()
        st.session_state["startup_gh_state"] = "ready"
        st.rerun()
        return False

    if state == "check_error":
        check = st.session_state.get("startup_gh_check") or {}
        err_msg = html.escape(str(check.get("error") or "تعذر الاتصال بمنصة Git Hub."))
        st.markdown(
            f"""
            <div class="gh-startup-wrap is-prompt">
                <div class="gh-startup-card is-red">
                    <div class="gh-startup-title">⚠️ تعذر التحقق من تحديثات منصة Git Hub</div>
                    <div class="gh-startup-sub">{err_msg}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        _, col_retry, col_ignore, _ = st.columns([2.0, 1.5, 1.5, 2.0], gap="medium")
        with col_retry:
            if st.button("إعادة المحاولة", key="startup_btn_retry", icon="🔄", **_BTN_STRETCH_KWARGS):
                st.session_state.pop("startup_gh_state", None)
                st.rerun()
        with col_ignore:
            if st.button("تجاهل", key="startup_btn_ignore", icon="⏭️", **_BTN_STRETCH_KWARGS):
                st.session_state["startup_gh_state"] = "ready"
                st.rerun()
        return False

    return True


def main() -> None:
    _inject_global_styles()

    if not _run_startup_github_gate():
        return

    st.markdown(
        """
        <div class="agr-app-header">
            <div class="agr-app-header-main">
                <h1>📋 Agreements &amp; Work Orders</h1>
                <p>Multi-Agreement Management • Persistent Browser LocalStorage • Smart JSON Backup &amp; Merge • Print-Ready RTL Excel Export</p>
            </div>
            <div class="agr-app-credit">
                <span class="agr-credit-prefix">Designed by /</span>
                <span class="agr-credit-name">Eng. Hesham Zayed</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _render_github_toolbar()
    st.markdown('<div style="height: 8px;"></div>', unsafe_allow_html=True)

    render_agreement_wo_section()


if __name__ == "__main__":
    main()
