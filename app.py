"""
Agreement & Work Order — Masonry & Plastering Works
====================================================
Standalone Streamlit Application
Run with:
    streamlit run app.py
"""

from __future__ import annotations

import os
import sys

# Ensure project root is always first in sys.path regardless of working directory
APP_DIR = os.path.dirname(os.path.abspath(__file__))
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

import streamlit as st

st.set_page_config(
    page_title="Agreement & Work Order — Masonry & Plastering Works",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

from modules.agreement_wo import render_agreement_wo_section


def _inject_global_styles() -> None:
    """Apply clean dark-mode dashboard styling matching the Agreement & W.O interface."""
    st.markdown(
        """
        <style>
        html, body, [class*="css"] {
            font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;
        }
        .block-container {
            padding-top: 1.25rem;
            padding-bottom: 2rem;
            max-width: 1500px;
        }
        .agr-app-header {
            background: linear-gradient(135deg, rgba(15, 23, 42, 0.96) 0%, rgba(30, 58, 138, 0.42) 55%, rgba(234, 88, 12, 0.22) 100%);
            border: 1.5px solid rgba(251, 146, 60, 0.55);
            border-radius: 12px;
            padding: 14px 20px;
            margin-bottom: 16px;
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
        </style>
        """,
        unsafe_allow_html=True,
    )


def main() -> None:
    _inject_global_styles()

    st.markdown(
        """
        <div class="agr-app-header">
            <h1>📋 Agreement &amp; Work Order — Masonry &amp; Plastering Works</h1>
            <p>Upload Agreement Excel (.xlsx) • Live Search &amp; Interactive Selection • AI Work Description Assistant • Professional RTL Excel Export &amp; W.O History</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    render_agreement_wo_section()


if __name__ == "__main__":
    main()
