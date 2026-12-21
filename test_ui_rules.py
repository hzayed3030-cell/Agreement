import html
import streamlit as st

st.set_page_config(
    page_title="معاينة واختبار قواعد الواجهة",
    page_icon=":material/rule:",
    layout="centered",
)

# -----------------------------------------------------------------------------
# Session State Initialization
# -----------------------------------------------------------------------------
if "pending_success_msg" not in st.session_state:
    st.session_state.pending_success_msg = None
if "success_nonce" not in st.session_state:
    st.session_state.success_nonce = 0
if "rule05_active" not in st.session_state:
    st.session_state.rule05_active = False
if "sound_nonce" not in st.session_state:
    st.session_state.sound_nonce = 0

# -----------------------------------------------------------------------------
# Global RTL & Targeted Styling (per ui_rules.md specifications)
# -----------------------------------------------------------------------------
rule05_bg = "#2E7D32" if st.session_state.rule05_active else "#C62828"
rule05_hover = "#1B5E20" if st.session_state.rule05_active else "#B71C1C"

st.html(
    f"""
    <style>
        .stApp, [data-testid="stDialog"] {{
            direction: rtl;
            text-align: right;
        }}
        .stApp p, .stApp h1, .stApp h2, .stApp h3, .stApp li,
        [data-testid="stDialog"] p, [data-testid="stDialog"] h1,
        [data-testid="stDialog"] h2, [data-testid="stDialog"] h3 {{
            text-align: right;
        }}

        /* RULE_02: Cancel button (Neutral Gray) */
        .st-key-btn_cancel_delete button {{
            background-color: #616161 !important;
            color: #FFFFFF !important;
            border: 1px solid #616161 !important;
            font-weight: 700 !important;
        }}
        .st-key-btn_cancel_delete button:hover {{
            background-color: #424242 !important;
            border-color: #424242 !important;
        }}

        /* RULE_02: Confirm Delete button (High-Visibility Red #C62828) */
        .st-key-btn_confirm_delete button {{
            background-color: #C62828 !important;
            color: #FFFFFF !important;
            border: 1px solid #C62828 !important;
            font-weight: 700 !important;
        }}
        .st-key-btn_confirm_delete button:hover {{
            background-color: #B71C1C !important;
            border-color: #B71C1C !important;
        }}

        /* RULE_04: Unified Global Dropdown Styling (Warm Amber Gold) */
        [data-testid="stSelectbox"] [data-testid="stWidgetLabel"] p,
        [data-testid="stSelectbox"] > label {{
            color: #FBBF24 !important;
            font-weight: 800 !important;
        }}
        [data-testid="stSelectbox"] div:has(> input[role="combobox"]),
        [data-testid="stSelectbox"] div[data-baseweb="select"] > div {{
            background: #FEF3C7 !important;
            background-color: #FEF3C7 !important;
            border: 2px solid #D97706 !important;
            border-radius: 9px !important;
            box-shadow: 0 0 0 2px rgba(217, 119, 6, 0.22) !important;
            color: #1E293B !important;
            font-weight: 700 !important;
            transition: border-color 0.16s ease, box-shadow 0.16s ease !important;
        }}
        [data-testid="stSelectbox"] div:has(> input[role="combobox"])[data-focus-within],
        [data-testid="stSelectbox"] div:has(> input[role="combobox"]):focus-within,
        [data-testid="stSelectbox"] div[data-baseweb="select"] > div:focus-within {{
            border-color: #B45309 !important;
            box-shadow: 0 0 0 3px rgba(217, 119, 6, 0.36) !important;
        }}
        [data-testid="stSelectbox"] input,
        [data-testid="stSelectbox"] input[role="combobox"],
        [data-testid="stSelectbox"] div[data-baseweb="select"] span,
        [data-testid="stSelectbox"] div[data-baseweb="select"] input,
        [data-testid="stSelectbox"] div[data-baseweb="select"] div {{
            color: #1E293B !important;
            -webkit-text-fill-color: #1E293B !important;
            caret-color: #B45309 !important;
            font-weight: 700 !important;
            background: transparent !important;
        }}
        [data-testid="stSelectbox"] svg,
        [data-testid="stSelectbox"] div[data-baseweb="select"] svg {{
            color: #B45309 !important;
            fill: #B45309 !important;
        }}
        [data-testid="stSelectboxVirtualDropdown"],
        div[data-baseweb="popover"] ul[role="listbox"],
        div[data-baseweb="popover"] [data-baseweb="menu"] {{
            background: #FEF3C7 !important;
            background-color: #FEF3C7 !important;
            border: 2px solid #D97706 !important;
            border-radius: 9px !important;
            box-shadow: 0 12px 28px rgba(180, 83, 9, 0.28) !important;
        }}
        [data-testid="stSelectboxVirtualDropdown"] [role="option"],
        [data-testid="stSelectboxVirtualDropdown"] [role="option"] *,
        div[data-baseweb="popover"] li[role="option"],
        div[data-baseweb="popover"] li[role="option"] * {{
            background: #FEF3C7 !important;
            background-color: #FEF3C7 !important;
            color: #451A03 !important;
            -webkit-text-fill-color: #451A03 !important;
            font-weight: 700 !important;
        }}
        [data-testid="stSelectboxVirtualDropdown"] [role="option"]:hover,
        [data-testid="stSelectboxVirtualDropdown"] [role="option"]:hover *,
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][data-focused="true"],
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][data-focused="true"] *,
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][aria-selected="true"],
        [data-testid="stSelectboxVirtualDropdown"] [role="option"][aria-selected="true"] *,
        div[data-baseweb="popover"] li[role="option"]:hover,
        div[data-baseweb="popover"] li[role="option"]:hover *,
        div[data-baseweb="popover"] li[role="option"][aria-selected="true"],
        div[data-baseweb="popover"] li[role="option"][aria-selected="true"] * {{
            background: #FDE68A !important;
            background-color: #FDE68A !important;
            color: #1E293B !important;
            -webkit-text-fill-color: #1E293B !important;
            font-weight: 800 !important;
        }}

        /* RULE_05: Dynamic Action Button State (Starts Red #C62828 -> Turns Green #2E7D32) */
        .st-key-btn_rule_05 button {{
            background-color: {rule05_bg} !important;
            color: #FFFFFF !important;
            border: 1px solid {rule05_bg} !important;
            font-weight: 700 !important;
            transition: background-color 0.25s ease, border-color 0.25s ease;
        }}
        .st-key-btn_rule_05 button:hover {{
            background-color: {rule05_hover} !important;
            border-color: {rule05_hover} !important;
        }}

        /* RULE_07: Collapsible Section / Expander Styling (Crisp White Header) */
        .st-key-demo_rule_07_exp[data-testid="stExpander"],
        .st-key-demo_rule_07_exp [data-testid="stExpander"] {{
            border: 2px solid #cbd5e1 !important;
            border-radius: 10px !important;
            overflow: hidden !important;
        }}
        .st-key-demo_rule_07_exp[data-testid="stExpander"] details:not([open]),
        .st-key-demo_rule_07_exp [data-testid="stExpander"] details:not([open]) {{
            background: #ffffff !important;
            background-color: #ffffff !important;
        }}
        .st-key-demo_rule_07_exp[data-testid="stExpander"] summary,
        .st-key-demo_rule_07_exp [data-testid="stExpander"] summary {{
            background: #ffffff !important;
            background-color: #ffffff !important;
            color: #000000 !important;
            font-weight: 900 !important;
            font-size: 1.02rem !important;
            line-height: 1.2 !important;
            min-height: 0 !important;
            height: auto !important;
            padding: 0.28rem 0.85rem !important;
            border-radius: 8px !important;
        }}
        .st-key-demo_rule_07_exp[data-testid="stExpander"] details[open] > summary,
        .st-key-demo_rule_07_exp [data-testid="stExpander"] details[open] > summary {{
            border-bottom: 1.5px solid #cbd5e1 !important;
            border-radius: 8px 8px 0 0 !important;
        }}
        .st-key-demo_rule_07_exp[data-testid="stExpander"] summary:hover,
        .st-key-demo_rule_07_exp [data-testid="stExpander"] summary:hover {{
            background: #f1f5f9 !important;
            background-color: #f1f5f9 !important;
            color: #000000 !important;
        }}
        .st-key-demo_rule_07_exp[data-testid="stExpander"] summary p,
        .st-key-demo_rule_07_exp[data-testid="stExpander"] summary span,
        .st-key-demo_rule_07_exp[data-testid="stExpander"] summary div,
        .st-key-demo_rule_07_exp [data-testid="stExpander"] summary p,
        .st-key-demo_rule_07_exp [data-testid="stExpander"] summary span,
        .st-key-demo_rule_07_exp [data-testid="stExpander"] summary div {{
            color: #000000 !important;
            font-weight: 900 !important;
            font-size: 1.02rem !important;
            line-height: 1.2 !important;
            margin: 0 !important;
            padding: 0 !important;
        }}
        .st-key-demo_rule_07_exp[data-testid="stExpander"] summary svg,
        .st-key-demo_rule_07_exp [data-testid="stExpander"] summary svg {{
            color: #000000 !important;
            fill: #000000 !important;
        }}
        .st-key-demo_rule_07_body {{
            background: rgba(15, 23, 42, 0.52) !important;
            border: 1.5px solid rgba(96, 165, 250, 0.35) !important;
            border-radius: 12px !important;
            padding: 0.75rem 0.95rem 0.85rem 0.95rem !important;
            margin-top: 0.25rem !important;
        }}
    </style>
    """
)


# -----------------------------------------------------------------------------
# Audio Helper (Web Audio API — Calm Success Chime & Clear Delete/Warning Beeps)
# -----------------------------------------------------------------------------
def play_sound(kind: str) -> None:
    st.session_state.sound_nonce += 1
    nonce = st.session_state.sound_nonce

    if kind == "success":
        # Calm, gentle ascending major chime (C5 -> E5 -> G5)
        notes_js = """
            playNote(ctx, 523.25, now, 0.14, 0.18, 'sine');
            playNote(ctx, 659.25, now + 0.11, 0.16, 0.20, 'sine');
            playNote(ctx, 783.99, now + 0.22, 0.28, 0.18, 'sine');
        """
    elif kind == "delete":
        # Distinct two-pulse warning beep for destructive action
        notes_js = """
            playNote(ctx, 560, now, 0.12, 0.26, 'triangle');
            playNote(ctx, 410, now + 0.16, 0.18, 0.26, 'triangle');
        """
    else:
        # Clear warning alert beep (three quick crisp pulses)
        notes_js = """
            playNote(ctx, 640, now, 0.11, 0.28, 'triangle');
            playNote(ctx, 500, now + 0.14, 0.11, 0.28, 'triangle');
            playNote(ctx, 640, now + 0.28, 0.16, 0.26, 'triangle');
        """

    st.html(
        f"""
        <!-- sound-{kind}-{nonce} -->
        <script>
            (function() {{
                function playNote(ctx, freq, startTime, duration, volume, wave) {{
                    var osc = ctx.createOscillator();
                    var gain = ctx.createGain();
                    osc.type = wave || 'sine';
                    osc.frequency.setValueAtTime(freq, startTime);
                    gain.gain.setValueAtTime(0.0001, startTime);
                    gain.gain.linearRampToValueAtTime(volume, startTime + 0.015);
                    gain.gain.exponentialRampToValueAtTime(0.0001, startTime + duration);
                    osc.connect(gain);
                    gain.connect(ctx.destination);
                    osc.start(startTime);
                    osc.stop(startTime + duration + 0.02);
                }}

                function trigger() {{
                    try {{
                        var AudioCtx = window.AudioContext || window.webkitAudioContext;
                        if (!AudioCtx) return;
                        window.__uiRulesAudioCtx = window.__uiRulesAudioCtx || new AudioCtx();
                        var ctx = window.__uiRulesAudioCtx;
                        var startPlayback = function() {{
                            var now = ctx.currentTime + 0.02;
                            {notes_js}
                        }};
                        if (ctx.state === 'suspended') {{
                            ctx.resume().then(startPlayback).catch(function() {{}});
                        }} else {{
                            startPlayback();
                        }}
                    }} catch (e) {{}}
                }}
                trigger();
            }})();
        </script>
        """,
        unsafe_allow_javascript=True,
    )


# -----------------------------------------------------------------------------
# RULE_01: Success Message Renderer (Centered Green Overlay, Auto-Dismiss 2.5s)
# -----------------------------------------------------------------------------
def trigger_success_message(message: str) -> None:
    st.session_state.pending_success_msg = message
    st.session_state.success_nonce += 1


def render_pending_success_message() -> None:
    message = st.session_state.pending_success_msg
    if not message:
        return

    nonce = st.session_state.success_nonce
    safe_msg = html.escape(message)
    overlay_id = f"rule01-success-overlay-{nonce}"
    st.session_state.pending_success_msg = None

    play_sound("success")

    st.html(
        f"""
        <div id="{overlay_id}" style="
            position: fixed;
            inset: 0;
            display: flex;
            align-items: center;
            justify-content: center;
            background: rgba(0, 0, 0, 0.25);
            z-index: 999999;
            direction: rtl;
            transition: opacity 0.3s ease;
        ">
            <div style="
                background-color: #2E7D32;
                color: #FFFFFF;
                padding: 20px 28px;
                border-radius: 12px;
                box-shadow: 0 12px 32px rgba(0, 0, 0, 0.32);
                display: flex;
                align-items: center;
                gap: 14px;
                max-width: 90vw;
                min-width: 300px;
                font-size: 1.08rem;
                font-weight: 700;
            ">
                <span style="
                    display: inline-flex;
                    align-items: center;
                    justify-content: center;
                    width: 34px;
                    height: 34px;
                    border-radius: 50%;
                    background: rgba(255, 255, 255, 0.2);
                    font-size: 1.25rem;
                    flex-shrink: 0;
                ">&#10003;</span>
                <span style="flex: 1;">{safe_msg}</span>
                <button type="button" onclick="
                    var el = document.getElementById('{overlay_id}');
                    if (el) el.remove();
                " aria-label="إغلاق" style="
                    background: transparent;
                    border: none;
                    color: #FFFFFF;
                    font-size: 1.35rem;
                    font-weight: 700;
                    cursor: pointer;
                    line-height: 1;
                    padding: 2px 6px;
                ">&times;</button>
            </div>
        </div>
        <script>
            (function() {{
                var el = document.getElementById('{overlay_id}');
                if (!el) return;
                setTimeout(function() {{
                    el.style.opacity = '0';
                    setTimeout(function() {{
                        if (el && el.parentNode) el.parentNode.removeChild(el);
                    }}, 300);
                }}, 2500);
            }})();
        </script>
        """,
        unsafe_allow_javascript=True,
    )


# -----------------------------------------------------------------------------
# RULE_02: Blocking Delete Confirmation Modal with Subtle Warning Beep
# -----------------------------------------------------------------------------
@st.dialog("تأكيد الحذف", dismissible=False, icon=":material/warning:")
def show_delete_confirmation_modal(item_name: str) -> None:
    play_sound("delete")

    # Style the delete confirmation panel with a high-visibility red background
    st.html(
        """
        <style>
            [data-testid="stDialog"] [role="dialog"] {
                background-color: #C62828 !important;
                color: #FFFFFF !important;
                border: 2px solid #8E0000 !important;
                border-radius: 14px !important;
                box-shadow: 0 16px 40px rgba(139, 0, 0, 0.45) !important;
            }
            [data-testid="stDialog"] [role="dialog"] h1,
            [data-testid="stDialog"] [role="dialog"] h2,
            [data-testid="stDialog"] [role="dialog"] h3,
            [data-testid="stDialog"] [role="dialog"] p,
            [data-testid="stDialog"] [role="dialog"] span,
            [data-testid="stDialog"] [role="dialog"] strong,
            [data-testid="stDialog"] [role="dialog"] [data-testid="stDialogHeader"] {
                color: #FFFFFF !important;
            }
            .st-key-btn_cancel_delete button {
                background-color: #616161 !important;
                color: #FFFFFF !important;
                border: 1.5px solid rgba(255, 255, 255, 0.45) !important;
                font-weight: 700 !important;
            }
            .st-key-btn_cancel_delete button:hover {
                background-color: #424242 !important;
                border-color: #FFFFFF !important;
            }
            .st-key-btn_confirm_delete button {
                background-color: #8E0000 !important;
                color: #FFFFFF !important;
                border: 2px solid #FFFFFF !important;
                font-weight: 700 !important;
            }
            .st-key-btn_confirm_delete button:hover {
                background-color: #6A0000 !important;
                border-color: #FFFFFF !important;
            }
        </style>
        """
    )

    st.markdown(f"هل أنت متأكد من رغبتك في حذف العنصر التالي؟\n\n**{item_name}**")
    st.html(
        """
        <div style="
            background-color: rgba(0, 0, 0, 0.22);
            border-right: 4px solid #FFFFFF;
            border-radius: 8px;
            padding: 12px 14px;
            color: #FFFFFF;
            font-weight: 600;
            margin: 10px 0 16px 0;
            direction: rtl;
            text-align: right;
        ">
            تحذير: هذا الإجراء نهائي ولا يمكن التراجع عنه بعد التنفيذ.
        </div>
        """
    )

    col_cancel, col_confirm = st.columns(2)
    with col_cancel:
        if st.button("إلغاء", key="btn_cancel_delete", width="stretch"):
            st.rerun()
    with col_confirm:
        if st.button("تأكيد الحذف", key="btn_confirm_delete", width="stretch"):
            trigger_success_message(f'تم حذف "{item_name}" بنجاح')
            st.rerun()


# -----------------------------------------------------------------------------
# RULE_03: Validation & Warning Alert Modal
# -----------------------------------------------------------------------------
@st.dialog("تنبيه تحقق من البيانات", icon=":material/error:")
def show_validation_warning_modal() -> None:
    play_sound("warning")

    st.html(
        """
        <style>
            [data-testid="stDialog"] [role="dialog"] {
                background-color: #C62828 !important;
                color: #FFFFFF !important;
                border: 2px solid #8E0000 !important;
                border-radius: 14px !important;
                box-shadow: 0 16px 40px rgba(139, 0, 0, 0.45) !important;
            }
            [data-testid="stDialog"] [role="dialog"] h1,
            [data-testid="stDialog"] [role="dialog"] h2,
            [data-testid="stDialog"] [role="dialog"] h3,
            [data-testid="stDialog"] [role="dialog"] p,
            [data-testid="stDialog"] [role="dialog"] span,
            [data-testid="stDialog"] [role="dialog"] strong,
            [data-testid="stDialog"] [role="dialog"] [data-testid="stDialogHeader"] {
                color: #FFFFFF !important;
            }
            .st-key-btn_close_warning button {
                background-color: #8E0000 !important;
                color: #FFFFFF !important;
                border: 2px solid #FFFFFF !important;
                font-weight: 700 !important;
            }
            .st-key-btn_close_warning button:hover {
                background-color: #6A0000 !important;
                border-color: #FFFFFF !important;
            }
        </style>
        <div style="
            background-color: rgba(0, 0, 0, 0.22);
            border-right: 4px solid #FFFFFF;
            border-radius: 8px;
            padding: 16px 18px;
            color: #FFFFFF;
            direction: rtl;
            text-align: right;
            line-height: 1.7;
        ">
            <div style="font-weight: 700; color: #FFFFFF; font-size: 1.05rem; margin-bottom: 8px;">
                تعذّر إكمال العملية بسبب أخطاء في الإدخال:
            </div>
            <ul style="margin: 0; padding-right: 20px;">
                <li>الحقل المطلوب <strong>«اسم العميل»</strong> فارغ — يرجى إدخال الاسم قبل الحفظ.</li>
                <li>رقم الاتفاقية <strong>#2026-041</strong> مسجّل مسبقاً — يرجى استخدام رقم غير مكرر.</li>
                <li>صيغة حقل <strong>«تاريخ الانتهاء»</strong> غير مطابقة — يرجى الإدخال بصيغة <code style="background: rgba(255,255,255,0.2); color: #FFFFFF; padding: 1px 6px; border-radius: 4px;">YYYY-MM-DD</code>.</li>
            </ul>
        </div>
        """
    )
    st.write("")
    if st.button("إغلاق", key="btn_close_warning", width="stretch"):
        st.rerun()


# -----------------------------------------------------------------------------
# Main Page Layout
# -----------------------------------------------------------------------------
render_pending_success_message()

st.title("معاينة واختبار قواعد الواجهة (UI Rules Simulation)")
st.caption("صفحة محاكاة معزولة لاختبار وتجربة كل قاعدة من قواعد الواجهة بشكل مستقل.")

# RULE_01 Card
with st.container(border=True):
    col_desc, col_btn = st.columns([2, 1], vertical_alignment="center")
    with col_desc:
        st.subheader("RULE_01: رسالة النجاح (Success Message)")
        st.write(
            "تظهر رسالة خضراء واضحة (#2E7D32) في منتصف الشاشة بنص أبيض عريض وعلامة صح "
            "مع صافرة نجاح بنغمة هادئة، وتختفي تلقائياً بعد 2.5 ثانية أو عبر زر الإغلاق."
        )
    with col_btn:
        if st.button("تجربة RULE_01 (رسالة النجاح)", key="btn_rule_01", width="stretch"):
            trigger_success_message("تم حفظ التعديلات بنجاح")
            st.rerun()

# RULE_02 Card
with st.container(border=True):
    col_desc, col_btn = st.columns([2, 1], vertical_alignment="center")
    with col_desc:
        st.subheader("RULE_02: تأكيد الحذف (Delete Confirmation)")
        st.write(
            "تفتح نافذة تأكيد مركزية مع تنبيه صوتي خفيف واسم العنصر المراد حذفه وزرَي "
            "«إلغاء» (رمادي) و«تأكيد الحذف» (أحمر #C62828)، ثم تُظهر رسالة النجاح (RULE_01) تلقائياً."
        )
    with col_btn:
        if st.button("تجربة RULE_02 (تأكيد الحذف)", key="btn_rule_02", width="stretch"):
            show_delete_confirmation_modal("اتفاقية توريد رقم #2026-041")

# RULE_03 Card
with st.container(border=True):
    col_desc, col_btn = st.columns([2, 1], vertical_alignment="center")
    with col_desc:
        st.subheader("RULE_03: التحذير والتحقق (Validation & Warning Alerts)")
        st.write(
            "تعرض نافذة تنبيه حمراء واضحة مع صافرة تحذيرية وتعليمات عربية دقيقة "
            "لتصحيح الحقول الناقصة أو المكررة أو غير المطابقة، مع زر «إغلاق»."
        )
    with col_btn:
        if st.button("تجربة RULE_03 (التحذير)", key="btn_rule_03", width="stretch"):
            show_validation_warning_modal()

# RULE_04 Card (Unified Global Dropdown Styling)
with st.container(border=True):
    st.subheader("RULE_04: تنسيق القوائم المنسدلة الموحد (Warm Amber Gold)")
    st.write(
        "تنسيق موحد لجميع القوائم المنسدلة (`st.selectbox`): خلفية كهرمانية `#FEF3C7`، "
        "إطار `#D97706`، عنوان `#FBBF24`، نص `#1E293B`، وخلفية `#FDE68A` عند التمرير أو التحديد."
    )
    selected_demo = st.selectbox(
        "تجربة RULE_04 (اختر مشروعاً من القائمة المنسدلة)",
        options=[
            "مشروع اتفاقية توريد #2026-041",
            "مشروع صيانة الموقع الشمالي #2026-042",
            "مشروع التوسعة الجديدة #2026-043",
        ],
        key="demo_rule_04_select",
    )
    st.caption(f"الاختيار الحالي: {selected_demo}")

# RULE_05 Card (Action Button State)
with st.container(border=True):
    col_desc, col_btn = st.columns([2, 1], vertical_alignment="center")
    with col_desc:
        st.subheader("RULE_05: حالة أزرار التنفيذ (Action Button State)")
        status_text = "تم التنفيذ (أخضر #2E7D32)" if st.session_state.rule05_active else "قبل التنفيذ (أحمر #C62828)"
        st.write(
            "يبدأ زر التنفيذ الرئيسي باللون الأحمر قبل التنفيذ ويتحول إلى اللون الأخضر فور إتمام العملية بنجاح "
            f"(اضغط مجدداً لإعادة الاختبار). **الحالة الحالية:** {status_text}"
        )
    with col_btn:
        if st.button("تجربة RULE_05 (حالة الأزرار)", key="btn_rule_05", width="stretch"):
            st.session_state.rule05_active = not st.session_state.rule05_active
            st.rerun()

# RULE_06 Card (Standard Styled Data Table — Work Order Package Theme)
with st.container(border=True):
    st.subheader("RULE_06: تنسيق الجداول الموحد (Work Order Package Theme)")
    st.write(
        "معاينة حية لتنسيق الجداول الموحد (إطار أزرق ملكي بحد ذهبي `#f59e0b`، خلفية كحلية `#0f172a` "
        "بإطار أخضر `#28a745`، عناوين برتقالية `#fb923c` وعمود الإجمالي أخضر `#86efac`)."
    )
    st.html(
        """
        <div dir="ltr" style="
            background: linear-gradient(155deg, #172554 0%, #1e3a8a 46%, #0f172a 100%);
            border: 2.5px solid #f59e0b;
            border-radius: 16px;
            padding: 14px 16px;
            box-shadow: 0 12px 30px rgba(30, 58, 138, 0.45), inset 0 1px 0 rgba(251, 191, 36, 0.30);
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        ">
            <div style="
                padding: 8px 12px;
                margin-bottom: 10px;
                border-radius: 10px;
                background: linear-gradient(90deg, rgba(245, 158, 11, 0.22) 0%, rgba(56, 189, 248, 0.18) 100%);
                border: 1.5px solid rgba(251, 191, 36, 0.55);
                color: #fef3c7;
                font-size: 0.90rem;
                font-weight: 900;
                display: flex;
                justify-content: space-between;
                align-items: center;
            ">
                <span>🧾 Sample Package — Styled Data Table (RULE_06)</span>
                <span style="font-size: 0.75rem; color: #cbd5e1; font-weight: 700;">Unified Theme Preview</span>
            </div>
            <div style="
                border: 2px solid #28a745;
                border-radius: 10px;
                background: #0f172a;
                overflow: hidden;
            ">
                <table style="width: 100%; border-collapse: collapse; background: #0f172a; direction: ltr;">
                    <thead>
                        <tr>
                            <th style="padding: 7px 6px; font-size: 0.72rem; font-weight: 900; text-align: center; background: linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%); color: #fb923c; border-bottom: 2px solid #28a745; border-right: 1px solid rgba(148, 163, 184, 0.28);">#</th>
                            <th style="padding: 7px 6px; font-size: 0.72rem; font-weight: 900; text-align: center; background: linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%); color: #fb923c; border-bottom: 2px solid #28a745; border-right: 1px solid rgba(148, 163, 184, 0.28);">Item Code</th>
                            <th style="padding: 7px 6px; font-size: 0.72rem; font-weight: 900; text-align: center; background: linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%); color: #fb923c; border-bottom: 2px solid #28a745; border-right: 1px solid rgba(148, 163, 184, 0.28);">Description</th>
                            <th style="padding: 7px 6px; font-size: 0.72rem; font-weight: 900; text-align: center; background: linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%); color: #fb923c; border-bottom: 2px solid #28a745; border-right: 1px solid rgba(148, 163, 184, 0.28);">Unit</th>
                            <th style="padding: 7px 6px; font-size: 0.72rem; font-weight: 900; text-align: center; background: linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%); color: #fb923c; border-bottom: 2px solid #28a745; border-right: 1px solid rgba(148, 163, 184, 0.28);">Unit Rate</th>
                            <th style="padding: 7px 6px; font-size: 0.72rem; font-weight: 900; text-align: center; background: linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%); color: #fb923c; border-bottom: 2px solid #28a745; border-right: 1px solid rgba(148, 163, 184, 0.28);">Qty</th>
                            <th style="padding: 7px 6px; font-size: 0.72rem; font-weight: 900; text-align: center; background: linear-gradient(180deg, rgba(21, 128, 61, 0.50) 0%, rgba(22, 163, 74, 0.26) 100%); color: #86efac; border-bottom: 2px solid #28a745;">Total (EGP)</th>
                        </tr>
                    </thead>
                    <tbody>
                        <tr style="background: rgba(15, 23, 42, 0.92);">
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 800; color: #94a3b8; border-bottom: 1px solid rgba(148, 163, 184, 0.20);">1</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #fbbf24; border-bottom: 1px solid rgba(148, 163, 184, 0.20);">A-101</td>
                            <td style="padding: 6px; text-align: left; font-size: 0.74rem; font-weight: 600; color: #f8fafc; border-bottom: 1px solid rgba(148, 163, 184, 0.20);">Supply &amp; install steel pipework</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 700; color: #e2e8f0; border-bottom: 1px solid rgba(148, 163, 184, 0.20);">M</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #38bdf8; border-bottom: 1px solid rgba(148, 163, 184, 0.20);">1,250.00</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #ffffff; border-bottom: 1px solid rgba(148, 163, 184, 0.20);">10</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #34d399; background: rgba(16, 185, 129, 0.08); border-bottom: 1px solid rgba(148, 163, 184, 0.20);">12,500.00</td>
                        </tr>
                        <tr style="background: rgba(30, 41, 59, 0.78);">
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 800; color: #94a3b8;">2</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #fbbf24;">A-102</td>
                            <td style="padding: 6px; text-align: left; font-size: 0.74rem; font-weight: 600; color: #f8fafc;">Hydrostatic testing &amp; inspection</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 700; color: #e2e8f0;">LS</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #38bdf8;">4,500.00</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #ffffff;">1</td>
                            <td style="padding: 6px; text-align: center; font-size: 0.75rem; font-weight: 900; color: #34d399; background: rgba(16, 185, 129, 0.08);">4,500.00</td>
                        </tr>
                    </tbody>
                    <tfoot>
                        <tr style="background: rgba(6, 78, 59, 0.65); border-top: 2px solid #28a745;">
                            <td colspan="6" style="padding: 8px 12px; text-align: right; font-size: 0.82rem; font-weight: 900; color: #a7f3d0;">Grand Total:</td>
                            <td style="padding: 8px 10px; text-align: center; font-size: 0.86rem; font-weight: 900; color: #4ade80;">17,000.00 EGP</td>
                        </tr>
                    </tfoot>
                </table>
            </div>
        </div>
        """
    )

# RULE_07 Card (Collapsible Section / Expander Styling — Crisp White Header)
with st.container(border=True):
    st.subheader("RULE_07: تنسيق الأقسام القابلة للطي (Crisp White Header)")
    st.write(
        "معاينة حية للقسم القابل للطي بشريط عنوان أبيض ناصع (`#ffffff`) وخط أسود عريض (`1.02rem`, `900`) "
        "ومحتوى داخلي كحلي شفاف بإطار أزرق خفيف."
    )
    with st.expander("📊 Detailed Estimated Cost for Projects (3) — معاينة RULE_07", expanded=False, key="demo_rule_07_exp"):
        with st.container(key="demo_rule_07_body"):
            st.write("هذا مثال لمحتوى القسم الداخلي بعد الفتح وفق مواصفات `RULE_07`.")
