# Shared UI/UX Rules (Apply to ALL Projects)

> **قاعدة إلزامية للتزامن (Mandatory Index & Preview Sync Rule):**
> أي إضافة أو تعديل أو حذف لأي قاعدة في هذا الملف (`ui_rules.md`) **يجب** أن يتبعه تحديث تلقائي وفوري لكلٍ من ملف الفهرس [`ui_rules.index`](./ui_rules.index) وصفحة المعاينة التفاعلية [`ui_rules_preview.html`](./ui_rules_preview.html) ليبقيا متطابقين معه دائماً دون استثناء.

---

## RULE_00: Automatic Local Rule Lookup & Arabic Aliases

Whenever the user references a rule in ANY of the following English or Arabic forms:
- `RULE_X`, `RULE_0X`, `rule X`, `رول X`
- `قاعدة X`, `قاعده X`, `القاعدة X`, `القاعده X`
- `قاعدة رقم X`, `قاعده رقم X`
(whether the number is written as `2`, `02`, or `٢`),
treat it as `RULE_0X` (zero-padded to 2 digits), automatically open and read `ui_rules.md` from the root of the current project folder, and apply that rule directly.
Never ask the user which file contains the rule or ask them to rewrite the ID in English.

---

## RULE_01: Success Message

- **Trigger:** After any successful operation (Add, Edit, Rename, Save, Export, or completed Delete).
- **UI:** High-visibility centered notification / modal alert.
- **Style:** Green background (`#2E7D32`) with bold white text and a checkmark icon.
- **Content:** Clearly state the completed action in Arabic (e.g., "تم حفظ التعديلات بنجاح").
- **Behavior:** Auto-dismiss after 2.5 seconds or include a close button.

---

## RULE_02: Delete Confirmation

- **Trigger:** Before executing ANY destructive or delete action.
- **UI:** Centered blocking confirmation modal with a subtle warning beep.
- **Content:** Clearly state the specific item name being deleted and warn that the action cannot be undone.
- **Buttons:**
  1. **"إلغاء"** (Cancel) — Neutral gray button.
  2. **"تأكيد الحذف"** (Confirm Delete) — High-visibility red button (`#C62828`).
- **Flow:** Upon clicking "Confirm Delete", execute deletion and immediately trigger `RULE_01` (Success Message).

---

## RULE_03: Validation & Warning Alerts

- **Trigger:** Missing required fields, duplicate entries, or input schema mismatches.
- **UI:** Centered modal alert or prominent inline banner in amber/red with clear Arabic instructions on what to fix.

---

## RULE_04: Unified Global Dropdown Styling (Warm Amber Gold)

- **Trigger:** Apply globally to ALL dropdown / select widgets (`st.selectbox`) across the application (supports both Streamlit 1.57+ React Aria `[data-testid="stSelectboxVirtualDropdown"]` and BaseWeb `div[data-baseweb="popover"]`).
- **Label (`stWidgetLabel`):**
  - Color: `#FBBF24`
  - Font Weight: `800`
  - Font Size: Streamlit default (`0.875rem` / ~`14px`)
- **Main Input Box (Closed Selectbox):**
  - Background: `#FEF3C7`
  - Text Color: `#1E293B` (with `caret-color: #B45309`)
  - Font Weight: `700`
  - Font Size: Streamlit default (`1rem` / ~`16px`)
  - Border: `2px solid #D97706`
  - Border Radius: `9px`
  - Box Shadow: `0 0 0 2px rgba(217, 119, 6, 0.22)`
  - Dropdown Arrow (`svg`): `#B45309`
  - Focus State (`focus-within`): Border `#B45309`, Box Shadow `0 0 0 3px rgba(217, 119, 6, 0.36)`, Transition `border-color 0.16s ease, box-shadow 0.16s ease`.
- **Opened Dropdown Menu Container:**
  - Background: `#FEF3C7`
  - Border: `2px solid #D97706`
  - Border Radius: `9px`
  - Box Shadow: `0 12px 28px rgba(180, 83, 9, 0.28)`
- **Menu Options (Default):**
  - Background: `#FEF3C7`
  - Text Color: `#451A03`
  - Font Weight: `700`
  - Font Size: Streamlit default (`1rem` / ~`16px`)
- **Menu Options (`hover` / `focused` / `aria-selected`):**
  - Background: `#FDE68A`
  - Text Color: `#1E293B`
  - Font Weight: `800`

---

## RULE_05: Action Button State

- Primary execution buttons must provide clear visual state feedback, transitioning from Red before execution to Green upon successful completion.

---

## RULE_06: Standard Styled Data Table (Work Order Package Theme)

- **Trigger:** Whenever creating a custom styled data table (matching the colors, typography, and backgrounds of `🧾 Work Order Package — Work Order Items & Generation Form`).
- **Outer Package Frame (Optional Wrapper Container):**
  - Background: `linear-gradient(155deg, #172554 0%, #1e3a8a 46%, #0f172a 100%)`
  - Border: `2.5px solid #f59e0b`, Border Radius: `18px`, Padding: `18px 20px`
  - Box Shadow: `0 16px 40px rgba(30, 58, 138, 0.50), inset 0 1px 0 rgba(251, 191, 36, 0.30)`
  - Outer Header Bar: `linear-gradient(90deg, rgba(245, 158, 11, 0.22) 0%, rgba(56, 189, 248, 0.18) 100%)`, Border `1.5px solid rgba(251, 191, 36, 0.55)`, Radius `10px`, Title Color `#fef3c7` (`0.94rem`, `font-weight: 900`), Subtitle Color `#cbd5e1` (`0.78rem`, `font-weight: 700`).
- **Table Top Banner:**
  - Background: `linear-gradient(135deg, rgba(15, 23, 42, 0.96) 0%, rgba(6, 78, 59, 0.45) 100%)`
  - Border: `1.5px solid rgba(40, 167, 69, 0.72)`, Radius: `10px`, Padding: `8px 12px`
  - Title: `#4ade80` (`0.94rem`, `font-weight: 900`), Subtitle: `#cbd5e1` (`0.73rem`, `font-weight: 700`).
- **Table Wrapper & Typography:**
  - Font Family: `'Segoe UI', Tahoma, Geneva, Verdana, sans-serif`
  - Wrapper Background: `#0f172a`, Border: `2px solid #28a745`, Border Radius: `10px`, Box Shadow: `0 8px 24px rgba(0, 0, 0, 0.42)`.
- **Table Headers (`thead` / `th`):**
  - Sticky header on `#0f172a`, Padding `7px 5px`, Font `0.72rem`, `font-weight: 900`, `border-bottom: 2px solid #28a745`, `border-right: 1px solid rgba(148, 163, 184, 0.28)`.
  - **Standard Columns (including `Item`, `Description`, `Unit`, etc.):** Background `linear-gradient(180deg, rgba(234, 88, 12, 0.40) 0%, rgba(194, 65, 12, 0.24) 100%)`, Text Color `#fb923c`.
  - **Total / Summary Column Header:** Background `linear-gradient(180deg, rgba(21, 128, 61, 0.50) 0%, rgba(22, 163, 74, 0.26) 100%)`, Text Color `#86efac`.
- **Table Rows & Cells (`tbody` / `td`):**
  - Even Rows: `rgba(15, 23, 42, 0.92)` | Odd Rows: `rgba(30, 41, 59, 0.78)` | Hover: `rgba(51, 65, 85, 0.65)`.
  - Cell Base: Padding `6px 5px`, Font `0.75rem`, `border-bottom: 1px solid rgba(148, 163, 184, 0.20)`, `border-right: 1px solid rgba(148, 163, 184, 0.18)`.
  - Semantic Cell Colors:
    - Index (`#`): `#94a3b8` (`800`)
    - Item Code: `#fbbf24` (`900`)
    - Description: `#f8fafc` (`0.74rem`, `600`, `line-height: 1.4`, full word-wrap)
    - Unit: `#e2e8f0` (`700`)
    - Unit Price / Rate: `#38bdf8` (`900`)
    - Quantity: `#ffffff` (`900`)
    - Total Cell: `#34d399` (`900`) on `rgba(16, 185, 129, 0.08)`.
- **Footer / Totals Row (`tfoot`):**
  - Subtotal Row: Background `rgba(15, 23, 42, 0.94)`, Label `#cbd5e1` (`0.76rem`, `800`), Value `0.78rem` (`900`).
  - Grand Total Row: Background `rgba(6, 78, 59, 0.65)`, `border-top: 2px solid #28a745`, Label `#a7f3d0` (`0.82rem`, `900`), Value `#4ade80` (`0.86rem`, `900`).

---

## RULE_07: Collapsible Section / Expander Styling (Crisp White Header)

- **Trigger:** Whenever creating a collapsible Section (`st.expander`) matching the exact visual style of `📊 Detailed Estimated Cost for Projects`.
- **Outer Expander Frame (`[data-testid="stExpander"]`):**
  - Border: `2px solid #cbd5e1`
  - Border Radius: `10px`
  - Overflow: `hidden`
  - Collapsed State (`details:not([open])`): Background `#ffffff`
- **Section Header Bar (`summary` & inner `p`, `span`, `div`):**
  - Background: `#ffffff`
  - Hover Background (`summary:hover`): `#f1f5f9`
  - Text Color: `#000000`
  - Font Size: `1.02rem`
  - Font Weight: `900`
  - Line Height: `1.2`
  - Padding: `0.28rem 0.85rem` (`min-height: 0`, `height: auto`, compact header)
  - Border Radius: `8px` (when expanded `details[open] > summary`: `8px 8px 0 0` with `border-bottom: 1.5px solid #cbd5e1`)
  - Chevron / Icon (`summary svg`): Color & Fill `#000000`
- **Inner Expanded Section Body Container:**
  - Background: `rgba(15, 23, 42, 0.52)`
  - Border: `1.5px solid rgba(96, 165, 250, 0.35)`
  - Border Radius: `12px`
  - Padding: `0.75rem 0.95rem 0.85rem 0.95rem`
  - Margin Top: `0.25rem`

---

## RULE_08: Dynamic Excel Export

- **Trigger:** Any Excel export button (such as quantity survey tables, BOQs, or Work Orders).
- **Behavior:** Must write dynamic Excel formulas (not hardcoded static numbers) for all totals, subtotals, and arithmetic calculations.
- **Flow:** Upon completing the export, immediately trigger `RULE_01` (Success Message).

---

## RULE_09: Developer Tools Isolation (Local Dev Only)

- **Trigger:** Any developer-facing controls (version control / GitHub sync buttons including `Push`, `Pull`, and `Explore GitHub`, or viewing `ui_rules.index`).
- **Behavior:** Must be completely hidden from the end-user production interface and shown ONLY when running in local developer mode (`IS_LOCAL_DEV`).

---

## RULE_10: Unified Units Dropdown

- **Trigger:** Any items or works table (such as Cost Plus or quantity survey / BOQ tables).
- **UI:** The Unit field must be a unified dropdown (`st.selectbox`) with standardized options (`متر مربع`, `متر مكعب`, `م.ط`, `عدد`, `مقطوعية`, `كجم` / `m2`, `m3`, `L.M`, `Num`, `Lot`, `KG`) instead of free-text manual entry, to prevent spelling errors in calculations.

---

## RULE_11: Universal Arabic & Cross-Environment Export Standard (PDF / Excel / CSV — Local & Deploy)

- **Trigger:** Automatically applies to ALL Python export routines (`**/*.py`, `requirements.txt`, `packages.txt`, `.gitignore`) across all projects to guarantee identical rendering and data integrity between Local (Windows) and Deployed (Linux / Cloud) environments.
- **Fonts & Relative Paths:** Never rely on OS system fonts or hardcoded Windows paths. Always bundle an Arabic-capable `.ttf` font inside the repository (e.g., `assets/fonts/DejaVuSans.ttf` & `DejaVuSans-Bold.ttf`) loaded via relative path from the script (`Path(__file__).resolve()`), verified as tracked on GitHub and not excluded in `.gitignore`.
- **Arabic Text vs. English Numbers & Engineering Units:**
  - **Keep English digits and engineering symbols/units (`m²`, `m³`, `kg/cm²`, `L.M`, `Num`, `NO`, `Lot`, `KG`) strictly as-is — do NOT convert them to Arabic.**
  - **Render Arabic text fields only (e.g., project name, work description, contractor, notes) cleanly as displayed in the application:**
    - **PDF (`ReportLab` / `FPDF2`):** Apply `arabic-reshaper` + `python-bidi` (`get_display`) on Arabic strings using the bundled `.ttf` font.
    - **PDF (`WeasyPrint` / `HTML→PDF`):** Do **NOT** use `arabic-reshaper` or `python-bidi`; use `dir="auto"` / `dir="rtl"` and `@font-face` with the bundled font.
    - **Excel (`openpyxl` / `xlsxwriter`):** Write natural UTF-8 Arabic strings (no `reshaper`/`bidi`), preserve dynamic Excel formulas (`RULE_08`), `#,##0.00` number formatting, and `wrap_text=True`.
    - **CSV:** Always encode as `UTF-8-SIG` (UTF-8 with BOM) for direct Arabic compatibility in Microsoft Excel.
- **Isolation & Verification:** Keep changes scoped to export paths without altering existing UI layouts, validation rules, or `IS_LOCAL_DEV` isolation (`RULE_09`); update `requirements.txt` / `packages.txt` when needed and verify the generated file directly after restart (openability, Arabic text copy/display, preserved English numbers/units, and live formulas).
