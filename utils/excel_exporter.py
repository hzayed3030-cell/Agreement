"""
utils/excel_exporter.py
Export-only professional Arabic RTL & Print-Ready Excel (.xlsx) generator (openpyxl).
Supports:
- Exporting a single currently viewed Work Order
- Exporting all Work Orders of the active Agreement (Executive Summary + Cumulative BOQ + Individual Sheets)
"""

from __future__ import annotations

import io
import re
from typing import Any, Dict, List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from utils.agreement_parser import clean_cell_str, clean_float
from utils.state_manager import format_display_timestamp, parse_iso_timestamp


def _sanitize_excel_text(val: Any) -> str:
    """Neutralize leading Excel formula characters while keeping normal punctuation intact."""
    s = str(val if val is not None else "")
    if s and s[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + s
    return s


def _safe_sheet_title(raw: str, used_titles: set) -> str:
    """Sanitize and truncate Excel worksheet titles to <=31 chars and guarantee uniqueness."""
    cleaned = re.sub(r'[:\\/?*\[\]]+', "-", str(raw or "").strip()).strip("'")
    if not cleaned:
        cleaned = "Sheet"
    base = cleaned[:31]
    candidate = base
    idx = 2
    while candidate.lower() in used_titles:
        suffix = f" ({idx})"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        idx += 1
    used_titles.add(candidate.lower())
    return candidate


def _configure_print_setup(ws: Any) -> None:
    """Configure Landscape A4 fit-to-width print layout and page numbering."""
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.page_margins.header = 0.25
    ws.page_margins.footer = 0.25
    ws.print_options.horizontalCentered = True
    try:
        ws.oddFooter.center.text = "Page &P of &N"
    except Exception:
        pass


def _write_work_order_sheet(
    ws: Any,
    agreement_name: str,
    wo_record: Dict[str, Any],
) -> None:
    """Populate a single print-ready RTL Work Order sheet inside `ws`."""
    ws.views.sheetView[0].rightToLeft = True

    navy_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    agr_banner_fill = PatternFill(start_color="C2410C", end_color="C2410C", fill_type="solid")
    meta_lbl_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    meta_val_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    zebra_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    sig_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    agr_font = Font(name="Calibri", size=11.5, bold=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    meta_lbl_font = Font(name="Calibri", size=10.5, bold=True, color="0F172A")
    meta_val_font = Font(name="Calibri", size=10.5, bold=False, color="0F172A")
    body_font = Font(name="Calibri", size=10.5, color="0F172A")
    bold_font = Font(name="Calibri", size=11, bold=True, color="065F46")
    sig_font = Font(name="Calibri", size=10.5, bold=True, color="1E293B")

    thin = Side(border_style="thin", color="94A3B8")
    med = Side(border_style="medium", color="1E3A8A")
    dbl = Side(border_style="double", color="065F46")

    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=thin, right=thin, top=med, bottom=med)
    total_border = Border(left=thin, right=thin, top=med, bottom=dbl)

    # Row 1: Main Title Banner
    ws.merge_cells("A1:H1")
    ws["A1"] = "أمر شغل أعمال المباني والمحارة — WORK ORDER (Masonry & Plastering Works)"
    ws["A1"].font = title_font
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    # Row 2: Active Agreement Sub-Banner
    ws.merge_cells("A2:H2")
    ws["A2"] = f"الاتفاقية المرتبطة (Agreement): {_sanitize_excel_text(agreement_name or '—')}"
    ws["A2"].font = agr_font
    ws["A2"].fill = agr_banner_fill
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 24

    items: List[Dict[str, Any]] = list(wo_record.get("items") or [])
    upd_disp = format_display_timestamp(wo_record.get("updated_at") or wo_record.get("created_at"))

    meta_pairs = [
        (
            "رقم أمر الشغل (W.O No.):",
            _sanitize_excel_text(wo_record.get("wo_number", "")),
            "تاريخ الإصدار (Issue Date):",
            _sanitize_excel_text(wo_record.get("issue_date", "")),
        ),
        (
            "المشروع / الموقع (Project / Site):",
            _sanitize_excel_text(wo_record.get("project_site", "") or "—"),
            "مدة التنفيذ (Duration):",
            _sanitize_excel_text(wo_record.get("duration", "") or "—"),
        ),
        (
            "اسم الشركة / المقاول (Contractor):",
            _sanitize_excel_text(wo_record.get("contractor", "") or "—"),
            "عدد البنود / آخر تحديث:",
            f"{len(items)} بند | {upd_disp}",
        ),
        (
            "وصف الأعمال (Work Description):",
            _sanitize_excel_text(wo_record.get("work_description", "") or "—"),
            "",
            "",
        ),
        (
            "ملاحظات (Notes):",
            _sanitize_excel_text(wo_record.get("notes", "") or "—"),
            "",
            "",
        ),
    ]

    for offset, (l1, v1, l2, v2) in enumerate(meta_pairs, start=4):
        if l2:
            ws.row_dimensions[offset].height = 24
        else:
            est_lines = max(1, v1.count("\n") + 1 + len(v1) // 85)
            ws.row_dimensions[offset].height = max(24, min(96, 18 * est_lines + 8))

        c_l1 = ws.cell(row=offset, column=1, value=l1)
        c_l1.font = meta_lbl_font
        c_l1.fill = meta_lbl_fill
        c_l1.alignment = Alignment(horizontal="right", vertical="center")
        c_l1.border = cell_border

        if l2:
            ws.merge_cells(start_row=offset, start_column=2, end_row=offset, end_column=5)
            c_v1 = ws.cell(row=offset, column=2, value=v1)
            c_v1.font = meta_val_font
            c_v1.fill = meta_val_fill
            c_v1.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            for c_i in range(2, 6):
                ws.cell(row=offset, column=c_i).border = cell_border

            c_l2 = ws.cell(row=offset, column=6, value=l2)
            c_l2.font = meta_lbl_font
            c_l2.fill = meta_lbl_fill
            c_l2.alignment = Alignment(horizontal="right", vertical="center")
            c_l2.border = cell_border

            ws.merge_cells(start_row=offset, start_column=7, end_row=offset, end_column=8)
            c_v2 = ws.cell(row=offset, column=7, value=v2)
            c_v2.font = meta_val_font
            c_v2.fill = meta_val_fill
            c_v2.alignment = Alignment(horizontal="center", vertical="center")
            for c_i in range(7, 9):
                ws.cell(row=offset, column=c_i).border = cell_border
        else:
            ws.merge_cells(start_row=offset, start_column=2, end_row=offset, end_column=8)
            c_v1 = ws.cell(row=offset, column=2, value=v1)
            c_v1.font = meta_val_font
            c_v1.fill = meta_val_fill
            c_v1.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            for c_i in range(2, 9):
                ws.cell(row=offset, column=c_i).border = cell_border

    hdr_row = 4 + len(meta_pairs) + 1
    headers = [
        "م",
        "رقم البند\n(Item Code)",
        "توصيف البند\n(Description)",
        "الوحدة\n(Unit)",
        "نوع السعر\n(Rate Type)",
        "الكمية المطلوبة\n(W.O Qty)",
        "سعر الوحدة\n(Unit Price)",
        "الإجمالي\n(Total Price)",
    ]
    ws.row_dimensions[hdr_row].height = 32
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=hdr_row, column=col_idx, value=text)
        cell.font = hdr_font
        cell.fill = sub_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hdr_border

    grand_total = 0.0
    cur_row = hdr_row + 1
    for seq_idx, r in enumerate(items, start=1):
        qty = round(clean_float(r.get("W.O Qty", r.get("qty", 0.0)), 0.0), 2)
        u_price = round(clean_float(r.get("Unit_Price", 0.0), 0.0), 2)
        tot = round(qty * u_price, 2)
        grand_total += tot

        rate_type = clean_cell_str(r.get("Rate_Type", "")) or "—"
        vals = [
            seq_idx,
            _sanitize_excel_text(clean_cell_str(r.get("Item_Code", ""))),
            _sanitize_excel_text(clean_cell_str(r.get("Description", ""))),
            _sanitize_excel_text(clean_cell_str(r.get("Unit", ""))),
            _sanitize_excel_text(rate_type),
            qty,
            u_price,
            tot,
        ]
        is_even = seq_idx % 2 == 0
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=cur_row, column=col_idx, value=val)
            cell.font = body_font
            cell.border = cell_border
            if is_even:
                cell.fill = zebra_fill
            if col_idx == 3:
                cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if col_idx in (6, 7, 8):
                cell.number_format = "#,##0.00"

        desc_len = len(str(vals[2]))
        ws.row_dimensions[cur_row].height = max(24, min(90, 18 + (desc_len // 55) * 16))
        cur_row += 1

    # Grand Total Row
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=7)
    tot_lbl = ws.cell(row=cur_row, column=1, value="الإجمالي العام لقيمة أمر الشغل (Grand Total Cost — EGP)")
    tot_lbl.font = bold_font
    tot_lbl.alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(1, 8):
        ws.cell(row=cur_row, column=c_i).fill = total_fill
        ws.cell(row=cur_row, column=c_i).border = total_border

    tot_val = ws.cell(row=cur_row, column=8, value=round(grand_total, 2))
    tot_val.font = bold_font
    tot_val.fill = total_fill
    tot_val.alignment = Alignment(horizontal="center", vertical="center")
    tot_val.number_format = "#,##0.00"
    tot_val.border = total_border
    ws.row_dimensions[cur_row].height = 28

    # Signature Blocks
    sig_row = cur_row + 3
    sigs = [
        (1, 2, "المهندس المختص\n(Site / QS Engineer)"),
        (3, 5, "مدير المشروع\n(Project Manager)"),
        (6, 8, "المقاول / الشركة المنفذة\n(Contractor Approval)"),
    ]
    ws.row_dimensions[sig_row].height = 34
    ws.row_dimensions[sig_row + 1].height = 30
    for c_start, c_end, title in sigs:
        ws.merge_cells(start_row=sig_row, start_column=c_start, end_row=sig_row, end_column=c_end)
        c_hdr = ws.cell(row=sig_row, column=c_start, value=title)
        c_hdr.font = sig_font
        c_hdr.fill = meta_lbl_fill
        c_hdr.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.merge_cells(start_row=sig_row + 1, start_column=c_start, end_row=sig_row + 1, end_column=c_end)
        c_box = ws.cell(row=sig_row + 1, column=c_start, value="الاسم / التوقيع: ___________________")
        c_box.font = body_font
        c_box.fill = sig_fill
        c_box.alignment = Alignment(horizontal="center", vertical="center")

        for r_i in (sig_row, sig_row + 1):
            for c_i in range(c_start, c_end + 1):
                ws.cell(row=r_i, column=c_i).border = cell_border

    col_widths = {1: 10, 2: 18, 3: 50, 4: 12, 5: 18, 6: 16, 7: 16, 8: 18}
    for col_idx, min_w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min_w

    _configure_print_setup(ws)


def export_single_wo_to_excel(
    agreement_name: str,
    wo_record: Dict[str, Any],
) -> bytes:
    """Generate a single print-ready RTL .xlsx workbook for the currently viewed Work Order."""
    wb = Workbook()
    ws = wb.active
    used_titles: set = set()
    ws.title = _safe_sheet_title(str(wo_record.get("wo_number") or "Work Order"), used_titles)
    _write_work_order_sheet(ws, agreement_name, wo_record)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_all_agreement_wos_to_excel(
    agreement_name: str,
    work_orders: Dict[str, Any],
) -> bytes:
    """
    Generate a multi-sheet print-ready RTL .xlsx workbook containing:
    1) Executive Summary of all Work Orders in the active agreement
    2) Cumulative BOQ Quantities & Costs across those Work Orders
    3) One dedicated print-ready sheet per Work Order
    """
    wb = Workbook()
    used_titles: set = set()

    navy_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    agr_banner_fill = PatternFill(start_color="C2410C", end_color="C2410C", fill_type="solid")
    zebra_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    agr_font = Font(name="Calibri", size=11.5, bold=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10.5, color="0F172A")
    bold_font = Font(name="Calibri", size=11, bold=True, color="065F46")

    thin = Side(border_style="thin", color="94A3B8")
    med = Side(border_style="medium", color="1E3A8A")
    dbl = Side(border_style="double", color="065F46")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=thin, right=thin, top=med, bottom=med)
    total_border = Border(left=thin, right=thin, top=med, bottom=dbl)

    ordered_wos = sorted(
        [wo for wo in (work_orders or {}).values() if isinstance(wo, dict)],
        key=lambda x: parse_iso_timestamp(x.get("updated_at") or x.get("created_at")),
        reverse=True,
    )

    # ── Sheet 1: Executive Summary ──
    ws_sum = wb.active
    ws_sum.title = _safe_sheet_title("ملخص أوامر الشغل", used_titles)
    ws_sum.views.sheetView[0].rightToLeft = True

    ws_sum.merge_cells("A1:I1")
    ws_sum["A1"] = "سجل أوامر الشغل — WORK ORDERS REGISTER"
    ws_sum["A1"].font = title_font
    ws_sum["A1"].fill = navy_fill
    ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 32

    ws_sum.merge_cells("A2:I2")
    ws_sum["A2"] = f"الاتفاقية النشطة (Active Agreement): {_sanitize_excel_text(agreement_name or '—')}  |  عدد أوامر الشغل: {len(ordered_wos)}"
    ws_sum["A2"].font = agr_font
    ws_sum["A2"].fill = agr_banner_fill
    ws_sum["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[2].height = 24

    sum_headers = [
        "م",
        "رقم أمر الشغل\n(W.O No.)",
        "تاريخ الإصدار\n(Issue Date)",
        "المشروع / الموقع\n(Project / Site)",
        "المقاول\n(Contractor)",
        "مدة التنفيذ\n(Duration)",
        "عدد البنود\n(Items)",
        "إجمالي القيمة (EGP)\n(Grand Total)",
        "آخر تحديث\n(Updated At)",
    ]
    ws_sum.row_dimensions[4].height = 30
    for c_i, h_txt in enumerate(sum_headers, start=1):
        cell = ws_sum.cell(row=4, column=c_i, value=h_txt)
        cell.font = hdr_font
        cell.fill = sub_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hdr_border

    total_all_wos = 0.0
    cum_map: Dict[tuple, Dict[str, Any]] = {}
    cur_r = 5
    for idx, wo in enumerate(ordered_wos, start=1):
        items = list(wo.get("items") or [])
        wo_tot = round(clean_float(wo.get("grand_total", 0.0), 0.0), 2)
        total_all_wos = round(total_all_wos + wo_tot, 2)
        vals = [
            idx,
            _sanitize_excel_text(wo.get("wo_number", "")),
            _sanitize_excel_text(wo.get("issue_date", "")),
            _sanitize_excel_text(wo.get("project_site", "") or "—"),
            _sanitize_excel_text(wo.get("contractor", "") or "—"),
            _sanitize_excel_text(wo.get("duration", "") or "—"),
            int(wo.get("items_count", len(items))),
            wo_tot,
            format_display_timestamp(wo.get("updated_at") or wo.get("created_at")),
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_sum.cell(row=cur_r, column=c_i, value=v)
            c.font = body_font
            c.border = cell_border
            if idx % 2 == 0:
                c.fill = zebra_fill
            c.alignment = Alignment(
                horizontal="right" if c_i in (4, 5) else "center",
                vertical="center",
                wrap_text=True,
            )
            if c_i == 8:
                c.number_format = "#,##0.00"
        ws_sum.row_dimensions[cur_r].height = 24
        cur_r += 1

        for it in items:
            ic = clean_cell_str(it.get("Item_Code", "")) or clean_cell_str(it.get("Description", ""))[:30]
            rt = clean_cell_str(it.get("Rate_Type", "")) or "—"
            ck = (ic, rt)
            if ck not in cum_map:
                cum_map[ck] = {
                    "Item_Code": clean_cell_str(it.get("Item_Code", "")),
                    "Description": clean_cell_str(it.get("Description", "")),
                    "Unit": clean_cell_str(it.get("Unit", "")),
                    "Rate_Type": rt,
                    "Qty": 0.0,
                    "Total": 0.0,
                }
            q_v = round(clean_float(it.get("W.O Qty", it.get("qty", 0.0)), 0.0), 2)
            t_v = round(clean_float(it.get("Total_Price", q_v * clean_float(it.get("Unit_Price", 0.0), 0.0)), 0.0), 2)
            cum_map[ck]["Qty"] = round(cum_map[ck]["Qty"] + q_v, 2)
            cum_map[ck]["Total"] = round(cum_map[ck]["Total"] + t_v, 2)

    ws_sum.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=7)
    lbl = ws_sum.cell(row=cur_r, column=1, value="الإجمالي التراكمي لجميع أوامر الشغل للاتفاقية (Total — EGP)")
    lbl.font = bold_font
    lbl.alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(1, 8):
        ws_sum.cell(row=cur_r, column=c_i).fill = total_fill
        ws_sum.cell(row=cur_r, column=c_i).border = total_border

    tv = ws_sum.cell(row=cur_r, column=8, value=total_all_wos)
    tv.font = bold_font
    tv.fill = total_fill
    tv.alignment = Alignment(horizontal="center", vertical="center")
    tv.number_format = "#,##0.00"
    tv.border = total_border

    ws_sum.cell(row=cur_r, column=9, value="").fill = total_fill
    ws_sum.cell(row=cur_r, column=9).border = total_border
    ws_sum.row_dimensions[cur_r].height = 28

    for c_i, w in {1: 7, 2: 18, 3: 15, 4: 26, 5: 24, 6: 15, 7: 12, 8: 20, 9: 21}.items():
        ws_sum.column_dimensions[get_column_letter(c_i)].width = w
    _configure_print_setup(ws_sum)

    # ── Sheet 2: Cumulative BOQ Summary ──
    ws_cum = wb.create_sheet(title=_safe_sheet_title("الحصر التراكمي", used_titles))
    ws_cum.views.sheetView[0].rightToLeft = True

    ws_cum.merge_cells("A1:G1")
    ws_cum["A1"] = f"الحصر التراكمي للبنود — الاتفاقية: {_sanitize_excel_text(agreement_name or '—')}"
    ws_cum["A1"].font = title_font
    ws_cum["A1"].fill = navy_fill
    ws_cum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cum.row_dimensions[1].height = 30

    cum_headers = [
        "م",
        "رقم البند\n(Item Code)",
        "توصيف البند\n(Description)",
        "الوحدة\n(Unit)",
        "نوع السعر\n(Rate Type)",
        "إجمالي الكمية التراكمية\n(Cumulative Qty)",
        "إجمالي التكلفة (EGP)\n(Cumulative Cost)",
    ]
    ws_cum.row_dimensions[3].height = 30
    for c_i, h_txt in enumerate(cum_headers, start=1):
        c = ws_cum.cell(row=3, column=c_i, value=h_txt)
        c.font = hdr_font
        c.fill = sub_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border

    cum_grand = 0.0
    cr = 4
    for idx, entry in enumerate(cum_map.values(), start=1):
        cum_grand = round(cum_grand + entry["Total"], 2)
        vals = [
            idx,
            _sanitize_excel_text(entry["Item_Code"]),
            _sanitize_excel_text(entry["Description"]),
            _sanitize_excel_text(entry["Unit"]),
            _sanitize_excel_text(entry["Rate_Type"]),
            entry["Qty"],
            entry["Total"],
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_cum.cell(row=cr, column=c_i, value=v)
            c.font = body_font
            c.border = cell_border
            if idx % 2 == 0:
                c.fill = zebra_fill
            c.alignment = Alignment(horizontal="right" if c_i == 3 else "center", vertical="center", wrap_text=True)
            if c_i in (6, 7):
                c.number_format = "#,##0.00"
        desc_len = len(str(vals[2]))
        ws_cum.row_dimensions[cr].height = max(24, min(90, 18 + (desc_len // 55) * 16))
        cr += 1

    ws_cum.merge_cells(start_row=cr, start_column=1, end_row=cr, end_column=6)
    clbl = ws_cum.cell(row=cr, column=1, value="إجمالي التكلفة التراكمية (Cumulative Total — EGP)")
    clbl.font = bold_font
    clbl.alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(1, 7):
        ws_cum.cell(row=cr, column=c_i).fill = total_fill
        ws_cum.cell(row=cr, column=c_i).border = total_border
    ctot = ws_cum.cell(row=cr, column=7, value=cum_grand)
    ctot.font = bold_font
    ctot.fill = total_fill
    ctot.alignment = Alignment(horizontal="center", vertical="center")
    ctot.number_format = "#,##0.00"
    ctot.border = total_border
    ws_cum.row_dimensions[cr].height = 28

    for c_i, w in {1: 8, 2: 18, 3: 52, 4: 12, 5: 18, 6: 20, 7: 20}.items():
        ws_cum.column_dimensions[get_column_letter(c_i)].width = w
    _configure_print_setup(ws_cum)

    # ── Sheets 3..N: Individual Work Order Sheets ──
    for wo in ordered_wos:
        s_title = _safe_sheet_title(str(wo.get("wo_number") or "WO"), used_titles)
        ws_wo = wb.create_sheet(title=s_title)
        _write_work_order_sheet(ws_wo, agreement_name, wo)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
