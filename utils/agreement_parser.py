"""
utils/agreement_parser.py
Pure in-memory Agreement Excel (.xlsx) parser, header validator, and column role resolver.
Zero local disk persistence and zero Work Order Excel import logic.
"""

from __future__ import annotations

import io
import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd


_COL_SYNONYMS: Dict[str, List[str]] = {
    "Item_Code": [
        "#", "item", "item no.", "item no", "item_no", "item_code", "item code", "code", "no", "no.", "id",
        "رقم البند", "كود البند", "الكود", "الرقم", "بند", "م", "رقم",
    ],
    "Description": [
        "description", "desc", "item_description", "item description", "item_name",
        "item name", "work item", "details", "specification",
        "التوصيف", "توصيف البند", "بيان الأعمال", "بيان الاعمال", "الوصف",
        "اسم البند", "البند", "وصف البند", "توصيف",
    ],
    "Unit": [
        "unit", "uom", "measure", "unit of measure",
        "الوحدة", "وحده", "وحدة القياس", "وحدة",
    ],
    "Unit_Price": [
        "unit_price", "unit price", "price", "price (egp)", "rate", "unit_rate",
        "unit rate", "cost", "egp", "material & labor", "labor only",
        "supply & apply", "manpower",
        "سعر الوحدة", "الفئة", "السعر", "فئة البند", "تكلفة الوحدة", "سعر",
    ],
}

_HEADER_CORRECTIONS: Dict[str, str] = {
    "#": "Item",
    "item no.": "Item",
    "item no": "Item",
    "heli": "Description",
    "material & labor egp": "Supply & Apply",
    "material & labor": "Supply & Apply",
    "labor only egp": "Manpower",
    "labor only": "Manpower",
}

_HEADER_HINT_TOKENS = {
    "#", "no", "no.", "code", "item", "description", "desc", "unit", "uom",
    "price", "egp", "rate", "cost", "material", "labor", "qty", "quantity",
    "supply", "apply", "manpower",
    "رقم", "كود", "بند", "توصيف", "وصف", "بيان", "وحدة", "الوحدة", "سعر", "فئة", "الفئة",
}

FORBIDDEN_UPLOAD_COLS = {
    "req. quantity",
    "req quantity",
    "required quantity",
    "required quntity",
    "req. qty",
    "req qty",
    "estimated cost",
    "select",
    "w.o qty",
    "total price",
    "rate type",
    "الكمية المطلوبة",
    "الإجمالي",
    "نوع السعر",
}


def norm_header_for_match(h: Any) -> str:
    """Normalize a column header for comparison: ignore letter case and all whitespace."""
    return re.sub(r"\s+", "", str(h or "").strip().lower())


_FORBIDDEN_UPLOAD_COLS_NORM = {norm_header_for_match(c) for c in FORBIDDEN_UPLOAD_COLS}


def clean_cell_str(val: Any) -> str:
    """Convert any cell value into a clean stripped string, returning '' for NaN/None."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    if s.lower() in ("nan", "none", "nat"):
        return ""
    return s


def clean_item_code(val: Any) -> str:
    """Normalize item codes, stripping trailing '.0' from numeric Excel codes."""
    s = clean_cell_str(val)
    if re.fullmatch(r"\d+\.0+", s):
        return s.split(".")[0]
    return s


def clean_float(val: Any, default: float = 0.0) -> float:
    """Parse formatted numeric/currency values safely into float."""
    if val is None:
        return default
    try:
        if pd.isna(val):
            return default
    except Exception:
        pass
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "").replace("ج.م", "").replace("EGP", "").strip()
    if not s:
        return default
    try:
        return float(s)
    except (TypeError, ValueError):
        return default


def is_pure_number(val: Any) -> bool:
    """Return True if val represents a valid numeric value."""
    if val is None or isinstance(val, bool):
        return False
    if isinstance(val, (int, float)):
        try:
            return not pd.isna(val)
        except Exception:
            return True
    s = str(val).strip().replace(",", "").replace("ج.م", "").replace("EGP", "").strip()
    if not s:
        return False
    try:
        float(s)
        return True
    except (TypeError, ValueError):
        return False


def resolve_column_roles(df: pd.DataFrame) -> Dict[str, Any]:
    """
    Dynamically identify semantic column roles (code, description, unit, price columns)
    while keeping the DataFrame's EXACT Excel column headers intact.
    """
    cols = [
        c for c in df.columns
        if not str(c).startswith("_") and c not in ("Select", "Req. Quantity", "اختيار", "الكمية المطلوبة")
    ]
    if not cols:
        return {"code_col": None, "desc_col": None, "unit_col": None, "price_cols": [], "numeric_cols": set()}

    norm_map = {c: re.sub(r"\s+", " ", str(c).strip().lower()) for c in cols}

    def _find_by_synonyms(target: str, exclude: set) -> Optional[str]:
        aliases = _COL_SYNONYMS.get(target, [])
        for c in cols:
            if c in exclude:
                continue
            if norm_map[c] in aliases:
                return c
        for c in cols:
            if c in exclude:
                continue
            if any(a in norm_map[c] for a in aliases if len(a) >= 3):
                return c
        return None

    used: set = set()
    code_col = _find_by_synonyms("Item_Code", used)
    if code_col:
        used.add(code_col)

    unit_col = _find_by_synonyms("Unit", used)
    if unit_col:
        used.add(unit_col)

    price_cols: List[str] = []
    numeric_cols: set = set()
    price_aliases = _COL_SYNONYMS.get("Unit_Price", [])
    for c in cols:
        if c in (code_col, unit_col):
            continue
        series = df[c]
        non_empty = [v for v in series.tolist() if clean_cell_str(v) != ""]
        all_numeric = bool(non_empty) and all(is_pure_number(v) for v in non_empty)
        if all_numeric:
            numeric_cols.add(c)
        header_is_price = (norm_map[c] in price_aliases) or any(
            a in norm_map[c] for a in price_aliases if len(a) >= 3
        )
        if header_is_price or all_numeric:
            price_cols.append(c)
            used.add(c)

    desc_col = _find_by_synonyms("Description", used)
    if desc_col is None:
        candidates = [c for c in cols if c not in used]
        if candidates:
            desc_col = max(
                candidates,
                key=lambda c: sum(len(clean_cell_str(v)) for v in df[c].tolist()) / max(1, len(df)),
            )
            used.add(desc_col)

    if code_col is None and cols:
        code_col = cols[0]

    return {
        "code_col": code_col,
        "desc_col": desc_col,
        "unit_col": unit_col,
        "price_cols": price_cols,
        "numeric_cols": numeric_cols,
    }


def clean_exact_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Clean cell values while preserving exact Excel column names and row order."""
    if raw_df is None or raw_df.empty:
        return pd.DataFrame(columns=list(raw_df.columns) if raw_df is not None else [])

    df = raw_df.copy()
    renamed_cols = []
    seen_c: Dict[str, int] = {}
    for col in df.columns:
        base_h = str(col).strip()
        corr = _HEADER_CORRECTIONS.get(base_h.lower())
        if corr:
            base_h = corr
        cnt = seen_c.get(base_h, 0) + 1
        seen_c[base_h] = cnt
        renamed_cols.append(base_h if cnt == 1 else f"{base_h} ({cnt})")
    df.columns = renamed_cols

    df = df.dropna(how="all").reset_index(drop=True)
    if df.empty:
        return df

    roles = resolve_column_roles(df)
    code_col = roles["code_col"]
    numeric_cols = roles["numeric_cols"]

    for col in df.columns:
        if col == code_col:
            df[col] = df[col].apply(clean_item_code)
        elif col in numeric_cols:
            def _to_num_or_none(v: Any) -> Optional[float]:
                if clean_cell_str(v) == "":
                    return None
                return round(clean_float(v, 0.0), 2)
            df[col] = df[col].apply(_to_num_or_none)
        else:
            df[col] = df[col].apply(clean_cell_str)

    return df


def _detect_header_row_index(raw_rows: List[List[Any]]) -> Optional[int]:
    """Detect the 0-based index of the table header row in raw Excel rows."""
    if not raw_rows:
        return None

    scan_limit = min(20, len(raw_rows))

    for idx in range(scan_limit):
        row = raw_rows[idx]
        non_empty = [clean_cell_str(v) for v in row if clean_cell_str(v) != ""]
        if len(non_empty) < 2:
            continue
        lowered_tokens = set()
        for cell_txt in non_empty:
            low = cell_txt.lower()
            lowered_tokens.add(low)
            for tok in re.split(r"[\s()/\-&]+", low):
                if tok:
                    lowered_tokens.add(tok)
        if lowered_tokens & _HEADER_HINT_TOKENS:
            return idx

    for idx in range(scan_limit):
        row = raw_rows[idx]
        non_empty = [v for v in row if clean_cell_str(v) != ""]
        if len(non_empty) >= 2:
            text_cnt = sum(1 for v in non_empty if not is_pure_number(v))
            if text_cnt >= max(1, len(non_empty) // 2):
                return idx

    for idx in range(len(raw_rows)):
        if any(clean_cell_str(v) != "" for v in raw_rows[idx]):
            return idx

    return None


def build_unique_key_map(df: pd.DataFrame) -> Dict[str, Dict[str, Any]]:
    """
    Build an ordered key -> row dict map keyed by the detected code column,
    preserving exact Excel sheet row order.
    """
    key_map: Dict[str, Dict[str, Any]] = {}
    seen_counts: Dict[str, int] = {}
    roles = resolve_column_roles(df)
    code_col = roles["code_col"]

    for idx, row in df.iterrows():
        raw_code = clean_cell_str(row.get(code_col, "")) if code_col else ""
        base_key = raw_code if raw_code else f"ROW_{idx + 1}"
        count = seen_counts.get(base_key, 0) + 1
        seen_counts[base_key] = count
        unique_key = base_key if count == 1 else f"{base_key} (#{count})"
        row_dict = {col: row[col] for col in df.columns}
        row_dict["_display_code"] = unique_key
        key_map[unique_key] = row_dict
    return key_map


def get_excel_sheets_from_bytes(file_bytes: bytes) -> Tuple[List[Tuple[str, str]], str]:
    """Inspect workbook sheets from in-memory bytes and return ([(sheet_name, label)], active_sheet)."""
    if not file_bytes:
        return [], ""
    try:
        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)
        active_name = wb.active.title if wb.active is not None else (sheet_names[0] if sheet_names else "")
        info: List[Tuple[str, str]] = []
        for sname in sheet_names:
            ws = wb[sname]
            title_hint = ""
            for row in ws.iter_rows(min_row=1, max_row=4, values_only=True):
                non_empty = [clean_cell_str(v) for v in row if clean_cell_str(v)]
                if len(non_empty) == 1:
                    title_hint = non_empty[0]
                    break
                if len(non_empty) >= 2:
                    break
            lbl = f"{sname} — {title_hint}" if title_hint else sname
            info.append((sname, lbl))
        wb.close()
        return info, active_name
    except Exception:
        return [], ""


def dataframe_to_json_records(df: pd.DataFrame) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Serialize DataFrame columns and rows into JSON-safe Python primitives (no NaN)."""
    if df is None:
        return [], []
    cols = [str(c) for c in df.columns]
    records: List[Dict[str, Any]] = []
    for rec in df.to_dict(orient="records"):
        clean_rec: Dict[str, Any] = {}
        for col in cols:
            val = rec.get(col)
            try:
                if val is None or pd.isna(val):
                    clean_rec[col] = None
                    continue
            except Exception:
                pass
            if isinstance(val, (int, float, str, bool)):
                clean_rec[col] = val
            else:
                clean_rec[col] = clean_cell_str(val)
        records.append(clean_rec)
    return cols, records


def agreement_to_dataframe(agreement: Dict[str, Any]) -> pd.DataFrame:
    """Reconstruct a cleaned DataFrame from an in-memory agreement dictionary."""
    if not isinstance(agreement, dict):
        return pd.DataFrame()
    cols = [str(c) for c in (agreement.get("columns") or []) if str(c).strip()]
    rows = agreement.get("rows") or []
    if not cols and not rows:
        return pd.DataFrame()
    df = pd.DataFrame(rows, columns=cols) if cols else pd.DataFrame(rows)
    return clean_exact_dataframe(df)


def parse_agreement_excel_bytes(
    file_bytes: bytes,
    filename: str = "agreement.xlsx",
    sheet_name: Optional[str] = None,
) -> Tuple[bool, Optional[Dict[str, Any]], List[str], List[str], str]:
    """
    Parse and validate an Agreement Excel (.xlsx) workbook strictly in memory.
    Rejects empty sheets, Work Order export sheets (forbidden UI/export columns),
    and sheets lacking a BOQ description or price column.

    Returns:
        (is_valid, parsed_payload, diff_or_error_messages, raw_headers, used_sheet_name)
    """
    import openpyxl

    if not file_bytes:
        return False, None, ["The uploaded Excel file is empty."], [], ""

    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    except Exception as exc:
        return False, None, [f"Could not open Excel workbook: {exc}"], [], ""

    try:
        sheet_names = list(wb.sheetnames)
        if not sheet_names:
            return False, None, ["The Excel workbook has no worksheets."], [], ""

        if sheet_name and sheet_name in sheet_names:
            target_sheet = sheet_name
        elif wb.active is not None and wb.active.title in sheet_names:
            target_sheet = wb.active.title
        else:
            target_sheet = sheet_names[0]

        ws = wb[target_sheet]
        raw_rows: List[List[Any]] = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()

    hdr_idx = _detect_header_row_index(raw_rows)
    if hdr_idx is None:
        return False, None, ["The selected Excel sheet appears empty or lacks a recognizable header row."], [], target_sheet

    hdr_row = raw_rows[hdr_idx]
    data_rows = raw_rows[hdr_idx + 1:]
    max_cols = max([len(hdr_row)] + [len(r) for r in data_rows] if data_rows else [len(hdr_row)])

    active_col_indices: List[int] = []
    raw_headers: List[str] = []
    for c_idx in range(max_cols):
        h_val = clean_cell_str(hdr_row[c_idx]) if c_idx < len(hdr_row) else ""
        has_data = any(
            (c_idx < len(r) and clean_cell_str(r[c_idx]) != "")
            for r in data_rows
        )
        if h_val or has_data:
            active_col_indices.append(c_idx)
            raw_headers.append(h_val if h_val else f"(Empty Col {c_idx + 1})")

    if len(active_col_indices) < 2:
        return (
            False,
            None,
            ["Agreement table must contain at least 2 active columns (e.g., Item, Description, Unit, Price)."],
            raw_headers,
            target_sheet,
        )

    forbidden_found = [
        h for h in raw_headers
        if norm_header_for_match(h) in _FORBIDDEN_UPLOAD_COLS_NORM
        or any(tok in norm_header_for_match(h) for tok in ("req.quantity", "reqquantity", "requiredquantity", "estimatedcost", "w.oqty"))
    ]
    if forbidden_found:
        diffs = [
            f'Forbidden column "{fh}" detected — Work Order exports or UI-only columns cannot be imported as an Agreement.'
            for fh in forbidden_found
        ]
        return False, None, diffs, raw_headers, target_sheet

    exact_headers: List[str] = []
    seen_headers: Dict[str, int] = {}
    for pos, c_idx in enumerate(active_col_indices, start=1):
        raw_h = clean_cell_str(hdr_row[c_idx]) if c_idx < len(hdr_row) else ""
        base_h = raw_h if raw_h else f"Col_{pos}"
        corr = _HEADER_CORRECTIONS.get(base_h.strip().lower())
        if corr:
            base_h = corr
        if base_h in ("Select", "Req. Quantity", "اختيار", "الكمية المطلوبة", "_row_key"):
            base_h = f"{base_h} (Excel)"
        cnt = seen_headers.get(base_h, 0) + 1
        seen_headers[base_h] = cnt
        exact_headers.append(base_h if cnt == 1 else f"{base_h} ({cnt})")

    records: List[Dict[str, Any]] = []
    for r in data_rows:
        row_vals = [r[c_idx] if c_idx < len(r) else None for c_idx in active_col_indices]
        if not any(clean_cell_str(v) != "" for v in row_vals):
            continue
        records.append(dict(zip(exact_headers, row_vals)))

    df = clean_exact_dataframe(pd.DataFrame(records, columns=exact_headers))
    if df.empty:
        return (
            False,
            None,
            ["No data rows were found below the header row in the uploaded Excel sheet."],
            raw_headers,
            target_sheet,
        )

    roles = resolve_column_roles(df)
    validation_errors: List[str] = []
    if not roles.get("desc_col"):
        validation_errors.append("Could not detect a Description / Work Item column in the Excel sheet.")
    if not roles.get("price_cols"):
        validation_errors.append("Could not detect at least one Price / Rate column (numeric rate column) in the Excel sheet.")

    if validation_errors:
        return False, None, validation_errors, raw_headers, target_sheet

    cols, clean_rows = dataframe_to_json_records(df)
    payload = {
        "columns": cols,
        "rows": clean_rows,
        "sheet_name": target_sheet,
        "source_filename": str(filename or "agreement.xlsx"),
        "rows_count": len(clean_rows),
    }
    return True, payload, [], raw_headers, target_sheet
